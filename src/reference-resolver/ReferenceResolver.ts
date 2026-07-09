import { ExcelFormulaParser } from "../formula-parser";
import type {
  DependencyRelationship,
  FormulaParser,
  FormulaReference,
  NamedRangeSnapshot,
  StructuredFormulaReference,
  TableColumnSnapshot,
  TableSnapshot,
  WorkbookSnapshot
} from "../types";
import {
  cellId,
  columnIndexToName,
  expandRangeToCells,
  isAddressInRange,
  normalizeCellAddress,
  normalizeRangeAddress,
  normalizeWorksheetName,
  parseCellAddress,
  parseRangeAddress,
  splitQualifiedReference
} from "./address";

export interface ReferenceResolutionContext {
  worksheet: string;
  address: string;
}

export interface ResolvedCellReference {
  id: string;
  worksheet: string;
  address: string;
  relationship: DependencyRelationship;
  source: string;
}

export interface ReferenceResolutionResult {
  cells: ResolvedCellReference[];
  warnings: string[];
}

export interface ReferenceResolverOptions {
  maxRangeCells?: number;
}

interface ResolveInternalOptions extends ReferenceResolverOptions {
  resolvingNames?: Set<string>;
}

export class ReferenceResolver {
  private readonly namesByWorksheet = new Map<string, NamedRangeSnapshot>();
  private readonly namesByWorkbook = new Map<string, NamedRangeSnapshot>();
  private readonly tablesByName = new Map<string, TableSnapshot>();

  constructor(
    private readonly snapshot: WorkbookSnapshot,
    private readonly parser: FormulaParser = new ExcelFormulaParser(),
    private readonly defaultOptions: ReferenceResolverOptions = {}
  ) {
    this.buildIndexes();
  }

  resolveReferences(
    references: FormulaReference[],
    context: ReferenceResolutionContext,
    options: ReferenceResolverOptions = {}
  ): ReferenceResolutionResult {
    const result: ReferenceResolutionResult = { cells: [], warnings: [] };
    const internalOptions: ResolveInternalOptions = {
      ...this.defaultOptions,
      ...options,
      resolvingNames: new Set()
    };

    for (const reference of references) {
      const resolved = this.resolveReference(reference, context, internalOptions);
      result.cells.push(...resolved.cells);
      result.warnings.push(...resolved.warnings);
    }

    return dedupeResolvedCells(result);
  }

  private resolveReference(
    reference: FormulaReference,
    context: ReferenceResolutionContext,
    options: ResolveInternalOptions
  ): ReferenceResolutionResult {
    switch (reference.kind) {
      case "cell":
      case "range":
        return this.resolveA1Reference(reference, context, options);
      case "named-range":
        return this.resolveNamedRange(reference.name, reference.worksheet, context, options, reference.raw);
      case "structured-reference":
        return this.resolveStructuredReference(reference, context, options);
      default:
        return { cells: [], warnings: [] };
    }
  }

  private resolveA1Reference(
    reference: Extract<FormulaReference, { kind: "cell" | "range" }>,
    context: ReferenceResolutionContext,
    options: ReferenceResolverOptions
  ): ReferenceResolutionResult {
    if (reference.isExternalWorkbook) {
      return {
        cells: [],
        warnings: [`Skipped external workbook reference ${reference.raw}.`]
      };
    }

    const worksheet = reference.worksheet ?? context.worksheet;
    const relationship: DependencyRelationship = reference.kind === "range" ? "range-member" : "precedent";
    return this.resolveAddressToCells(worksheet, reference.address, relationship, reference.raw, options);
  }

  private resolveNamedRange(
    name: string,
    worksheet: string | undefined,
    context: ReferenceResolutionContext,
    options: ResolveInternalOptions,
    source: string
  ): ReferenceResolutionResult {
    const namedRange = this.findNamedRange(name, worksheet ?? context.worksheet);
    if (!namedRange) {
      return { cells: [], warnings: [] };
    }

    const nameKey = `${namedRange.scope}:${namedRange.worksheet ?? "workbook"}:${namedRange.name}`.toLowerCase();
    if (options.resolvingNames?.has(nameKey)) {
      return {
        cells: [],
        warnings: [`Skipped circular named range reference ${namedRange.name}.`]
      };
    }

    options.resolvingNames?.add(nameKey);

    const rangeAddress = namedRange.address ?? this.tryGetAddressFromNamedRangeValue(namedRange);
    if (rangeAddress) {
      const split = splitQualifiedReference(rangeAddress);
      const resolved = this.resolveAddressToCells(
        split.worksheet ?? namedRange.worksheet ?? context.worksheet,
        split.reference,
        "named-range",
        source,
        options
      );
      options.resolvingNames?.delete(nameKey);
      return resolved;
    }

    if (!namedRange.formula) {
      options.resolvingNames?.delete(nameKey);
      return {
        cells: [],
        warnings: [`Named range ${namedRange.name} does not expose a resolvable formula or address.`]
      };
    }

    const parsed = this.parser.parse(namedRange.formula);
    const nestedContext = {
      worksheet: namedRange.worksheet ?? context.worksheet,
      address: context.address
    };
    const resolved: ReferenceResolutionResult = { cells: [], warnings: [] };

    for (const nestedReference of parsed.references) {
      const nested = this.resolveReference(nestedReference, nestedContext, options);
      resolved.cells.push(...nested.cells);
      resolved.warnings.push(...nested.warnings);
    }

    options.resolvingNames?.delete(nameKey);
    return {
      cells: resolved.cells.map((cell) => ({ ...cell, relationship: "named-range", source })),
      warnings: [...parsed.warnings.map((warning) => warning.message), ...resolved.warnings]
    };
  }

  private resolveStructuredReference(
    reference: StructuredFormulaReference,
    context: ReferenceResolutionContext,
    options: ReferenceResolverOptions
  ): ReferenceResolutionResult {
    const table = reference.tableName
      ? this.tablesByName.get(reference.tableName.toLowerCase())
      : this.findTableContainingCell(context);

    if (!table) {
      return {
        cells: [],
        warnings: [`Could not resolve structured reference ${reference.raw}.`]
      };
    }

    const addresses = this.resolveStructuredReferenceAddresses(reference, table, context);
    if (addresses.length === 0) {
      return {
        cells: [],
        warnings: [`Structured reference ${reference.raw} did not match a table range.`]
      };
    }

    const result: ReferenceResolutionResult = { cells: [], warnings: [] };
    for (const address of addresses) {
      const split = splitQualifiedReference(address);
      const resolved = this.resolveAddressToCells(
        split.worksheet ?? table.worksheet,
        split.reference,
        "structured-reference",
        reference.raw,
        options
      );
      result.cells.push(...resolved.cells);
      result.warnings.push(...resolved.warnings);
    }

    return dedupeResolvedCells(result);
  }

  private resolveStructuredReferenceAddresses(
    reference: StructuredFormulaReference,
    table: TableSnapshot,
    context: ReferenceResolutionContext
  ): string[] {
    const wantsHeaders = reference.specifiers.includes("#Headers");
    const wantsTotals = reference.specifiers.includes("#Totals");
    const wantsAll = reference.specifiers.includes("#All");

    if (reference.columnNames.length === 0) {
      if (wantsHeaders && table.headerAddress) {
        return [table.headerAddress];
      }
      if (wantsTotals && table.totalAddress) {
        return [table.totalAddress];
      }
      if (wantsAll) {
        return [table.address];
      }
      return [table.dataBodyAddress ?? table.address];
    }

    const addresses: string[] = [];
    for (const columnName of reference.columnNames) {
      const column = table.columns.find((candidate) => sameExcelName(candidate.name, columnName));
      if (!column) {
        continue;
      }

      if (reference.usesCurrentRow) {
        const currentRowAddress = this.resolveStructuredCurrentRowAddress(column, context);
        if (currentRowAddress) {
          addresses.push(currentRowAddress);
          continue;
        }
      }

      if (wantsHeaders && column.headerAddress) {
        addresses.push(column.headerAddress);
      } else if (wantsTotals && column.totalAddress) {
        addresses.push(column.totalAddress);
      } else if (wantsAll) {
        addresses.push(column.address);
      } else {
        addresses.push(column.dataBodyAddress ?? column.address);
      }
    }

    return addresses;
  }

  private resolveStructuredCurrentRowAddress(
    column: TableColumnSnapshot,
    context: ReferenceResolutionContext
  ): string | null {
    if (!column.dataBodyAddress) {
      return null;
    }

    const currentCell = parseCellAddress(context.address);
    if (!currentCell) {
      return null;
    }

    const split = splitQualifiedReference(column.dataBodyAddress);
    const columnRange = parseRangeAddress(split.reference);
    if (!columnRange) {
      return null;
    }

    const minRow = Math.min(columnRange.start.row, columnRange.end.row);
    const maxRow = Math.max(columnRange.start.row, columnRange.end.row);
    if (currentCell.row < minRow || currentCell.row > maxRow) {
      return null;
    }

    const columnIndex = Math.min(columnRange.start.columnIndex, columnRange.end.columnIndex);
    return `${split.worksheet ? `${split.worksheet}!` : ""}${columnIndexToName(columnIndex)}${currentCell.row}`;
  }

  private resolveAddressToCells(
    worksheet: string,
    address: string,
    relationship: DependencyRelationship,
    source: string,
    options: ReferenceResolverOptions
  ): ReferenceResolutionResult {
    const normalizedWorksheet = normalizeWorksheetName(worksheet);
    const normalizedAddress = normalizeRangeAddress(address);
    const expanded = expandRangeToCells(normalizedAddress, options.maxRangeCells ?? 10_000);
    const cells = expanded.cells.map((cellAddress) => ({
      id: cellId(normalizedWorksheet, cellAddress),
      worksheet: normalizedWorksheet,
      address: normalizeCellAddress(cellAddress),
      relationship,
      source
    }));

    const warnings = expanded.truncated
      ? [
          `Reference ${source} expands to ${expanded.totalCellCount} cells; only the first ${
            options.maxRangeCells ?? 10_000
          } were indexed.`
        ]
      : [];

    return { cells, warnings };
  }

  private findNamedRange(name: string, worksheet: string): NamedRangeSnapshot | undefined {
    const worksheetScoped = this.namesByWorksheet.get(scopedNameKey(worksheet, name));
    if (worksheetScoped) {
      return worksheetScoped;
    }

    return this.namesByWorkbook.get(name.toLowerCase());
  }

  private findTableContainingCell(context: ReferenceResolutionContext): TableSnapshot | undefined {
    return this.snapshot.tables.find((table) => {
      if (!sameExcelName(table.worksheet, context.worksheet)) {
        return false;
      }

      const split = splitQualifiedReference(table.address);
      return isAddressInRange(context.address, split.reference);
    });
  }

  private tryGetAddressFromNamedRangeValue(namedRange: NamedRangeSnapshot): string | null {
    if (typeof namedRange.value !== "string") {
      return null;
    }

    const value = namedRange.value.replace(/^=/, "");
    const split = splitQualifiedReference(value);
    return parseRangeAddress(split.reference) ? value : null;
  }

  private buildIndexes(): void {
    for (const namedRange of this.snapshot.names) {
      if (namedRange.scope === "worksheet" && namedRange.worksheet) {
        this.namesByWorksheet.set(scopedNameKey(namedRange.worksheet, namedRange.name), namedRange);
      } else {
        this.namesByWorkbook.set(namedRange.name.toLowerCase(), namedRange);
      }
    }

    for (const table of this.snapshot.tables) {
      this.tablesByName.set(table.name.toLowerCase(), table);
    }
  }
}

function scopedNameKey(worksheet: string, name: string): string {
  return `${worksheet.toLowerCase()}::${name.toLowerCase()}`;
}

function sameExcelName(left: string, right: string): boolean {
  return left.trim().toLowerCase() === right.trim().toLowerCase();
}

function dedupeResolvedCells(result: ReferenceResolutionResult): ReferenceResolutionResult {
  const seen = new Set<string>();
  const cells: ResolvedCellReference[] = [];

  for (const cell of result.cells) {
    const key = `${cell.id}:${cell.relationship}:${cell.source}`;
    if (seen.has(key)) {
      continue;
    }
    seen.add(key);
    cells.push(cell);
  }

  return {
    cells,
    warnings: [...new Set(result.warnings)]
  };
}
