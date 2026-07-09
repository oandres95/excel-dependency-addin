import type {
  CellPrimitiveValue,
  CellSnapshot,
  NamedRangeSnapshot,
  TableColumnSnapshot,
  TableSnapshot,
  WorkbookDataProvider,
  WorkbookSnapshot,
  WorksheetSnapshot
} from "../types";
import {
  columnIndexToName,
  parseRangeAddress,
  splitQualifiedReference
} from "../reference-resolver/address";

interface UsedRangeRequest {
  worksheetName: string;
  range: Excel.Range;
}

interface WorksheetNamesRequest {
  worksheetName: string;
  names: Excel.NamedItemCollection;
}

interface TableRequest {
  table: Excel.Table;
  range: Excel.Range;
  columns: Excel.TableColumnCollection;
}

interface ColumnRequest {
  table: Excel.Table;
  column: Excel.TableColumn;
  range: Excel.Range;
}

export class OfficeWorkbookProvider implements WorkbookDataProvider {
  async loadSnapshot(): Promise<WorkbookSnapshot> {
    return Excel.run(async (context) => {
      const workbook = context.workbook;
      const activeWorksheet = workbook.worksheets.getActiveWorksheet();
      const worksheets = workbook.worksheets;
      const workbookNames = workbook.names;
      const tables = workbook.tables;

      activeWorksheet.load("name");
      worksheets.load("items/name");
      workbookNames.load("items/name,items/scope,items/type,items/value,items/formula");
      tables.load("items/name");
      await context.sync();

      const usedRangeRequests: UsedRangeRequest[] = [];
      const worksheetNamesRequests: WorksheetNamesRequest[] = [];

      for (const worksheet of worksheets.items) {
        const usedRange = worksheet.getUsedRangeOrNullObject();
        usedRange.load("address,formulas,values");
        worksheet.names.load("items/name,items/scope,items/type,items/value,items/formula");
        usedRangeRequests.push({ worksheetName: worksheet.name, range: usedRange });
        worksheetNamesRequests.push({ worksheetName: worksheet.name, names: worksheet.names });
      }

      const tableRequests: TableRequest[] = [];
      for (const table of tables.items) {
        const range = table.getRange();
        range.load("address");
        table.load("name,showHeaders,showTotals");
        table.worksheet.load("name");
        table.columns.load("items/name,items/index");
        tableRequests.push({ table, range, columns: table.columns });
      }

      await context.sync();

      const columnRequests: ColumnRequest[] = [];
      for (const tableRequest of tableRequests) {
        for (const column of tableRequest.columns.items) {
          const range = column.getRange();
          range.load("address");
          columnRequests.push({ table: tableRequest.table, column, range });
        }
      }

      await context.sync();

      return {
        id: `workbook-${Date.now()}`,
        capturedAt: new Date().toISOString(),
        activeWorksheet: activeWorksheet.name,
        worksheets: usedRangeRequests.map((request) => worksheetFromUsedRange(request)),
        names: [
          ...namedRangesFromCollection(workbookNames.items, "workbook"),
          ...worksheetNamesRequests.flatMap((request) =>
            namedRangesFromCollection(request.names.items, "worksheet", request.worksheetName)
          )
        ],
        tables: tableRequests.map((request) => tableFromOfficeRequest(request, columnRequests))
      };
    });
  }
}

function worksheetFromUsedRange(request: UsedRangeRequest): WorksheetSnapshot {
  const range = request.range;
  if (range.isNullObject) {
    return { name: request.worksheetName, cells: [] };
  }

  const split = splitQualifiedReference(range.address);
  const parsedRange = parseRangeAddress(split.reference);
  if (!parsedRange) {
    return { name: request.worksheetName, usedRangeAddress: range.address, cells: [] };
  }

  const startColumn = Math.min(parsedRange.start.columnIndex, parsedRange.end.columnIndex);
  const startRow = Math.min(parsedRange.start.row, parsedRange.end.row);
  const cells: CellSnapshot[] = [];

  for (let rowIndex = 0; rowIndex < range.values.length; rowIndex += 1) {
    for (let columnIndex = 0; columnIndex < range.values[rowIndex].length; columnIndex += 1) {
      const formulaValue = range.formulas[rowIndex]?.[columnIndex];
      const formula = typeof formulaValue === "string" && formulaValue.startsWith("=") ? formulaValue : null;
      const value = normalizeCellValue(range.values[rowIndex]?.[columnIndex]);
      const address = `${columnIndexToName(startColumn + columnIndex)}${startRow + rowIndex}`;

      cells.push({
        worksheet: request.worksheetName,
        address,
        formula,
        value,
        type: formula ? "formula" : value === null || value === "" ? "blank" : "value"
      });
    }
  }

  return {
    name: request.worksheetName,
    usedRangeAddress: range.address,
    cells
  };
}

function namedRangesFromCollection(
  items: Excel.NamedItem[],
  scope: "workbook" | "worksheet",
  worksheet?: string
): NamedRangeSnapshot[] {
  return items.map((item) => ({
    name: item.name,
    scope,
    worksheet,
    formula: typeof item.formula === "string" ? item.formula : undefined,
    value: item.value,
    address: typeof item.value === "string" && item.value.includes("!") ? item.value : undefined
  }));
}

function tableFromOfficeRequest(request: TableRequest, columnRequests: ColumnRequest[]): TableSnapshot {
  const worksheet = request.table.worksheet.name;
  const address = request.range.address;
  const columns = columnRequests
    .filter((columnRequest) => columnRequest.table.name === request.table.name)
    .map((columnRequest) => tableColumnFromOfficeRequest(columnRequest, request.table.showHeaders, request.table.showTotals));

  return {
    name: request.table.name,
    worksheet,
    address,
    dataBodyAddress: deriveTableSectionAddress(address, request.table.showHeaders ? 1 : 0, request.table.showTotals ? 1 : 0),
    headerAddress: request.table.showHeaders ? deriveSingleRowAddress(address, "first") : undefined,
    totalAddress: request.table.showTotals ? deriveSingleRowAddress(address, "last") : undefined,
    columns
  };
}

function tableColumnFromOfficeRequest(
  request: ColumnRequest,
  showHeaders: boolean,
  showTotals: boolean
): TableColumnSnapshot {
  return {
    name: request.column.name,
    index: request.column.index,
    address: request.range.address,
    dataBodyAddress: deriveTableSectionAddress(request.range.address, showHeaders ? 1 : 0, showTotals ? 1 : 0),
    headerAddress: showHeaders ? deriveSingleRowAddress(request.range.address, "first") : undefined,
    totalAddress: showTotals ? deriveSingleRowAddress(request.range.address, "last") : undefined
  };
}

function deriveTableSectionAddress(
  qualifiedAddress: string,
  headerRowsToSkip: number,
  totalRowsToSkip: number
): string | undefined {
  const split = splitQualifiedReference(qualifiedAddress);
  const range = parseRangeAddress(split.reference);
  if (!range) {
    return undefined;
  }

  const startColumn = Math.min(range.start.columnIndex, range.end.columnIndex);
  const endColumn = Math.max(range.start.columnIndex, range.end.columnIndex);
  const startRow = Math.min(range.start.row, range.end.row) + headerRowsToSkip;
  const endRow = Math.max(range.start.row, range.end.row) - totalRowsToSkip;

  if (startRow > endRow) {
    return undefined;
  }

  const prefix = split.worksheet ? `${split.worksheet}!` : "";
  return `${prefix}${columnIndexToName(startColumn)}${startRow}:${columnIndexToName(endColumn)}${endRow}`;
}

function deriveSingleRowAddress(qualifiedAddress: string, which: "first" | "last"): string | undefined {
  const split = splitQualifiedReference(qualifiedAddress);
  const range = parseRangeAddress(split.reference);
  if (!range) {
    return undefined;
  }

  const startColumn = Math.min(range.start.columnIndex, range.end.columnIndex);
  const endColumn = Math.max(range.start.columnIndex, range.end.columnIndex);
  const row = which === "first" ? Math.min(range.start.row, range.end.row) : Math.max(range.start.row, range.end.row);
  const prefix = split.worksheet ? `${split.worksheet}!` : "";
  return `${prefix}${columnIndexToName(startColumn)}${row}:${columnIndexToName(endColumn)}${row}`;
}

function normalizeCellValue(value: unknown): CellPrimitiveValue {
  if (value === null || value === undefined) {
    return null;
  }

  if (typeof value === "string" || typeof value === "number" || typeof value === "boolean") {
    return value;
  }

  return String(value);
}

