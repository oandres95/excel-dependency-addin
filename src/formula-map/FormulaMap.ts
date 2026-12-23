import { ExcelFormulaParser } from "../formula-parser";
import type { CellSnapshot, WorkbookSnapshot } from "../types";

export type FormulaMapCategory =
  | "input"
  | "formula"
  | "sheet-link"
  | "external-link"
  | "text"
  | "error";

export interface FormulaMapCategoryMeta {
  category: FormulaMapCategory;
  label: string;
  description: string;
  color: string;
}

export const FORMULA_MAP_CATEGORIES: FormulaMapCategoryMeta[] = [
  {
    category: "input",
    label: "Input",
    description: "Constant number, date or boolean typed into the cell",
    color: "#DDEBF7"
  },
  {
    category: "formula",
    label: "Formula",
    description: "Formula that only references its own sheet",
    color: "#E2EFDA"
  },
  {
    category: "sheet-link",
    label: "Sheet link",
    description: "Formula that references another sheet in this workbook",
    color: "#FFF2CC"
  },
  {
    category: "external-link",
    label: "External link",
    description: "Formula that references another workbook",
    color: "#FCE4D6"
  },
  {
    category: "text",
    label: "Text",
    description: "Constant text label",
    color: "#F2F2F2"
  },
  {
    category: "error",
    label: "Error",
    description: "Cell currently shows an error value",
    color: "#F8CBAD"
  }
];

export interface FormulaMapCell {
  worksheet: string;
  address: string;
  category: FormulaMapCategory;
  color: string;
}

export interface FormulaMapPlan {
  cells: FormulaMapCell[];
  counts: Record<FormulaMapCategory, number>;
  total: number;
}

const ERROR_VALUES = new Set([
  "#NULL!",
  "#DIV/0!",
  "#VALUE!",
  "#REF!",
  "#NAME?",
  "#NUM!",
  "#N/A",
  "#GETTING_DATA",
  "#SPILL!",
  "#CALC!",
  "#FIELD!",
  "#BLOCKED!",
  "#UNKNOWN!"
]);

const COLOR_BY_CATEGORY = new Map(FORMULA_MAP_CATEGORIES.map((meta) => [meta.category, meta.color]));

export function formulaMapColor(category: FormulaMapCategory): string {
  return COLOR_BY_CATEGORY.get(category) ?? "#FFFFFF";
}

function emptyCounts(): Record<FormulaMapCategory, number> {
  return {
    input: 0,
    formula: 0,
    "sheet-link": 0,
    "external-link": 0,
    text: 0,
    error: 0
  };
}

function normalizeSheetName(name: string): string {
  return name.replace(/^'|'$/g, "").replace(/''/g, "'").trim().toLowerCase();
}

/**
 * Classify every non-blank cell of the snapshot for the Formula Map.
 * Pure function: no Office.js, so it is unit-testable.
 */
export function buildFormulaMapPlan(snapshot: WorkbookSnapshot): FormulaMapPlan {
  const parser = new ExcelFormulaParser();
  const counts = emptyCounts();
  const cells: FormulaMapCell[] = [];

  // Named ranges and tables can hide a cross-sheet reference behind a name.
  const nameWorksheets = new Map<string, string>();
  for (const name of snapshot.names) {
    const worksheet = name.worksheet ?? worksheetFromQualifiedAddress(name.address);
    if (worksheet) {
      nameWorksheets.set(name.name.toLowerCase(), worksheet);
    }
  }
  const tableWorksheets = new Map<string, string>();
  for (const table of snapshot.tables) {
    tableWorksheets.set(table.name.toLowerCase(), table.worksheet);
  }

  for (const worksheet of snapshot.worksheets) {
    for (const cell of worksheet.cells) {
      const category = classifyCell(cell, parser, nameWorksheets, tableWorksheets);
      if (!category) {
        continue;
      }
      counts[category] += 1;
      cells.push({
        worksheet: cell.worksheet,
        address: cell.address,
        category,
        color: formulaMapColor(category)
      });
    }
  }

  return { cells, counts, total: cells.length };
}

function worksheetFromQualifiedAddress(address: string | undefined): string | undefined {
  if (!address) {
    return undefined;
  }
  const bang = address.lastIndexOf("!");
  if (bang <= 0) {
    return undefined;
  }
  return address.slice(0, bang);
}

function classifyCell(
  cell: CellSnapshot,
  parser: ExcelFormulaParser,
  nameWorksheets: Map<string, string>,
  tableWorksheets: Map<string, string>
): FormulaMapCategory | null {
  if (typeof cell.value === "string" && ERROR_VALUES.has(cell.value.trim().toUpperCase())) {
    return "error";
  }

  if (cell.type !== "formula" || !cell.formula) {
    if (cell.value === null || cell.value === undefined || cell.value === "") {
      return null;
    }
    return typeof cell.value === "string" ? "text" : "input";
  }

  const formula = cell.formula;
  // External workbook references look like [Book.xlsx]Sheet!A1 or 'C:\path\[Book.xlsx]Sheet'!A1
  if (/\[[^\]]+\]/.test(formula) || /https?:\/\//i.test(formula)) {
    return "external-link";
  }

  const ownSheet = normalizeSheetName(cell.worksheet);
  const { references } = parser.parse(formula);
  for (const reference of references) {
    if (reference.kind === "cell" || reference.kind === "range") {
      if (reference.isExternalWorkbook) {
        return "external-link";
      }
      if (reference.worksheet && normalizeSheetName(reference.worksheet) !== ownSheet) {
        return "sheet-link";
      }
    } else if (reference.kind === "named-range") {
      if (reference.worksheet && normalizeSheetName(reference.worksheet) !== ownSheet) {
        return "sheet-link";
      }
      const target =
        nameWorksheets.get(reference.name.toLowerCase()) ??
        tableWorksheets.get(reference.name.toLowerCase());
      if (target && normalizeSheetName(target) !== ownSheet) {
        return "sheet-link";
      }
    } else if (reference.kind === "structured-reference" && reference.tableName) {
      const target = tableWorksheets.get(reference.tableName.toLowerCase());
      if (target && normalizeSheetName(target) !== ownSheet) {
        return "sheet-link";
      }
    }
  }

  return "formula";
}
