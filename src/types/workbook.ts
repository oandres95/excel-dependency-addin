export type CellPrimitiveValue = string | number | boolean | null;

export type CellSnapshotType = "formula" | "value" | "blank";

export interface CellSnapshot {
  worksheet: string;
  address: string;
  formula: string | null;
  value: CellPrimitiveValue;
  type: CellSnapshotType;
}

export interface WorksheetSnapshot {
  name: string;
  usedRangeAddress?: string;
  cells: CellSnapshot[];
}

export type NamedRangeScope = "workbook" | "worksheet";

export interface NamedRangeSnapshot {
  name: string;
  scope: NamedRangeScope;
  worksheet?: string;
  formula?: string;
  value?: unknown;
  address?: string;
}

export interface TableColumnSnapshot {
  name: string;
  index: number;
  address: string;
  dataBodyAddress?: string;
  headerAddress?: string;
  totalAddress?: string;
}

export interface TableSnapshot {
  name: string;
  worksheet: string;
  address: string;
  dataBodyAddress?: string;
  headerAddress?: string;
  totalAddress?: string;
  columns: TableColumnSnapshot[];
}

export interface WorkbookSnapshot {
  id: string;
  capturedAt: string;
  activeWorksheet: string;
  worksheets: WorksheetSnapshot[];
  names: NamedRangeSnapshot[];
  tables: TableSnapshot[];
}

export interface WorkbookDataProvider {
  loadSnapshot(): Promise<WorkbookSnapshot>;
}

