export interface ParsedCellAddress {
  column: string;
  columnIndex: number;
  row: number;
}

export interface ParsedRangeAddress {
  start: ParsedCellAddress;
  end: ParsedCellAddress;
}

export interface ExpandedRange {
  cells: string[];
  truncated: boolean;
  totalCellCount: number;
}

const MAX_EXCEL_ROW = 1_048_576;
const MAX_EXCEL_COLUMN_INDEX = 16_384;
const CELL_RE = /^\$?([A-Z]{1,3})\$?([1-9][0-9]{0,6})$/i;

export function normalizeWorksheetName(name: string): string {
  const trimmed = name.trim();
  const withoutWorkbook = trimmed.includes("]") ? trimmed.slice(trimmed.lastIndexOf("]") + 1) : trimmed;

  if (withoutWorkbook.startsWith("'") && withoutWorkbook.endsWith("'")) {
    return withoutWorkbook.slice(1, -1).replace(/''/g, "'");
  }

  return withoutWorkbook;
}

export function quoteWorksheetName(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}

export function normalizeCellAddress(address: string): string {
  return address.replace(/\$/g, "").replace(/\s+/g, "").toUpperCase();
}

export function normalizeRangeAddress(address: string): string {
  const compact = address.replace(/\$/g, "").replace(/\s+/g, "").toUpperCase();
  if (!compact.includes(":")) {
    return normalizeCellAddress(compact);
  }

  const parsed = parseRangeAddress(compact);
  if (!parsed) {
    return compact;
  }

  const startColumn = Math.min(parsed.start.columnIndex, parsed.end.columnIndex);
  const endColumn = Math.max(parsed.start.columnIndex, parsed.end.columnIndex);
  const startRow = Math.min(parsed.start.row, parsed.end.row);
  const endRow = Math.max(parsed.start.row, parsed.end.row);

  return `${columnIndexToName(startColumn)}${startRow}:${columnIndexToName(endColumn)}${endRow}`;
}

export function parseCellAddress(address: string): ParsedCellAddress | null {
  const match = CELL_RE.exec(address.trim());
  if (!match) {
    return null;
  }

  const column = match[1].toUpperCase();
  const row = Number(match[2]);
  const columnIndex = columnNameToIndex(column);

  if (row < 1 || row > MAX_EXCEL_ROW || columnIndex < 1 || columnIndex > MAX_EXCEL_COLUMN_INDEX) {
    return null;
  }

  return { column, columnIndex, row };
}

export function parseRangeAddress(address: string): ParsedRangeAddress | null {
  const normalized = normalizeRangeAddressWithoutOrdering(address);
  const [startAddress, endAddress = startAddress] = normalized.split(":");
  const start = parseCellAddress(startAddress);
  const end = parseCellAddress(endAddress);

  if (!start || !end) {
    return null;
  }

  return { start, end };
}

export function isCellAddress(address: string): boolean {
  return parseCellAddress(address) !== null;
}

export function isRangeAddress(address: string): boolean {
  return parseRangeAddress(address) !== null;
}

export function columnNameToIndex(columnName: string): number {
  let index = 0;
  for (const char of columnName.toUpperCase()) {
    const code = char.charCodeAt(0);
    if (code < 65 || code > 90) {
      return Number.NaN;
    }
    index = index * 26 + (code - 64);
  }
  return index;
}

export function columnIndexToName(index: number): string {
  let value = index;
  let name = "";

  while (value > 0) {
    const remainder = (value - 1) % 26;
    name = String.fromCharCode(65 + remainder) + name;
    value = Math.floor((value - 1) / 26);
  }

  return name;
}

export function expandRangeToCells(address: string, maxCells = 10_000): ExpandedRange {
  const parsed = parseRangeAddress(address);
  if (!parsed) {
    return { cells: [], truncated: false, totalCellCount: 0 };
  }

  const startColumn = Math.min(parsed.start.columnIndex, parsed.end.columnIndex);
  const endColumn = Math.max(parsed.start.columnIndex, parsed.end.columnIndex);
  const startRow = Math.min(parsed.start.row, parsed.end.row);
  const endRow = Math.max(parsed.start.row, parsed.end.row);
  const totalCellCount = (endColumn - startColumn + 1) * (endRow - startRow + 1);
  const cells: string[] = [];

  for (let row = startRow; row <= endRow; row += 1) {
    for (let column = startColumn; column <= endColumn; column += 1) {
      if (cells.length >= maxCells) {
        return { cells, truncated: true, totalCellCount };
      }

      cells.push(`${columnIndexToName(column)}${row}`);
    }
  }

  return { cells, truncated: false, totalCellCount };
}

export function cellId(worksheet: string, address: string): string {
  return `${worksheet}!${normalizeCellAddress(address)}`;
}

export function parseCellId(id: string): { worksheet: string; address: string } {
  const separator = id.lastIndexOf("!");
  if (separator === -1) {
    throw new Error(`Invalid cell id: ${id}`);
  }

  return {
    worksheet: id.slice(0, separator),
    address: id.slice(separator + 1)
  };
}

export function splitQualifiedReference(raw: string): { worksheet?: string; reference: string } {
  let quoteOpen = false;

  for (let index = raw.length - 1; index >= 0; index -= 1) {
    const char = raw[index];

    if (char === "'") {
      quoteOpen = !quoteOpen;
    }

    if (char === "!" && !quoteOpen) {
      return {
        worksheet: normalizeWorksheetName(raw.slice(0, index)),
        reference: raw.slice(index + 1)
      };
    }
  }

  return { reference: raw };
}

export function isAddressInRange(cellAddress: string, rangeAddress: string): boolean {
  const cell = parseCellAddress(cellAddress);
  const range = parseRangeAddress(rangeAddress);
  if (!cell || !range) {
    return false;
  }

  const startColumn = Math.min(range.start.columnIndex, range.end.columnIndex);
  const endColumn = Math.max(range.start.columnIndex, range.end.columnIndex);
  const startRow = Math.min(range.start.row, range.end.row);
  const endRow = Math.max(range.start.row, range.end.row);

  return (
    cell.columnIndex >= startColumn &&
    cell.columnIndex <= endColumn &&
    cell.row >= startRow &&
    cell.row <= endRow
  );
}

function normalizeRangeAddressWithoutOrdering(address: string): string {
  return address.replace(/\$/g, "").replace(/\s+/g, "").toUpperCase();
}

