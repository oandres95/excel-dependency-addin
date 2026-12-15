import {
  isRangeAddress,
  normalizeRangeAddress,
  normalizeWorksheetName,
  splitQualifiedReference
} from "../reference-resolver/address";

export type PivotSourceKind = "local-table" | "local-range" | "power-query" | "unknown";

export interface PivotSourceTarget {
  worksheet: string;
  address: string;
  label: string;
}

export interface PivotTableSourceTable {
  name: string;
  worksheet: string;
  address: string;
}

export interface PivotQuerySummary {
  name: string;
  loadedTo?: string;
  loadedToDataModel?: boolean;
  rowsLoadedCount?: number;
  refreshDate?: string;
  error?: string;
}

export interface PivotSourceResolution {
  kind: PivotSourceKind;
  sourceLabel: string;
  target?: PivotSourceTarget;
  relatedQueries: PivotQuerySummary[];
  messages: string[];
}

export function resolvePivotSource(
  dataSourceType: string,
  dataSourceString: string,
  tables: PivotTableSourceTable[],
  queries: PivotQuerySummary[] = []
): PivotSourceResolution {
  const normalizedType = normalizePivotDataSourceType(dataSourceType);
  const source = dataSourceString.trim();

  const tableTarget = resolveTableTarget(source, tables);
  if (normalizedType === "local-table" || tableTarget) {
    if (tableTarget) {
      return {
        kind: "local-table",
        sourceLabel: tableTarget.label,
        target: tableTarget,
        relatedQueries: relatedQueriesForTable(tableTarget.label, queries),
        messages: ["Source is an Excel table in this workbook."]
      };
    }

    return {
      kind: "local-table",
      sourceLabel: source || "Local Excel table",
      relatedQueries: [],
      messages: ["Excel reports a local table source, but the table address was not exposed."]
    };
  }

  const rangeTarget = resolveRangeTarget(source);
  if (normalizedType === "local-range" || rangeTarget) {
    if (rangeTarget) {
      return {
        kind: "local-range",
        sourceLabel: rangeTarget.label,
        target: rangeTarget,
        relatedQueries: [],
        messages: ["Source is a worksheet range in this workbook."]
      };
    }

    return {
      kind: "local-range",
      sourceLabel: source || "Local worksheet range",
      relatedQueries: [],
      messages: ["Excel reports a local range source, but the range address was not exposed."]
    };
  }

  const queryCandidates = pivotQueryCandidates(queries);
  if (queryCandidates.length > 0) {
    return {
      kind: "power-query",
      sourceLabel: "Power Query / Data Model / external source",
      relatedQueries: queryCandidates,
      messages: [
        "Source appears to come from Power Query, Data Model, or an external dataset.",
        "Excel does not expose a direct worksheet range for this PivotTable source."
      ]
    };
  }

  return {
    kind: "unknown",
    sourceLabel: source || "Unknown or unsupported source",
    relatedQueries: [],
    messages: [
      "Excel did not expose a local table/range source for this PivotTable.",
      "This can happen with Data Model, OLAP, Power Query, or external datasets."
    ]
  };
}

export function normalizePivotDataSourceType(dataSourceType: string): PivotSourceKind | "unsupported" {
  const normalized = dataSourceType.replace(/\s+/g, "").toLowerCase();
  if (normalized === "localtable") {
    return "local-table";
  }
  if (normalized === "localrange") {
    return "local-range";
  }
  if (normalized === "unknown" || normalized === "") {
    return "unknown";
  }
  return "unsupported";
}

export function resolveTableTarget(
  sourceString: string,
  tables: PivotTableSourceTable[]
): PivotSourceTarget | undefined {
  const source = sourceString.trim();
  if (!source) {
    return undefined;
  }

  const sourceName = stripWorkbookPrefix(stripQuotes(source.includes("!") ? source.slice(source.lastIndexOf("!") + 1) : source));
  const table = tables.find((candidate) => sameExcelName(candidate.name, sourceName));
  if (!table) {
    return undefined;
  }

  const split = splitQualifiedReference(table.address);
  return {
    worksheet: split.worksheet ?? table.worksheet,
    address: normalizeRangeAddress(split.reference),
    label: table.name
  };
}

export function resolveRangeTarget(sourceString: string): PivotSourceTarget | undefined {
  const source = sourceString.trim();
  if (!source) {
    return undefined;
  }

  const split = splitQualifiedReference(source);
  if (!isRangeAddress(split.reference)) {
    return undefined;
  }

  const address = normalizeRangeAddress(split.reference);
  return {
    worksheet: split.worksheet ? normalizeWorksheetName(split.worksheet) : "",
    address,
    label: split.worksheet ? `${normalizeWorksheetName(split.worksheet)}!${address}` : address
  };
}

export function pivotQueryCandidates(queries: PivotQuerySummary[]): PivotQuerySummary[] {
  const candidates = queries.filter((query) => {
    const loadedTo = query.loadedTo?.toLowerCase() ?? "";
    return query.loadedToDataModel || loadedTo.includes("pivot") || loadedTo.includes("connection");
  });

  return candidates.length > 0 ? candidates : queries;
}

function relatedQueriesForTable(tableName: string, queries: PivotQuerySummary[]): PivotQuerySummary[] {
  const normalizedTable = tableName.toLowerCase();
  return queries.filter((query) => query.name.toLowerCase() === normalizedTable);
}

function sameExcelName(left: string, right: string): boolean {
  return left.trim().toLowerCase() === right.trim().toLowerCase();
}

function stripQuotes(value: string): string {
  const trimmed = value.trim();
  if (trimmed.startsWith("'") && trimmed.endsWith("'")) {
    return trimmed.slice(1, -1).replace(/''/g, "'");
  }
  return trimmed;
}

function stripWorkbookPrefix(value: string): string {
  const bracketIndex = value.lastIndexOf("]");
  return bracketIndex >= 0 ? value.slice(bracketIndex + 1) : value;
}
