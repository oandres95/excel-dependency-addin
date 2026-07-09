import type {
  A1FormulaReference,
  FormulaFunctionArgument,
  FormulaFunctionCall,
  FormulaParseResult,
  FormulaParseWarning,
  FormulaParser,
  FormulaReference,
  NamedRangeFormulaReference,
  StructuredFormulaReference
} from "../types";
import { normalizeRangeAddress, normalizeWorksheetName } from "../reference-resolver/address";

interface Span {
  start: number;
  end: number;
}

const A1_REFERENCE_RE =
  /(^|[^A-Za-z0-9_.$])(?:(?<sheet>'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_ .]*)!)?(?<address>\$?[A-Z]{1,3}\$?\d{1,7}(?:\s*:\s*\$?[A-Z]{1,3}\$?\d{1,7})?)(?![A-Za-z0-9_])/gi;

const NAME_RE =
  /(^|[^A-Za-z0-9_.$])(?:(?<sheet>'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_ .]*)!)?(?<name>[A-Za-z_\\][A-Za-z0-9_.\\]*)\b(?!\s*\()/g;

const BUILT_IN_TOKENS = new Set([
  "TRUE",
  "FALSE",
  "NULL",
  "NA",
  "PI",
  "E",
  "IF",
  "IFS",
  "LET",
  "LAMBDA"
]);

export class ExcelFormulaParser implements FormulaParser {
  parse(formula: string): FormulaParseResult {
    const warnings: FormulaParseWarning[] = [];
    const expression = scrubDoubleQuotedStrings(formula.trim());
    const references: FormulaReference[] = [];
    const spans: Span[] = [];

    this.extractStructuredReferences(expression, references, spans, warnings);
    this.extractA1References(expression, references, spans);
    this.extractNamedReferences(expression, references, spans);

    return {
      formula,
      references: dedupeReferences(references),
      functions: extractFunctionCalls(formula, expression),
      warnings
    };
  }

  private extractA1References(expression: string, references: FormulaReference[], spans: Span[]): void {
    for (const match of expression.matchAll(A1_REFERENCE_RE)) {
      const prefixLength = match[1]?.length ?? 0;
      const startIndex = match.index + prefixLength;
      const raw = match[0].slice(prefixLength);
      const endIndex = startIndex + raw.length;

      if (overlaps(spans, startIndex, endIndex)) {
        continue;
      }

      const address = match.groups?.address;
      if (!address) {
        continue;
      }

      const reference: A1FormulaReference = {
        kind: address.includes(":") ? "range" : "cell",
        raw,
        startIndex,
        endIndex,
        worksheet: match.groups?.sheet ? normalizeWorksheetName(match.groups.sheet) : undefined,
        address: normalizeRangeAddress(address),
        isExternalWorkbook: expression[startIndex - 1] === "]"
      };

      references.push(reference);
      spans.push({ start: startIndex, end: endIndex });
    }
  }

  private extractNamedReferences(expression: string, references: FormulaReference[], spans: Span[]): void {
    for (const match of expression.matchAll(NAME_RE)) {
      const prefixLength = match[1]?.length ?? 0;
      const startIndex = match.index + prefixLength;
      const raw = match[0].slice(prefixLength);
      const endIndex = startIndex + raw.length;
      const name = match.groups?.name;

      if (!name || overlaps(spans, startIndex, endIndex)) {
        continue;
      }

      const upperName = name.toUpperCase();
      if (BUILT_IN_TOKENS.has(upperName) || /^\$?[A-Z]{1,3}\$?\d{1,7}$/i.test(name)) {
        continue;
      }

      if (expression[endIndex] === "[") {
        continue;
      }

      const reference: NamedRangeFormulaReference = {
        kind: "named-range",
        raw,
        startIndex,
        endIndex,
        worksheet: match.groups?.sheet ? normalizeWorksheetName(match.groups.sheet) : undefined,
        name
      };

      references.push(reference);
      spans.push({ start: startIndex, end: endIndex });
    }
  }

  private extractStructuredReferences(
    expression: string,
    references: FormulaReference[],
    spans: Span[],
    warnings: FormulaParseWarning[]
  ): void {
    let index = 0;

    while (index < expression.length) {
      const candidate = readStructuredReferenceCandidate(expression, index);
      if (!candidate) {
        index += 1;
        continue;
      }

      if (overlaps(spans, candidate.startIndex, candidate.endIndex)) {
        index = candidate.endIndex;
        continue;
      }

      if (candidate.isExternalWorkbook) {
        warnings.push({
          code: "external-workbook-reference",
          message: "External workbook references are detected but not resolved locally.",
          raw: candidate.raw
        });
        index = candidate.endIndex;
        continue;
      }

      const specifiers = parseStructuredSpecifiers(candidate.bracketText);
      const columnNames = specifiers
        .map((specifier) => specifier.replace(/^@/, "").trim())
        .filter((specifier) => specifier.length > 0 && !specifier.startsWith("#"));

      const reference: StructuredFormulaReference = {
        kind: "structured-reference",
        raw: candidate.raw,
        startIndex: candidate.startIndex,
        endIndex: candidate.endIndex,
        tableName: candidate.tableName,
        specifiers,
        columnNames,
        usesCurrentRow: specifiers.some((specifier) => specifier.startsWith("@") || specifier === "#This Row")
      };

      references.push(reference);
      spans.push({ start: candidate.startIndex, end: candidate.endIndex });
      index = candidate.endIndex;
    }
  }
}

function scrubDoubleQuotedStrings(formula: string): string {
  let result = "";
  let inString = false;

  for (let index = 0; index < formula.length; index += 1) {
    const char = formula[index];
    const next = formula[index + 1];

    if (char === '"') {
      result += " ";
      if (inString && next === '"') {
        result += " ";
        index += 1;
        continue;
      }
      inString = !inString;
      continue;
    }

    result += inString ? " " : char;
  }

  return result;
}

function readStructuredReferenceCandidate(
  expression: string,
  start: number
):
  | {
      raw: string;
      tableName?: string;
      bracketText: string;
      startIndex: number;
      endIndex: number;
      isExternalWorkbook: boolean;
    }
  | null {
  let tableName: string | undefined;
  let bracketStart = start;

  if (isIdentifierStart(expression[start])) {
    let cursor = start + 1;
    while (cursor < expression.length && isIdentifierPart(expression[cursor])) {
      cursor += 1;
    }

    if (expression[cursor] !== "[") {
      return null;
    }

    tableName = expression.slice(start, cursor);
    bracketStart = cursor;
  } else if (expression[start] !== "[") {
    return null;
  }

  const bracketEnd = readBalancedBracket(expression, bracketStart);
  if (bracketEnd === -1) {
    return null;
  }

  const raw = expression.slice(start, bracketEnd);
  const externalWorkbookSuffix = expression.slice(bracketEnd);
  const isExternalWorkbook =
    !tableName && /^[A-Za-z_][A-Za-z0-9_ .]*!/.test(externalWorkbookSuffix);

  return {
    raw,
    tableName,
    bracketText: expression.slice(bracketStart, bracketEnd),
    startIndex: start,
    endIndex: bracketEnd,
    isExternalWorkbook
  };
}

function readBalancedBracket(expression: string, start: number): number {
  let depth = 0;

  for (let index = start; index < expression.length; index += 1) {
    const char = expression[index];
    if (char === "[") {
      depth += 1;
    } else if (char === "]") {
      depth -= 1;
      if (depth === 0) {
        return index + 1;
      }
    }
  }

  return -1;
}

function parseStructuredSpecifiers(bracketText: string): string[] {
  const outer = bracketText.slice(1, -1);
  const rawParts = splitStructuredParts(outer);

  return rawParts
    .map((part) => normalizeStructuredSpecifier(part))
    .filter(Boolean);
}

function normalizeStructuredSpecifier(part: string): string {
  let value = part.trim();
  const isCurrentRowColumn = value.startsWith("@");

  if (isCurrentRowColumn) {
    value = value.slice(1).trim();
  }

  while (value.startsWith("[") && value.endsWith("]")) {
    value = value.slice(1, -1).trim();
  }

  return isCurrentRowColumn ? `@${value}` : value;
}

function splitStructuredParts(value: string): string[] {
  const parts: string[] = [];
  let depth = 0;
  let current = "";

  for (const char of value) {
    if (char === "[") {
      depth += 1;
      current += char;
      continue;
    }

    if (char === "]") {
      depth -= 1;
      current += char;
      continue;
    }

    if (char === "," && depth === 0) {
      parts.push(current);
      current = "";
      continue;
    }

    current += char;
  }

  if (current.length > 0) {
    parts.push(current);
  }

  return parts;
}

function extractFunctionCalls(formula: string, expression: string): FormulaFunctionCall[] {
  const calls: FormulaFunctionCall[] = [];
  const functionNameRe = /([A-Za-z_][A-Za-z0-9_.]*)\s*\(/g;

  for (const match of expression.matchAll(functionNameRe)) {
    const name = match[1];
    const openIndex = match.index + match[0].lastIndexOf("(");
    const closeIndex = readBalancedParenthesis(expression, openIndex);
    if (closeIndex === -1) {
      continue;
    }

    calls.push({
      name: name.toUpperCase(),
      raw: formula.slice(match.index, closeIndex + 1),
      startIndex: match.index,
      endIndex: closeIndex + 1,
      arguments: splitFunctionArguments(formula, expression, openIndex + 1, closeIndex)
    });
  }

  return calls;
}

function readBalancedParenthesis(expression: string, start: number): number {
  let parenDepth = 0;
  let bracketDepth = 0;

  for (let index = start; index < expression.length; index += 1) {
    const char = expression[index];
    if (char === "[") {
      bracketDepth += 1;
    } else if (char === "]") {
      bracketDepth = Math.max(0, bracketDepth - 1);
    } else if (bracketDepth === 0 && char === "(") {
      parenDepth += 1;
    } else if (bracketDepth === 0 && char === ")") {
      parenDepth -= 1;
      if (parenDepth === 0) {
        return index;
      }
    }
  }

  return -1;
}

function splitFunctionArguments(
  formula: string,
  expression: string,
  startIndex: number,
  endIndex: number
): FormulaFunctionArgument[] {
  const args: FormulaFunctionArgument[] = [];
  let parenDepth = 0;
  let bracketDepth = 0;
  let argumentStart = startIndex;

  for (let index = startIndex; index <= endIndex; index += 1) {
    const char = expression[index];
    const isEnd = index === endIndex;

    if (!isEnd) {
      if (char === "[") {
        bracketDepth += 1;
      } else if (char === "]") {
        bracketDepth = Math.max(0, bracketDepth - 1);
      } else if (bracketDepth === 0 && char === "(") {
        parenDepth += 1;
      } else if (bracketDepth === 0 && char === ")") {
        parenDepth = Math.max(0, parenDepth - 1);
      }
    }

    if (isEnd || (char === "," && parenDepth === 0 && bracketDepth === 0)) {
      const rawStart = trimFormulaSliceStart(formula, argumentStart, index);
      const rawEnd = trimFormulaSliceEnd(formula, rawStart, index);
      args.push({
        index: args.length,
        raw: formula.slice(rawStart, rawEnd),
        startIndex: rawStart,
        endIndex: rawEnd
      });
      argumentStart = index + 1;
    }
  }

  return args;
}

function trimFormulaSliceStart(formula: string, start: number, end: number): number {
  let index = start;
  while (index < end && /\s/.test(formula[index])) {
    index += 1;
  }
  return index;
}

function trimFormulaSliceEnd(formula: string, start: number, end: number): number {
  let index = end;
  while (index > start && /\s/.test(formula[index - 1])) {
    index -= 1;
  }
  return index;
}

function isIdentifierStart(value: string | undefined): boolean {
  return value !== undefined && /[A-Za-z_]/.test(value);
}

function isIdentifierPart(value: string | undefined): boolean {
  return value !== undefined && /[A-Za-z0-9_.]/.test(value);
}

function overlaps(spans: Span[], start: number, end: number): boolean {
  return spans.some((span) => start < span.end && end > span.start);
}

function dedupeReferences(references: FormulaReference[]): FormulaReference[] {
  const seen = new Set<string>();
  const result: FormulaReference[] = [];

  for (const reference of references) {
    const key = `${reference.kind}:${reference.raw}:${reference.startIndex}:${reference.endIndex}`;
    if (seen.has(key)) {
      continue;
    }
    seen.add(key);
    result.push(reference);
  }

  return result;
}
