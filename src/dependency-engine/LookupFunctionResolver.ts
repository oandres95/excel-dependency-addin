import { ExcelFormulaParser } from "../formula-parser";
import {
  columnIndexToName,
  normalizeRangeAddress,
  parseCellAddress,
  parseRangeAddress,
  splitQualifiedReference
} from "../reference-resolver/address";
import type { ParsedCellAddress } from "../reference-resolver/address";
import type {
  CellPrimitiveValue,
  DependencyNode,
  FormulaFunctionArgument,
  FormulaFunctionCall,
  FormulaReference
} from "../types";

export interface LookupReferenceGroup {
  source: string;
  nodes: DependencyNode[];
}

export interface LookupFunctionTarget {
  worksheet: string;
  address: string;
  value: CellPrimitiveValue;
}

export interface LookupFunctionResult extends LookupFunctionTarget {
  targets: LookupFunctionTarget[];
}

interface FunctionResolutionContext {
  references: FormulaReference[];
  groups: LookupReferenceGroup[];
  currentWorksheet?: string;
}

interface RectangularGroupRange {
  worksheet: string;
  startColumn: number;
  endColumn: number;
  startRow: number;
  endRow: number;
}

type RangeOrientation = "vertical" | "horizontal" | "rectangular";

const parser = new ExcelFormulaParser();

export function resolveLookupFunctionResult(
  call: FormulaFunctionCall,
  references: FormulaReference[],
  groups: LookupReferenceGroup[],
  currentWorksheet?: string
): LookupFunctionResult | null {
  const context: FunctionResolutionContext = { references, groups, currentWorksheet };
  switch (call.name.toUpperCase()) {
    case "VLOOKUP":
      return resolveVlookupResult(call, context);
    case "HLOOKUP":
      return resolveHlookupResult(call, context);
    case "MATCH":
      return resolveMatchResult(call, context);
    case "INDEX":
      return resolveIndexResult(call, context);
    case "XLOOKUP":
      return resolveXlookupResult(call, context);
    case "SUMIF":
      return resolveConditionalAggregateResult(call, context, "sumif");
    case "SUMIFS":
      return resolveConditionalAggregateResult(call, context, "sumifs");
    case "COUNTIF":
      return resolveConditionalAggregateResult(call, context, "countif");
    case "COUNTIFS":
      return resolveConditionalAggregateResult(call, context, "countifs");
    case "AVERAGEIF":
      return resolveConditionalAggregateResult(call, context, "averageif");
    case "AVERAGEIFS":
      return resolveConditionalAggregateResult(call, context, "averageifs");
    case "INDIRECT":
      return resolveIndirectResult(call, context);
    default:
      return null;
  }
}

function resolveVlookupResult(call: FormulaFunctionCall, context: FunctionResolutionContext): LookupFunctionResult | null {
  const [lookupArgument, tableArgument, columnArgument, rangeLookupArgument] = call.arguments;
  if (!lookupArgument || !tableArgument || !columnArgument || !isExactLookupArgument(rangeLookupArgument, context)) {
    return null;
  }

  const lookupValue = argumentScalarValue(lookupArgument, context);
  const columnIndex = argumentIntegerValue(columnArgument, context);
  const tableGroups = findGroupsForArgument(tableArgument, context.references, context.groups);
  if (lookupValue === undefined || !columnIndex || tableGroups.length === 0) {
    return null;
  }

  for (const group of tableGroups) {
    const range = groupRange(group);
    if (!range) {
      continue;
    }

    const width = range.endColumn - range.startColumn + 1;
    if (columnIndex < 1 || columnIndex > width) {
      continue;
    }

    const nodesByAddress = nodesByNormalizedAddress(group.nodes);
    for (let row = range.startRow; row <= range.endRow; row += 1) {
      const lookupAddress = `${columnIndexToName(range.startColumn)}${row}`;
      const lookupNode = nodesByAddress.get(lookupAddress);
      if (!lookupNode || !excelLookupValuesEqual(lookupNode.value, lookupValue)) {
        continue;
      }

      const resultAddress = `${columnIndexToName(range.startColumn + columnIndex - 1)}${row}`;
      return resultFromTarget(range.worksheet, resultAddress, nodesByAddress.get(resultAddress)?.value ?? null);
    }
  }

  return null;
}

function resolveHlookupResult(call: FormulaFunctionCall, context: FunctionResolutionContext): LookupFunctionResult | null {
  const [lookupArgument, tableArgument, rowArgument, rangeLookupArgument] = call.arguments;
  if (!lookupArgument || !tableArgument || !rowArgument || !isExactLookupArgument(rangeLookupArgument, context)) {
    return null;
  }

  const lookupValue = argumentScalarValue(lookupArgument, context);
  const rowIndex = argumentIntegerValue(rowArgument, context);
  const tableGroups = findGroupsForArgument(tableArgument, context.references, context.groups);
  if (lookupValue === undefined || !rowIndex || tableGroups.length === 0) {
    return null;
  }

  for (const group of tableGroups) {
    const range = groupRange(group);
    if (!range) {
      continue;
    }

    const height = range.endRow - range.startRow + 1;
    if (rowIndex < 1 || rowIndex > height) {
      continue;
    }

    const nodesByAddress = nodesByNormalizedAddress(group.nodes);
    for (let column = range.startColumn; column <= range.endColumn; column += 1) {
      const lookupAddress = `${columnIndexToName(column)}${range.startRow}`;
      const lookupNode = nodesByAddress.get(lookupAddress);
      if (!lookupNode || !excelLookupValuesEqual(lookupNode.value, lookupValue)) {
        continue;
      }

      const resultAddress = `${columnIndexToName(column)}${range.startRow + rowIndex - 1}`;
      return resultFromTarget(range.worksheet, resultAddress, nodesByAddress.get(resultAddress)?.value ?? null);
    }
  }

  return null;
}

function resolveMatchResult(call: FormulaFunctionCall, context: FunctionResolutionContext): LookupFunctionResult | null {
  const [lookupArgument, arrayArgument, matchTypeArgument] = call.arguments;
  if (!lookupArgument || !arrayArgument || !isExactMatchType(matchTypeArgument, context)) {
    return null;
  }

  const lookupValue = argumentScalarValue(lookupArgument, context);
  const arrayGroups = findGroupsForArgument(arrayArgument, context.references, context.groups);
  if (lookupValue === undefined || arrayGroups.length === 0) {
    return null;
  }

  const match = findExactMatchInGroups(lookupValue, arrayGroups);
  return match ? { ...match.target, value: match.position, targets: [match.target] } : null;
}

function resolveIndexResult(call: FormulaFunctionCall, context: FunctionResolutionContext): LookupFunctionResult | null {
  const [arrayArgument, rowArgument, columnArgument] = call.arguments;
  if (!arrayArgument || !rowArgument) {
    return null;
  }

  const arrayGroups = findGroupsForArgument(arrayArgument, context.references, context.groups);
  const rowIndex = argumentIntegerValue(rowArgument, context);
  const columnIndex = columnArgument ? argumentIntegerValue(columnArgument, context) : null;
  if (!rowIndex || arrayGroups.length === 0) {
    return null;
  }

  for (const group of arrayGroups) {
    const range = groupRange(group);
    if (!range) {
      continue;
    }

    const width = range.endColumn - range.startColumn + 1;
    const height = range.endRow - range.startRow + 1;
    const resolvedColumnIndex = columnIndex ?? (width === 1 ? 1 : null);
    if (!resolvedColumnIndex || rowIndex < 1 || rowIndex > height || resolvedColumnIndex < 1 || resolvedColumnIndex > width) {
      continue;
    }

    const address = `${columnIndexToName(range.startColumn + resolvedColumnIndex - 1)}${range.startRow + rowIndex - 1}`;
    const node = nodesByNormalizedAddress(group.nodes).get(address);
    return resultFromTarget(range.worksheet, address, node?.value ?? null);
  }

  return null;
}

function resolveXlookupResult(call: FormulaFunctionCall, context: FunctionResolutionContext): LookupFunctionResult | null {
  const [lookupArgument, lookupArrayArgument, returnArrayArgument, , matchModeArgument, searchModeArgument] = call.arguments;
  if (!lookupArgument || !lookupArrayArgument || !returnArrayArgument || !isExactXlookupMatchMode(matchModeArgument, context)) {
    return null;
  }

  const lookupValue = argumentScalarValue(lookupArgument, context);
  const searchMode = argumentIntegerValue(searchModeArgument, context) ?? 1;
  if (lookupValue === undefined || (searchMode !== 1 && searchMode !== -1)) {
    return null;
  }

  const lookupGroups = findGroupsForArgument(lookupArrayArgument, context.references, context.groups);
  const returnGroups = findGroupsForArgument(returnArrayArgument, context.references, context.groups);
  if (lookupGroups.length === 0 || returnGroups.length === 0) {
    return null;
  }

  for (const lookupGroup of lookupGroups) {
    const lookupVector = rangeVector(lookupGroup);
    if (!lookupVector) {
      continue;
    }

    const index = findExactMatchIndex(lookupVector.targets, lookupValue, searchMode);
    if (index < 0) {
      continue;
    }

    for (const returnGroup of returnGroups) {
      const targets = xlookupReturnTargets(returnGroup, lookupVector.orientation, lookupVector.targets.length, index);
      if (targets.length > 0) {
        return resultFromTargets(targets);
      }
    }
  }

  return null;
}

function resolveConditionalAggregateResult(
  call: FormulaFunctionCall,
  context: FunctionResolutionContext,
  kind: "sumif" | "sumifs" | "countif" | "countifs" | "averageif" | "averageifs"
): LookupFunctionResult | null {
  const aggregate = conditionalAggregateArguments(call, context, kind);
  if (!aggregate) {
    return null;
  }

  const targets: LookupFunctionTarget[] = [];
  const firstCriteria = aggregate.criteria[0];
  if (!firstCriteria) {
    return null;
  }

  for (let rowOffset = 0; rowOffset < firstCriteria.height; rowOffset += 1) {
    for (let columnOffset = 0; columnOffset < firstCriteria.width; columnOffset += 1) {
      if (!aggregate.criteria.every((criterion) => criterionMatchesAtOffset(criterion, rowOffset, columnOffset))) {
        continue;
      }

      const target = aggregate.resultRange
        ? rangeTargetAtOffset(aggregate.resultRange, rowOffset, columnOffset)
        : rangeTargetAtOffset(firstCriteria, rowOffset, columnOffset);
      if (target) {
        targets.push(target);
      }
    }
  }

  if (targets.length === 0) {
    return null;
  }

  const value =
    kind.startsWith("count")
      ? targets.length
      : kind.startsWith("average")
        ? averageTargets(targets)
        : sumTargets(targets);
  return resultFromTargets(targets, value);
}

function resolveIndirectResult(call: FormulaFunctionCall, context: FunctionResolutionContext): LookupFunctionResult | null {
  const [addressArgument, styleArgument] = call.arguments;
  if (!addressArgument || (styleArgument && argumentScalarValue(styleArgument, context) === false)) {
    return null;
  }

  const addressValue = argumentScalarValue(addressArgument, context);
  if (typeof addressValue !== "string") {
    return null;
  }

  const split = splitQualifiedReference(addressValue.replace(/^=/, ""));
  const address = normalizeRangeAddress(split.reference);
  if (!parseRangeAddress(address)) {
    return null;
  }

  return resultFromTarget(split.worksheet ?? context.currentWorksheet ?? "", address, null);
}

function conditionalAggregateArguments(
  call: FormulaFunctionCall,
  context: FunctionResolutionContext,
  kind: "sumif" | "sumifs" | "countif" | "countifs" | "averageif" | "averageifs"
): { resultRange: CriteriaRange | null; criteria: CriteriaRange[] } | null {
  if (kind === "sumif" || kind === "averageif") {
    const [criteriaRangeArgument, criteriaArgument, resultRangeArgument] = call.arguments;
    if (!criteriaRangeArgument || !criteriaArgument) {
      return null;
    }

    const criteriaRange = criteriaRangeFromArguments(criteriaRangeArgument, criteriaArgument, context);
    if (!criteriaRange) {
      return null;
    }

    const resultRange = resultRangeArgument
      ? plainRangeFromArgument(resultRangeArgument, context)
      : criteriaRange;
    return resultRange ? { resultRange, criteria: [criteriaRange] } : null;
  }

  if (kind === "countif") {
    const [criteriaRangeArgument, criteriaArgument] = call.arguments;
    const criteriaRange =
      criteriaRangeArgument && criteriaArgument
        ? criteriaRangeFromArguments(criteriaRangeArgument, criteriaArgument, context)
        : null;
    return criteriaRange ? { resultRange: null, criteria: [criteriaRange] } : null;
  }

  const firstResultArgumentOffset = kind === "sumifs" || kind === "averageifs" ? 1 : 0;
  const resultRange =
    firstResultArgumentOffset === 1 ? plainRangeFromArgument(call.arguments[0], context) : null;
  if (firstResultArgumentOffset === 1 && !resultRange) {
    return null;
  }

  const criteria: CriteriaRange[] = [];
  for (let index = firstResultArgumentOffset; index < call.arguments.length; index += 2) {
    const rangeArgument = call.arguments[index];
    const criteriaArgument = call.arguments[index + 1];
    if (!rangeArgument || !criteriaArgument) {
      return null;
    }

    const criteriaRange = criteriaRangeFromArguments(rangeArgument, criteriaArgument, context);
    if (!criteriaRange) {
      return null;
    }

    criteria.push(criteriaRange);
  }

  return criteria.length > 0 ? { resultRange, criteria } : null;
}

interface CriteriaRange {
  worksheet: string;
  startColumn: number;
  startRow: number;
  width: number;
  height: number;
  nodesByAddress: Map<string, DependencyNode>;
  criteria?: CriteriaPredicate;
}

type CriteriaPredicate = (value: CellPrimitiveValue) => boolean;

function criteriaRangeFromArguments(
  rangeArgument: FormulaFunctionArgument,
  criteriaArgument: FormulaFunctionArgument,
  context: FunctionResolutionContext
): CriteriaRange | null {
  const range = plainRangeFromArgument(rangeArgument, context);
  const criteriaValue = argumentScalarValue(criteriaArgument, context);
  if (!range || criteriaValue === undefined) {
    return null;
  }

  return {
    ...range,
    criteria: createCriteriaPredicate(criteriaValue)
  };
}

function plainRangeFromArgument(
  argument: FormulaFunctionArgument | undefined,
  context: FunctionResolutionContext
): CriteriaRange | null {
  if (!argument) {
    return null;
  }

  const groups = findGroupsForArgument(argument, context.references, context.groups);
  if (groups.length !== 1) {
    return null;
  }

  const group = groups[0];
  const range = groupRange(group);
  if (!range) {
    return null;
  }

  return {
    worksheet: range.worksheet,
    startColumn: range.startColumn,
    startRow: range.startRow,
    width: range.endColumn - range.startColumn + 1,
    height: range.endRow - range.startRow + 1,
    nodesByAddress: nodesByNormalizedAddress(group.nodes)
  };
}

function criterionMatchesAtOffset(range: CriteriaRange, rowOffset: number, columnOffset: number): boolean {
  if (rowOffset >= range.height || columnOffset >= range.width || !range.criteria) {
    return false;
  }

  const target = rangeTargetAtOffset(range, rowOffset, columnOffset);
  return target ? range.criteria(target.value) : range.criteria(null);
}

function rangeTargetAtOffset(range: CriteriaRange, rowOffset: number, columnOffset: number): LookupFunctionTarget | null {
  if (rowOffset >= range.height || columnOffset >= range.width) {
    return null;
  }

  const address = `${columnIndexToName(range.startColumn + columnOffset)}${range.startRow + rowOffset}`;
  return {
    worksheet: range.worksheet,
    address,
    value: range.nodesByAddress.get(address)?.value ?? null
  };
}

function createCriteriaPredicate(criteria: CellPrimitiveValue): CriteriaPredicate {
  if (typeof criteria === "number") {
    return (value) => numericComparableValue(value) === criteria;
  }

  if (typeof criteria === "boolean") {
    return (value) => value === criteria;
  }

  const text = String(criteria ?? "");
  const comparison = /^(<>|>=|<=|=|>|<)(.*)$/.exec(text);
  if (comparison) {
    const operator = comparison[1];
    const expectedRaw = comparison[2].trim();
    const expectedNumber = numericComparableValue(expectedRaw);
    return (value) => compareCriteriaValues(value, expectedRaw, expectedNumber, operator);
  }

  const hasWildcard = text.includes("*") || text.includes("?");
  if (hasWildcard) {
    const wildcard = new RegExp(`^${escapeRegExp(text).replace(/\\\*/g, ".*").replace(/\\\?/g, ".")}$`, "i");
    return (value) => wildcard.test(String(value ?? ""));
  }

  return (value) => excelLookupValuesEqual(value, text);
}

function compareCriteriaValues(
  value: CellPrimitiveValue,
  expectedRaw: string,
  expectedNumber: number | null,
  operator: string
): boolean {
  const actualNumber = numericComparableValue(value);
  if (actualNumber !== null && expectedNumber !== null) {
    return compareNumbers(actualNumber, expectedNumber, operator);
  }

  const actual = String(value ?? "").toLowerCase();
  const expected = expectedRaw.toLowerCase();
  const comparison = actual.localeCompare(expected);
  switch (operator) {
    case "=":
      return actual === expected;
    case "<>":
      return actual !== expected;
    case ">":
      return comparison > 0;
    case ">=":
      return comparison >= 0;
    case "<":
      return comparison < 0;
    case "<=":
      return comparison <= 0;
    default:
      return false;
  }
}

function compareNumbers(left: number, right: number, operator: string): boolean {
  switch (operator) {
    case "=":
      return left === right;
    case "<>":
      return left !== right;
    case ">":
      return left > right;
    case ">=":
      return left >= right;
    case "<":
      return left < right;
    case "<=":
      return left <= right;
    default:
      return false;
  }
}

function argumentScalarValue(
  argument: FormulaFunctionArgument | undefined,
  context: FunctionResolutionContext
): CellPrimitiveValue | undefined {
  if (!argument) {
    return undefined;
  }

  const argumentGroups = findGroupsForArgument(argument, context.references, context.groups);
  if (argumentGroups.length === 1 && argumentGroups[0].nodes.length === 1) {
    return argumentGroups[0].nodes[0].value;
  }

  const nestedFunction = parseSingleFunction(argument.raw);
  if (nestedFunction) {
    const nestedResult = resolveLookupFunctionResult(
      nestedFunction.call,
      nestedFunction.references,
      context.groups,
      context.currentWorksheet
    );
    return nestedResult?.value ?? literalScalarValue(argument.raw);
  }

  return literalScalarValue(argument.raw);
}

function argumentIntegerValue(
  argument: FormulaFunctionArgument | undefined,
  context: FunctionResolutionContext
): number | null {
  const value = argumentScalarValue(argument, context);
  if (typeof value === "number" && Number.isInteger(value)) {
    return value;
  }

  if (typeof value === "string" && /^-?\d+$/.test(value.trim())) {
    return Number(value.trim());
  }

  return null;
}

function isExactLookupArgument(argument: FormulaFunctionArgument | undefined, context: FunctionResolutionContext): boolean {
  if (!argument) {
    return false;
  }

  const value = argumentScalarValue(argument, context);
  if (typeof value === "boolean") {
    return value === false;
  }

  if (typeof value === "number") {
    return value === 0;
  }

  if (typeof value === "string") {
    const normalized = value.trim().toUpperCase();
    return normalized === "FALSE" || normalized === "0";
  }

  return false;
}

function isExactMatchType(argument: FormulaFunctionArgument | undefined, context: FunctionResolutionContext): boolean {
  if (!argument) {
    return false;
  }

  return argumentIntegerValue(argument, context) === 0;
}

function isExactXlookupMatchMode(argument: FormulaFunctionArgument | undefined, context: FunctionResolutionContext): boolean {
  if (!argument) {
    return true;
  }

  return argumentIntegerValue(argument, context) === 0;
}

function literalScalarValue(raw: string): CellPrimitiveValue | undefined {
  const trimmed = raw.trim();
  if (trimmed.length === 0) {
    return undefined;
  }

  if (trimmed.startsWith('"') && trimmed.endsWith('"')) {
    return trimmed.slice(1, -1).replace(/""/g, '"');
  }

  if (/^-?\d+(?:\.\d+)?$/.test(trimmed)) {
    return Number(trimmed);
  }

  if (/^TRUE$/i.test(trimmed)) {
    return true;
  }

  if (/^FALSE$/i.test(trimmed)) {
    return false;
  }

  return trimmed;
}

function parseSingleFunction(raw: string): { call: FormulaFunctionCall; references: FormulaReference[] } | null {
  const parsed = parser.parse(raw);
  if (parsed.functions.length !== 1) {
    return null;
  }

  const call = parsed.functions[0];
  if (compactFormulaText(call.raw) !== compactFormulaText(raw.replace(/^=/, "").replace(/^\+/, ""))) {
    return null;
  }

  return { call, references: parsed.references };
}

function findGroupsForArgument(
  argument: FormulaFunctionArgument,
  references: FormulaReference[],
  groups: LookupReferenceGroup[]
): LookupReferenceGroup[] {
  const argumentReferences = references.filter(
    (reference) => reference.startIndex >= argument.startIndex && reference.endIndex <= argument.endIndex
  );
  const keys = new Set(argumentReferences.map((reference) => referenceKey(reference.raw)));
  return groups.filter((group) => keys.has(referenceKey(group.source)));
}

function findExactMatchInGroups(
  lookupValue: CellPrimitiveValue,
  groups: LookupReferenceGroup[]
): { target: LookupFunctionTarget; position: number } | null {
  for (const group of groups) {
    const vector = rangeVector(group);
    if (!vector) {
      continue;
    }

    const index = findExactMatchIndex(vector.targets, lookupValue, 1);
    if (index >= 0) {
      return {
        target: vector.targets[index],
        position: index + 1
      };
    }
  }

  return null;
}

function rangeVector(
  group: LookupReferenceGroup
): { orientation: RangeOrientation; targets: LookupFunctionTarget[] } | null {
  const range = groupRange(group);
  if (!range) {
    return null;
  }

  const width = range.endColumn - range.startColumn + 1;
  const height = range.endRow - range.startRow + 1;
  if (width > 1 && height > 1) {
    return null;
  }

  const nodesByAddress = nodesByNormalizedAddress(group.nodes);
  const targets: LookupFunctionTarget[] = [];
  for (let row = range.startRow; row <= range.endRow; row += 1) {
    for (let column = range.startColumn; column <= range.endColumn; column += 1) {
      const address = `${columnIndexToName(column)}${row}`;
      targets.push({
        worksheet: range.worksheet,
        address,
        value: nodesByAddress.get(address)?.value ?? null
      });
    }
  }

  return {
    orientation: height > 1 ? "vertical" : width > 1 ? "horizontal" : "rectangular",
    targets
  };
}

function findExactMatchIndex(targets: LookupFunctionTarget[], lookupValue: CellPrimitiveValue, searchMode: 1 | -1): number {
  const start = searchMode === 1 ? 0 : targets.length - 1;
  const end = searchMode === 1 ? targets.length : -1;
  const step = searchMode === 1 ? 1 : -1;
  for (let index = start; index !== end; index += step) {
    if (excelLookupValuesEqual(targets[index].value, lookupValue)) {
      return index;
    }
  }
  return -1;
}

function xlookupReturnTargets(
  group: LookupReferenceGroup,
  orientation: RangeOrientation,
  lookupLength: number,
  matchIndex: number
): LookupFunctionTarget[] {
  const range = groupRange(group);
  if (!range) {
    return [];
  }

  const width = range.endColumn - range.startColumn + 1;
  const height = range.endRow - range.startRow + 1;
  const nodesByAddress = nodesByNormalizedAddress(group.nodes);

  if (orientation === "vertical" && height === lookupLength) {
    const row = range.startRow + matchIndex;
    return targetsForRectangle(range.worksheet, range.startColumn, range.endColumn, row, row, nodesByAddress);
  }

  if (orientation === "horizontal" && width === lookupLength) {
    const column = range.startColumn + matchIndex;
    return targetsForRectangle(range.worksheet, column, column, range.startRow, range.endRow, nodesByAddress);
  }

  const vector = rangeVector(group);
  return vector?.targets[matchIndex] ? [vector.targets[matchIndex]] : [];
}

function targetsForRectangle(
  worksheet: string,
  startColumn: number,
  endColumn: number,
  startRow: number,
  endRow: number,
  nodesByAddress: Map<string, DependencyNode>
): LookupFunctionTarget[] {
  const targets: LookupFunctionTarget[] = [];
  for (let row = startRow; row <= endRow; row += 1) {
    for (let column = startColumn; column <= endColumn; column += 1) {
      const address = `${columnIndexToName(column)}${row}`;
      targets.push({
        worksheet,
        address,
        value: nodesByAddress.get(address)?.value ?? null
      });
    }
  }
  return targets;
}

function groupRange(group: LookupReferenceGroup): RectangularGroupRange | null {
  const sourceRange = sourceToRange(group.source, group.nodes);
  if (sourceRange) {
    return sourceRange;
  }

  return nodesToRange(group.nodes);
}

function sourceToRange(source: string, nodes: DependencyNode[]): RectangularGroupRange | null {
  const split = splitQualifiedReference(source);
  const normalized = normalizeRangeAddress(split.reference);
  const parsed = parseRangeAddress(normalized);
  if (!parsed) {
    return null;
  }

  return {
    worksheet: split.worksheet ?? singleWorksheet(nodes) ?? nodes[0]?.worksheet ?? "",
    startColumn: Math.min(parsed.start.columnIndex, parsed.end.columnIndex),
    endColumn: Math.max(parsed.start.columnIndex, parsed.end.columnIndex),
    startRow: Math.min(parsed.start.row, parsed.end.row),
    endRow: Math.max(parsed.start.row, parsed.end.row)
  };
}

function nodesToRange(nodes: DependencyNode[]): RectangularGroupRange | null {
  if (nodes.length === 0) {
    return null;
  }

  const worksheet = singleWorksheet(nodes);
  if (!worksheet) {
    return null;
  }

  const parsedCells = nodes
    .map((node) => parseCellAddress(node.address))
    .filter((cell): cell is ParsedCellAddress => cell !== null);
  if (parsedCells.length === 0) {
    return null;
  }

  return {
    worksheet,
    startColumn: Math.min(...parsedCells.map((cell) => cell.columnIndex)),
    endColumn: Math.max(...parsedCells.map((cell) => cell.columnIndex)),
    startRow: Math.min(...parsedCells.map((cell) => cell.row)),
    endRow: Math.max(...parsedCells.map((cell) => cell.row))
  };
}

function nodesByNormalizedAddress(nodes: DependencyNode[]): Map<string, DependencyNode> {
  return new Map(nodes.map((node) => [normalizeRangeAddress(node.address), node]));
}

function resultFromTarget(worksheet: string, address: string, value: CellPrimitiveValue): LookupFunctionResult {
  const target = { worksheet, address, value };
  return { ...target, targets: [target] };
}

function resultFromTargets(targets: LookupFunctionTarget[], value = targets[0]?.value ?? null): LookupFunctionResult | null {
  const first = targets[0];
  if (!first) {
    return null;
  }

  return {
    worksheet: first.worksheet,
    address: first.address,
    value,
    targets
  };
}

function sumTargets(targets: LookupFunctionTarget[]): number {
  return targets.reduce((total, target) => total + (numericComparableValue(target.value) ?? 0), 0);
}

function averageTargets(targets: LookupFunctionTarget[]): number | null {
  const numericValues = targets
    .map((target) => numericComparableValue(target.value))
    .filter((value): value is number => value !== null);
  if (numericValues.length === 0) {
    return null;
  }
  return numericValues.reduce((total, value) => total + value, 0) / numericValues.length;
}

function excelLookupValuesEqual(left: CellPrimitiveValue, right: CellPrimitiveValue): boolean {
  const leftNumber = numericComparableValue(left);
  const rightNumber = numericComparableValue(right);
  if (leftNumber !== null && rightNumber !== null) {
    return leftNumber === rightNumber;
  }

  return String(left ?? "").toLowerCase() === String(right ?? "").toLowerCase();
}

function numericComparableValue(value: CellPrimitiveValue): number | null {
  if (typeof value === "number" && Number.isFinite(value)) {
    return value;
  }

  if (typeof value === "string" && value.trim() !== "") {
    const numericValue = Number(value);
    return Number.isFinite(numericValue) ? numericValue : null;
  }

  return null;
}

function referenceKey(source: string): string {
  const split = splitQualifiedReference(source);
  const normalizedReference = normalizeRangeAddress(split.reference).replace(/\$/g, "");
  const worksheet = split.worksheet ? `${split.worksheet.toLowerCase()}!` : "";
  return `${worksheet}${normalizedReference}`.replace(/\s+/g, "").toLowerCase();
}

function compactFormulaText(value: string): string {
  return value.replace(/\$/g, "").replace(/\s+/g, "");
}

function escapeRegExp(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function singleWorksheet(nodes: DependencyNode[]): string | null {
  const worksheets = new Set(nodes.map((node) => node.worksheet));
  return worksheets.size === 1 ? nodes[0].worksheet : null;
}
