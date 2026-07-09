export type FormulaReferenceKind = "cell" | "range" | "named-range" | "structured-reference";

export interface FormulaReferenceBase {
  kind: FormulaReferenceKind;
  raw: string;
  startIndex: number;
  endIndex: number;
}

export interface A1FormulaReference extends FormulaReferenceBase {
  kind: "cell" | "range";
  worksheet?: string;
  address: string;
  isExternalWorkbook: boolean;
}

export interface NamedRangeFormulaReference extends FormulaReferenceBase {
  kind: "named-range";
  worksheet?: string;
  name: string;
}

export interface StructuredFormulaReference extends FormulaReferenceBase {
  kind: "structured-reference";
  tableName?: string;
  specifiers: string[];
  columnNames: string[];
  usesCurrentRow: boolean;
}

export type FormulaReference =
  | A1FormulaReference
  | NamedRangeFormulaReference
  | StructuredFormulaReference;

export interface FormulaFunctionArgument {
  index: number;
  raw: string;
  startIndex: number;
  endIndex: number;
}

export interface FormulaFunctionCall {
  name: string;
  raw: string;
  startIndex: number;
  endIndex: number;
  arguments: FormulaFunctionArgument[];
}

export type FormulaExpressionKind = "operator" | "function" | "parentheses" | "reference" | "literal";

export interface FormulaExpressionBase {
  kind: FormulaExpressionKind;
  raw: string;
  startIndex: number;
  endIndex: number;
}

export interface FormulaExpressionOperator extends FormulaExpressionBase {
  kind: "operator";
  operator: string;
  operands: FormulaExpressionNode[];
}

export interface FormulaExpressionFunction extends FormulaExpressionBase {
  kind: "function";
  name: string;
  arguments: FormulaExpressionNode[];
}

export interface FormulaExpressionParentheses extends FormulaExpressionBase {
  kind: "parentheses";
  expression: FormulaExpressionNode;
}

export interface FormulaExpressionReference extends FormulaExpressionBase {
  kind: "reference";
  reference: FormulaReference;
}

export interface FormulaExpressionLiteral extends FormulaExpressionBase {
  kind: "literal";
  value: string;
}

export type FormulaExpressionNode =
  | FormulaExpressionOperator
  | FormulaExpressionFunction
  | FormulaExpressionParentheses
  | FormulaExpressionReference
  | FormulaExpressionLiteral;

export interface FormulaParseWarning {
  code: string;
  message: string;
  raw?: string;
}

export interface FormulaParseResult {
  formula: string;
  references: FormulaReference[];
  functions: FormulaFunctionCall[];
  warnings: FormulaParseWarning[];
}

export interface FormulaParser {
  parse(formula: string): FormulaParseResult;
}
