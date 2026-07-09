import type {
  FormulaExpressionFunction,
  FormulaExpressionLiteral,
  FormulaExpressionNode,
  FormulaExpressionOperator,
  FormulaExpressionParentheses,
  FormulaExpressionReference,
  FormulaReference
} from "../types";

type ExpressionTokenKind = "reference" | "identifier" | "literal" | "operator" | "openParen" | "closeParen" | "separator";

interface ExpressionToken {
  kind: ExpressionTokenKind;
  raw: string;
  startIndex: number;
  endIndex: number;
  reference?: FormulaReference;
}

const BINARY_PRECEDENCE: Record<string, number> = {
  "=": 1,
  "<>": 1,
  "<": 1,
  ">": 1,
  "<=": 1,
  ">=": 1,
  "&": 2,
  "+": 3,
  "-": 3,
  "*": 4,
  "/": 4,
  "^": 5
};

const UNARY_PRECEDENCE = 6;
const PERCENT_PRECEDENCE = 7;

export function parseFormulaExpression(
  formula: string,
  references: FormulaReference[],
  startIndex = 0,
  endIndex = formula.length
): FormulaExpressionNode | null {
  const tokens = tokenizeExpression(formula, references, startIndex, endIndex);
  if (tokens.length === 0) {
    return null;
  }

  return new ExpressionParser(formula, tokens).parse();
}

class ExpressionParser {
  private position = 0;

  constructor(
    private readonly formula: string,
    private readonly tokens: ExpressionToken[]
  ) {}

  parse(): FormulaExpressionNode | null {
    return this.parseExpression(0);
  }

  private parseExpression(minPrecedence: number): FormulaExpressionNode | null {
    let left = this.parsePrefix();
    if (!left) {
      return null;
    }

    while (true) {
      const token = this.peek();
      if (!token || token.kind !== "operator") {
        break;
      }

      if (token.raw === "%") {
        if (PERCENT_PRECEDENCE < minPrecedence) {
          break;
        }

        const operator = this.consume();
        left = this.createOperatorNode(operator.raw, [left], left.startIndex, operator.endIndex);
        continue;
      }

      const precedence = BINARY_PRECEDENCE[token.raw];
      if (!precedence || precedence < minPrecedence) {
        break;
      }

      const operator = this.consume();
      const isRightAssociative = operator.raw === "^";
      const right = this.parseExpression(precedence + (isRightAssociative ? 0 : 1));
      if (!right) {
        break;
      }

      left = this.createOperatorNode(operator.raw, [left, right], left.startIndex, right.endIndex);
    }

    return left;
  }

  private parsePrefix(): FormulaExpressionNode | null {
    const token = this.peek();
    if (!token) {
      return null;
    }

    if (token.kind === "operator" && (token.raw === "+" || token.raw === "-")) {
      const operator = this.consume();
      const operand = this.parseExpression(UNARY_PRECEDENCE);
      if (!operand) {
        return this.createLiteralNode(operator);
      }

      if (operator.raw === "+") {
        return operand;
      }

      return this.createOperatorNode(operator.raw, [operand], operator.startIndex, operand.endIndex);
    }

    if (token.kind === "openParen") {
      return this.parseParentheses();
    }

    if (token.kind === "identifier" && this.peek(1)?.kind === "openParen") {
      return this.parseFunction();
    }

    if (token.kind === "reference") {
      return this.createReferenceNode(this.consume());
    }

    if (token.kind === "literal" || token.kind === "identifier") {
      return this.createLiteralNode(this.consume());
    }

    return null;
  }

  private parseParentheses(): FormulaExpressionNode | null {
    const open = this.consume();
    const expression = this.parseExpression(0);
    const close = this.peek()?.kind === "closeParen" ? this.consume() : null;

    if (!expression) {
      return this.createLiteralNode({
        ...open,
        endIndex: close?.endIndex ?? open.endIndex,
        raw: this.formula.slice(open.startIndex, close?.endIndex ?? open.endIndex)
      });
    }

    const endIndex = close?.endIndex ?? expression.endIndex;
    const node: FormulaExpressionParentheses = {
      kind: "parentheses",
      raw: this.formula.slice(open.startIndex, endIndex),
      startIndex: open.startIndex,
      endIndex,
      expression
    };
    return node;
  }

  private parseFunction(): FormulaExpressionNode {
    const name = this.consume();
    const open = this.consume();
    const args: FormulaExpressionNode[] = [];
    let close: ExpressionToken | null = null;

    while (this.position < this.tokens.length) {
      const token = this.peek();
      if (!token) {
        break;
      }

      if (token.kind === "closeParen") {
        close = this.consume();
        break;
      }

      if (token.kind === "separator") {
        this.consume();
        continue;
      }

      const argument = this.parseExpression(0);
      if (argument) {
        args.push(argument);
      }

      if (this.peek()?.kind === "separator") {
        this.consume();
      }
    }

    const endIndex = close?.endIndex ?? args.at(-1)?.endIndex ?? open.endIndex;
    const node: FormulaExpressionFunction = {
      kind: "function",
      name: name.raw.toUpperCase(),
      raw: this.formula.slice(name.startIndex, endIndex),
      startIndex: name.startIndex,
      endIndex,
      arguments: args
    };
    return node;
  }

  private createOperatorNode(
    operator: string,
    operands: FormulaExpressionNode[],
    startIndex: number,
    endIndex: number
  ): FormulaExpressionOperator {
    return {
      kind: "operator",
      operator,
      raw: this.formula.slice(startIndex, endIndex),
      startIndex,
      endIndex,
      operands
    };
  }

  private createReferenceNode(token: ExpressionToken): FormulaExpressionReference {
    return {
      kind: "reference",
      raw: token.raw,
      startIndex: token.startIndex,
      endIndex: token.endIndex,
      reference: token.reference as FormulaReference
    };
  }

  private createLiteralNode(token: ExpressionToken): FormulaExpressionLiteral {
    return {
      kind: "literal",
      raw: token.raw,
      startIndex: token.startIndex,
      endIndex: token.endIndex,
      value: token.raw
    };
  }

  private peek(offset = 0): ExpressionToken | undefined {
    return this.tokens[this.position + offset];
  }

  private consume(): ExpressionToken {
    return this.tokens[this.position++];
  }
}

function tokenizeExpression(
  formula: string,
  references: FormulaReference[],
  startIndex: number,
  endIndex: number
): ExpressionToken[] {
  const tokens: ExpressionToken[] = [];
  const referencesByStart = createReferenceLookup(references, startIndex, endIndex);
  let index = startIndex;

  while (index < endIndex) {
    const char = formula[index];

    if (/\s/.test(char)) {
      index += 1;
      continue;
    }

    if (tokens.length === 0 && index === startIndex && char === "=") {
      index += 1;
      continue;
    }

    const reference = referencesByStart.get(index);
    if (reference) {
      tokens.push({
        kind: "reference",
        raw: formula.slice(reference.startIndex, reference.endIndex),
        startIndex: reference.startIndex,
        endIndex: reference.endIndex,
        reference
      });
      index = reference.endIndex;
      continue;
    }

    if (char === '"') {
      const stringEnd = readStringEnd(formula, index, endIndex);
      tokens.push({
        kind: "literal",
        raw: formula.slice(index, stringEnd),
        startIndex: index,
        endIndex: stringEnd
      });
      index = stringEnd;
      continue;
    }

    if (char === "(") {
      tokens.push({ kind: "openParen", raw: char, startIndex: index, endIndex: index + 1 });
      index += 1;
      continue;
    }

    if (char === ")") {
      tokens.push({ kind: "closeParen", raw: char, startIndex: index, endIndex: index + 1 });
      index += 1;
      continue;
    }

    if (char === "," || char === ";") {
      tokens.push({ kind: "separator", raw: char, startIndex: index, endIndex: index + 1 });
      index += 1;
      continue;
    }

    const twoCharOperator = formula.slice(index, index + 2);
    if (["<>", "<=", ">="].includes(twoCharOperator)) {
      tokens.push({ kind: "operator", raw: twoCharOperator, startIndex: index, endIndex: index + 2 });
      index += 2;
      continue;
    }

    if ("+-*/^&=<>%".includes(char)) {
      tokens.push({ kind: "operator", raw: char, startIndex: index, endIndex: index + 1 });
      index += 1;
      continue;
    }

    const numberEnd = readNumberEnd(formula, index, endIndex);
    if (numberEnd > index) {
      tokens.push({
        kind: "literal",
        raw: formula.slice(index, numberEnd),
        startIndex: index,
        endIndex: numberEnd
      });
      index = numberEnd;
      continue;
    }

    const identifierEnd = readIdentifierEnd(formula, index, endIndex);
    if (identifierEnd > index) {
      tokens.push({
        kind: "identifier",
        raw: formula.slice(index, identifierEnd),
        startIndex: index,
        endIndex: identifierEnd
      });
      index = identifierEnd;
      continue;
    }

    tokens.push({
      kind: "literal",
      raw: char,
      startIndex: index,
      endIndex: index + 1
    });
    index += 1;
  }

  return tokens;
}

function createReferenceLookup(
  references: FormulaReference[],
  startIndex: number,
  endIndex: number
): Map<number, FormulaReference> {
  const lookup = new Map<number, FormulaReference>();
  const scopedReferences = references
    .filter((reference) => reference.startIndex >= startIndex && reference.endIndex <= endIndex)
    .sort((a, b) => a.startIndex - b.startIndex || b.endIndex - a.endIndex);

  for (const reference of scopedReferences) {
    if (!lookup.has(reference.startIndex)) {
      lookup.set(reference.startIndex, reference);
    }
  }

  return lookup;
}

function readStringEnd(formula: string, startIndex: number, endIndex: number): number {
  let index = startIndex + 1;
  while (index < endIndex) {
    if (formula[index] === '"') {
      if (formula[index + 1] === '"') {
        index += 2;
        continue;
      }
      return index + 1;
    }
    index += 1;
  }
  return endIndex;
}

function readNumberEnd(formula: string, startIndex: number, endIndex: number): number {
  const match = /^(?:\d+(?:\.\d*)?|\.\d+)(?:E[+-]?\d+)?/i.exec(formula.slice(startIndex, endIndex));
  return match ? startIndex + match[0].length : startIndex;
}

function readIdentifierEnd(formula: string, startIndex: number, endIndex: number): number {
  if (!/[A-Za-z_\\]/.test(formula[startIndex])) {
    return startIndex;
  }

  let index = startIndex + 1;
  while (index < endIndex && /[A-Za-z0-9_.\\]/.test(formula[index])) {
    index += 1;
  }
  return index;
}
