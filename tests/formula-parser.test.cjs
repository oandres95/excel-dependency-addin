const assert = require("node:assert/strict");
const { describe, it } = require("node:test");
const { ExcelFormulaParser, parseFormulaExpression } = require("../.test-build/formula-parser");

describe("ExcelFormulaParser", () => {
  it("extracts A1 references, sheet references, ranges, names and structured references", () => {
    const parser = new ExcelFormulaParser();
    const result = parser.parse("=SUM($A$1:B2,'Other Sheet'!C3,InputRange,Revenue[Amount])");

    assert.ok(result.references.some((reference) => reference.kind === "range" && reference.address === "A1:B2"));
    assert.ok(
      result.references.some(
        (reference) => reference.kind === "cell" && reference.worksheet === "Other Sheet" && reference.address === "C3"
      )
    );
    assert.ok(result.references.some((reference) => reference.kind === "named-range" && reference.name === "InputRange"));
    assert.ok(
      result.references.some(
        (reference) =>
          reference.kind === "structured-reference" &&
          reference.tableName === "Revenue" &&
          reference.columnNames[0] === "Amount"
      )
    );
  });

  it("ignores references inside string literals", () => {
    const parser = new ExcelFormulaParser();
    const result = parser.parse('=IF(A1>0,"B2",C3)');

    assert.deepEqual(
      result.references.map((reference) => reference.raw),
      ["A1", "C3"]
    );
  });

  it("extracts current-row structured references with nested column brackets", () => {
    const parser = new ExcelFormulaParser();
    const result = parser.parse("=[@[Projected Cost]]-[@[Actual Cost]]");

    assert.deepEqual(
      result.references.map((reference) => ({
        raw: reference.raw,
        columnNames: reference.columnNames,
        usesCurrentRow: reference.usesCurrentRow
      })),
      [
        { raw: "[@[Projected Cost]]", columnNames: ["Projected Cost"], usesCurrentRow: true },
        { raw: "[@[Actual Cost]]", columnNames: ["Actual Cost"], usesCurrentRow: true }
      ]
    );
  });

  it("extracts function calls and arguments", () => {
    const parser = new ExcelFormulaParser();
    const result = parser.parse("=+VLOOKUP(E3,'PERSONAL MONTHLY BUDGET'!B47:E70,4,FALSE)");

    assert.equal(result.functions.length, 1);
    assert.equal(result.functions[0].name, "VLOOKUP");
    assert.deepEqual(
      result.functions[0].arguments.map((argument) => argument.raw),
      ["E3", "'PERSONAL MONTHLY BUDGET'!B47:E70", "4", "FALSE"]
    );
  });

  it("parses mathematical expression layers with operator precedence and parentheses", () => {
    const parser = new ExcelFormulaParser();
    const formula = "=IF(K4=1,K5,(K7+K6*K8)*(1-K9)+K10*(1-G7)*K9)";
    const result = parser.parse(formula);
    const valueIfFalse = result.functions[0].arguments[2];
    const expression = parseFormulaExpression(formula, result.references, valueIfFalse.startIndex, valueIfFalse.endIndex);

    assert.equal(expression.kind, "operator");
    assert.equal(expression.operator, "+");
    assert.equal(expression.operands[0].kind, "operator");
    assert.equal(expression.operands[0].operator, "*");
    assert.equal(expression.operands[0].operands[0].kind, "parentheses");
    assert.equal(expression.operands[1].kind, "operator");
    assert.equal(expression.operands[1].operator, "*");
  });
});
