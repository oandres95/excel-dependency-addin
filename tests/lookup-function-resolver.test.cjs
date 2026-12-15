const assert = require("node:assert/strict");
const { describe, it } = require("node:test");
const { resolveLookupFunctionResult } = require("../.test-build/dependency-engine");
const { ExcelFormulaParser } = require("../.test-build/formula-parser");

const parser = new ExcelFormulaParser();

describe("resolveLookupFunctionResult", () => {
  it("resolves an exact VLOOKUP to the returned cell inside the table array", () => {
    const result = resolveFormula("=+VLOOKUP(F7,CapBudgWS!A18:K21,3,FALSE)", [
      group("F7", [node("Sheet3", "F7", "Revenues")]),
      group("CapBudgWS!A18:K21", [
        node("CapBudgWS", "A18", "Revenues"),
        node("CapBudgWS", "C18", "Do not enter")
      ])
    ]);

    assertResult(result, "CapBudgWS", "C18", "Do not enter");
  });

  it("does not guess the returned cell for approximate VLOOKUPs", () => {
    const result = resolveFormula("=VLOOKUP(F7,CapBudgWS!A18:K21,3,TRUE)", [
      group("F7", [node("Sheet3", "F7", "Revenues")]),
      group("CapBudgWS!A18:K21", [node("CapBudgWS", "A18", "Revenues")])
    ]);

    assert.equal(result, null);
  });

  it("resolves exact HLOOKUPs", () => {
    const result = resolveFormula("=HLOOKUP(B1,Data!A1:C3,3,FALSE)", [
      group("B1", [node("Model", "B1", "Revenue")]),
      group("Data!A1:C3", [
        node("Data", "A1", "Cost"),
        node("Data", "B1", "Revenue"),
        node("Data", "C1", "Profit"),
        node("Data", "B3", 125)
      ])
    ]);

    assertResult(result, "Data", "B3", 125);
  });

  it("resolves exact MATCHs to the matched cell while returning the 1-based position", () => {
    const result = resolveFormula("=MATCH(E1,Data!A1:A3,0)", [
      group("E1", [node("Model", "E1", "Food")]),
      group("Data!A1:A3", [
        node("Data", "A1", "Rent"),
        node("Data", "A2", "Food"),
        node("Data", "A3", "Tax")
      ])
    ]);

    assertResult(result, "Data", "A2", 2);
  });

  it("resolves INDEX with literal row and column numbers", () => {
    const result = resolveFormula("=INDEX(Data!A1:C3,2,3)", [
      group("Data!A1:C3", [node("Data", "C2", "Target")])
    ]);

    assertResult(result, "Data", "C2", "Target");
  });

  it("resolves INDEX/MATCH combinations", () => {
    const result = resolveFormula("=INDEX(Data!B1:B3,MATCH(E1,Data!A1:A3,0))", [
      group("E1", [node("Model", "E1", "Food")]),
      group("Data!A1:A3", [
        node("Data", "A1", "Rent"),
        node("Data", "A2", "Food"),
        node("Data", "A3", "Tax")
      ]),
      group("Data!B1:B3", [
        node("Data", "B1", 10),
        node("Data", "B2", 20),
        node("Data", "B3", 30)
      ])
    ]);

    assertResult(result, "Data", "B2", 20);
  });

  it("resolves exact XLOOKUPs", () => {
    const result = resolveFormula("=XLOOKUP(E1,Data!A1:A3,Data!C1:C3)", [
      group("E1", [node("Model", "E1", "Food")]),
      group("Data!A1:A3", [
        node("Data", "A1", "Rent"),
        node("Data", "A2", "Food"),
        node("Data", "A3", "Tax")
      ]),
      group("Data!C1:C3", [
        node("Data", "C1", 100),
        node("Data", "C2", 200),
        node("Data", "C3", 300)
      ])
    ]);

    assertResult(result, "Data", "C2", 200);
  });

  it("resolves SUMIFS to the matching sum-range cells", () => {
    const result = resolveFormula('=SUMIFS(Data!C1:C4,Data!A1:A4,"Food",Data!B1:B4,">10")', [
      group("Data!A1:A4", [
        node("Data", "A1", "Food"),
        node("Data", "A2", "Rent"),
        node("Data", "A3", "Food"),
        node("Data", "A4", "Food")
      ]),
      group("Data!B1:B4", [
        node("Data", "B1", 5),
        node("Data", "B2", 20),
        node("Data", "B3", 15),
        node("Data", "B4", 30)
      ]),
      group("Data!C1:C4", [
        node("Data", "C1", 100),
        node("Data", "C2", 200),
        node("Data", "C3", 300),
        node("Data", "C4", 400)
      ])
    ]);

    assert.deepEqual(
      result.targets.map((target) => target.address),
      ["C3", "C4"]
    );
    assert.equal(result.value, 700);
  });

  it("resolves COUNTIFS to matching criteria cells", () => {
    const result = resolveFormula('=COUNTIFS(Data!A1:A4,"Food",Data!B1:B4,">10")', [
      group("Data!A1:A4", [
        node("Data", "A1", "Food"),
        node("Data", "A2", "Rent"),
        node("Data", "A3", "Food"),
        node("Data", "A4", "Food")
      ]),
      group("Data!B1:B4", [
        node("Data", "B1", 5),
        node("Data", "B2", 20),
        node("Data", "B3", 15),
        node("Data", "B4", 30)
      ])
    ]);

    assert.deepEqual(
      result.targets.map((target) => target.address),
      ["A3", "A4"]
    );
    assert.equal(result.value, 2);
  });

  it("resolves simple INDIRECT addresses", () => {
    const result = resolveFormula('=INDIRECT("Data!C2")', [], "Model");

    assertResult(result, "Data", "C2", null);
  });
});

function resolveFormula(formula, groups, currentWorksheet = "Model") {
  const parsed = parser.parse(formula);
  return resolveLookupFunctionResult(parsed.functions[0], parsed.references, groups, currentWorksheet);
}

function assertResult(result, worksheet, address, value) {
  assert.ok(result);
  assert.equal(result.worksheet, worksheet);
  assert.equal(result.address, address);
  assert.equal(result.value, value);
  assert.deepEqual(result.targets[0], { worksheet, address, value: result.targets[0].value });
}

function group(source, nodes) {
  return { source, nodes };
}

function node(worksheet, address, value, formula = null) {
  return {
    id: `${worksheet}!${address}`,
    worksheet,
    address,
    formula,
    value,
    type: formula ? "formula" : value === null || value === "" ? "blank" : "value"
  };
}
