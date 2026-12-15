const assert = require("node:assert/strict");
const { describe, it } = require("node:test");
const { resolvePivotSource, resolveRangeTarget, resolveTableTarget } = require("../.test-build/pivot-source");

describe("PivotSourceResolver", () => {
  const tables = [
    {
      name: "SalesTable",
      worksheet: "Sales",
      address: "Sales!$A$1:$F$100"
    }
  ];

  it("resolves local table sources to the table address", () => {
    const result = resolvePivotSource("LocalTable", "SalesTable", tables);

    assert.equal(result.kind, "local-table");
    assert.deepEqual(result.target, {
      worksheet: "Sales",
      address: "A1:F100",
      label: "SalesTable"
    });
  });

  it("resolves local range sources to worksheet ranges", () => {
    const result = resolvePivotSource("LocalRange", "'Input Data'!$B$2:$D$20", []);

    assert.equal(result.kind, "local-range");
    assert.deepEqual(result.target, {
      worksheet: "Input Data",
      address: "B2:D20",
      label: "Input Data!B2:D20"
    });
  });

  it("classifies likely Power Query/Data Model sources with query clues", () => {
    const result = resolvePivotSource("Unknown", "", [], [
      { name: "SalesQuery", loadedTo: "DataModel", loadedToDataModel: true, rowsLoadedCount: 1200 }
    ]);

    assert.equal(result.kind, "power-query");
    assert.equal(result.relatedQueries[0].name, "SalesQuery");
    assert.ok(result.messages.some((message) => message.includes("Power Query")));
  });

  it("keeps unknown sources honest when no local target or query clue exists", () => {
    const result = resolvePivotSource("Unknown", "", []);

    assert.equal(result.kind, "unknown");
    assert.equal(result.target, undefined);
  });

  it("matches table source names even when workbook or sheet prefixes appear", () => {
    const result = resolveTableTarget("'[Book1.xlsx]Sales'!SalesTable", tables);

    assert.deepEqual(result, {
      worksheet: "Sales",
      address: "A1:F100",
      label: "SalesTable"
    });
  });

  it("ignores non-range source strings when resolving ranges", () => {
    assert.equal(resolveRangeTarget("PowerQueryConnection"), undefined);
  });
});
