const assert = require("node:assert/strict");
const { describe, it } = require("node:test");
const { DependencyAnalysisEngine } = require("../.test-build/dependency-engine");
const { workbookFixture } = require("./workbook-fixture.cjs");

describe("DependencyAnalysisEngine", () => {
  it("returns direct precedents for a formula cell", async () => {
    const engine = new DependencyAnalysisEngine(workbookFixture);
    const result = await engine.getPrecedents("Model!B1");

    assert.deepEqual(
      result.nodes.map((node) => node.id).sort(),
      ["Model!A1", "Model!A2"]
    );
    assert.equal(result.edges.length, 2);
  });

  it("returns direct dependents from the reverse index", async () => {
    const engine = new DependencyAnalysisEngine(workbookFixture);
    const result = await engine.getDependents("Model!A1");
    const ids = result.nodes.map((node) => node.id);

    assert.ok(ids.includes("Model!B1"));
    assert.ok(ids.includes("Model!C1"));
  });

  it("detects circular references while building a graph", async () => {
    const engine = new DependencyAnalysisEngine(workbookFixture);
    const graph = await engine.buildDependencyGraph("Model!C2", {
      direction: "precedents",
      maxDepth: 8
    });

    assert.deepEqual(graph.cycles, [{ nodeIds: ["Model!C2", "Model!D2", "Model!C2"] }]);
  });
});

