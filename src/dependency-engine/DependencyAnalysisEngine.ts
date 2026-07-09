import { MemoryCache } from "../cache";
import { ExcelFormulaParser } from "../formula-parser";
import { DependencyGraph } from "../graph";
import { ReferenceResolver, type ResolvedCellReference } from "../reference-resolver";
import {
  cellId,
  normalizeCellAddress,
  normalizeWorksheetName,
  parseCellId,
  splitQualifiedReference
} from "../reference-resolver/address";
import type {
  BuildGraphOptions,
  CellAddressInput,
  CellSnapshot,
  DependencyGraphJSON,
  DependencyNode,
  DependencyQueryResult,
  FormulaParseWarning,
  WorkbookDataProvider,
  WorkbookSnapshot
} from "../types";

interface DependencyIndex {
  precedentsByCell: Map<string, ResolvedCellReference[]>;
  dependentsByCell: Map<string, ResolvedCellReference[]>;
  warnings: string[];
}

export interface DependencyAnalysisEngineOptions {
  maxRangeCells?: number;
}

export class DependencyAnalysisEngine {
  private snapshot: WorkbookSnapshot | null;
  private readonly provider: WorkbookDataProvider | null;
  private readonly parser = new ExcelFormulaParser();
  private readonly indexCache = new MemoryCache<string, DependencyIndex>();
  private readonly nodeCache = new MemoryCache<string, DependencyNode>();
  private lastGraph: DependencyGraphJSON | null = null;

  constructor(source: WorkbookSnapshot | WorkbookDataProvider, private readonly options: DependencyAnalysisEngineOptions = {}) {
    if ("loadSnapshot" in source) {
      this.provider = source;
      this.snapshot = null;
    } else {
      this.provider = null;
      this.snapshot = source;
    }
  }

  async refreshSnapshot(): Promise<WorkbookSnapshot> {
    if (!this.provider) {
      if (!this.snapshot) {
        throw new Error("No workbook snapshot is available.");
      }
      return this.snapshot;
    }

    this.snapshot = await this.provider.loadSnapshot();
    this.indexCache.clear();
    this.nodeCache.clear();
    this.lastGraph = null;
    return this.snapshot;
  }

  async getPrecedents(cellAddress: CellAddressInput, options: BuildGraphOptions = {}): Promise<DependencyQueryResult> {
    const snapshot = await this.ensureSnapshot();
    const root = this.resolveInput(cellAddress, snapshot.activeWorksheet);
    const rootNode = this.getNode(root.id);
    const index = await this.ensureIndex();
    const directReferences = index.precedentsByCell.get(root.id) ?? [];
    const graph = new DependencyGraph(root.id);

    graph.addNode(rootNode);
    for (const reference of directReferences) {
      const node = this.getNode(reference.id);
      graph.addNode(node);
      graph.addEdge(reference.id, root.id, reference.relationship, reference.source);
    }

    for (const warning of index.warnings) {
      graph.addWarning(warning);
    }

    if (options.maxDepth && options.maxDepth > 1) {
      this.expandGraph(graph, root.id, "precedents", options.maxDepth, index);
    }

    this.lastGraph = graph.toJSON();
    return this.toQueryResult(rootNode, this.lastGraph);
  }

  async getDependents(cellAddress: CellAddressInput, options: BuildGraphOptions = {}): Promise<DependencyQueryResult> {
    const snapshot = await this.ensureSnapshot();
    const root = this.resolveInput(cellAddress, snapshot.activeWorksheet);
    const rootNode = this.getNode(root.id);
    const index = await this.ensureIndex();
    const directReferences = index.dependentsByCell.get(root.id) ?? [];
    const graph = new DependencyGraph(root.id);

    graph.addNode(rootNode);
    for (const reference of directReferences) {
      const node = this.getNode(reference.id);
      graph.addNode(node);
      graph.addEdge(root.id, reference.id, "dependent", reference.source);
    }

    for (const warning of index.warnings) {
      graph.addWarning(warning);
    }

    if (options.maxDepth && options.maxDepth > 1) {
      this.expandGraph(graph, root.id, "dependents", options.maxDepth, index);
    }

    this.lastGraph = graph.toJSON();
    return this.toQueryResult(rootNode, this.lastGraph);
  }

  async buildDependencyGraph(cellAddress: CellAddressInput, options: BuildGraphOptions = {}): Promise<DependencyGraphJSON> {
    const snapshot = await this.ensureSnapshot();
    const root = this.resolveInput(cellAddress, snapshot.activeWorksheet);
    const rootNode = this.getNode(root.id);
    const index = await this.ensureIndex();
    const graph = new DependencyGraph(root.id);
    const direction = options.direction ?? "precedents";
    const maxDepth = options.maxDepth ?? 25;

    graph.addNode(rootNode);
    this.expandGraph(graph, root.id, direction, maxDepth, index);

    for (const warning of index.warnings) {
      graph.addWarning(warning);
    }

    this.lastGraph = graph.toJSON();
    return this.lastGraph;
  }

  exportGraphAsJSON(graph: DependencyGraphJSON | null = this.lastGraph): string {
    if (!graph) {
      throw new Error("No dependency graph has been built yet.");
    }

    return JSON.stringify(graph, null, 2);
  }

  private async ensureSnapshot(): Promise<WorkbookSnapshot> {
    if (this.snapshot) {
      return this.snapshot;
    }

    return this.refreshSnapshot();
  }

  private async ensureIndex(): Promise<DependencyIndex> {
    const snapshot = await this.ensureSnapshot();
    const cached = this.indexCache.get(snapshot.id);
    if (cached) {
      return cached;
    }

    const resolver = new ReferenceResolver(snapshot, this.parser, {
      maxRangeCells: this.options.maxRangeCells
    });

    const index: DependencyIndex = {
      precedentsByCell: new Map(),
      dependentsByCell: new Map(),
      warnings: []
    };

    for (const cell of this.getFormulaCells(snapshot)) {
      const parsed = this.parser.parse(cell.formula ?? "");
      for (const warning of parsed.warnings) {
        index.warnings.push(formatParseWarning(cell, warning));
      }

      const resolved = resolver.resolveReferences(parsed.references, {
        worksheet: cell.worksheet,
        address: cell.address
      });

      const targetId = cellId(cell.worksheet, cell.address);
      index.precedentsByCell.set(targetId, resolved.cells);

      for (const warning of resolved.warnings) {
        index.warnings.push(`${targetId}: ${warning}`);
      }

      for (const precedent of resolved.cells) {
        const dependents = index.dependentsByCell.get(precedent.id) ?? [];
        dependents.push({
          id: targetId,
          worksheet: cell.worksheet,
          address: cell.address,
          relationship: "dependent",
          source: precedent.source
        });
        index.dependentsByCell.set(precedent.id, dependents);
      }
    }

    index.warnings = [...new Set(index.warnings)];
    this.indexCache.set(snapshot.id, index);
    return index;
  }

  private expandGraph(
    graph: DependencyGraph,
    rootId: string,
    direction: "precedents" | "dependents" | "both",
    maxDepth: number,
    index: DependencyIndex
  ): void {
    const stack: Array<{ id: string; depth: number; path: string[] }> = [{ id: rootId, depth: 0, path: [] }];
    const expanded = new Set<string>();

    while (stack.length > 0) {
      const current = stack.pop();
      if (!current || current.depth >= maxDepth) {
        continue;
      }

      const expansionKey = `${direction}:${current.id}:${current.depth}`;
      if (expanded.has(expansionKey)) {
        continue;
      }
      expanded.add(expansionKey);

      const path = [...current.path, current.id];

      if (direction === "precedents" || direction === "both") {
        for (const reference of index.precedentsByCell.get(current.id) ?? []) {
          graph.addNode(this.getNode(reference.id));
          graph.addEdge(reference.id, current.id, reference.relationship, reference.source);
          this.queueNextNode(stack, graph, reference.id, current.depth, maxDepth, path);
        }
      }

      if (direction === "dependents" || direction === "both") {
        for (const reference of index.dependentsByCell.get(current.id) ?? []) {
          graph.addNode(this.getNode(reference.id));
          graph.addEdge(current.id, reference.id, "dependent", reference.source);
          this.queueNextNode(stack, graph, reference.id, current.depth, maxDepth, path);
        }
      }
    }
  }

  private queueNextNode(
    stack: Array<{ id: string; depth: number; path: string[] }>,
    graph: DependencyGraph,
    nextId: string,
    currentDepth: number,
    maxDepth: number,
    path: string[]
  ): void {
    const cycleStart = path.indexOf(nextId);
    if (cycleStart !== -1) {
      graph.addCycle([...path.slice(cycleStart), nextId]);
      return;
    }

    if (currentDepth + 1 < maxDepth) {
      stack.push({ id: nextId, depth: currentDepth + 1, path });
    }
  }

  private resolveInput(input: CellAddressInput, defaultWorksheet: string): { id: string; worksheet: string; address: string } {
    if (typeof input !== "string") {
      const worksheet = normalizeWorksheetName(input.worksheet ?? defaultWorksheet);
      const address = normalizeCellAddress(input.address);
      return { worksheet, address, id: cellId(worksheet, address) };
    }

    const split = splitQualifiedReference(input);
    const worksheet = normalizeWorksheetName(split.worksheet ?? defaultWorksheet);
    const address = normalizeCellAddress(split.reference);
    return { worksheet, address, id: cellId(worksheet, address) };
  }

  private getNode(id: string): DependencyNode {
    const cached = this.nodeCache.get(id);
    if (cached) {
      return cached;
    }

    const { worksheet, address } = parseCellId(id);
    const snapshot = this.snapshot;
    const cell = snapshot ? this.findCell(snapshot, worksheet, address) : undefined;
    const node: DependencyNode = cell
      ? {
          id,
          worksheet: cell.worksheet,
          address: cell.address,
          formula: cell.formula,
          value: cell.value,
          type: cell.type
        }
      : {
          id,
          worksheet,
          address,
          formula: null,
          value: null,
          type: "missing"
        };

    this.nodeCache.set(id, node);
    return node;
  }

  private findCell(snapshot: WorkbookSnapshot, worksheet: string, address: string): CellSnapshot | undefined {
    const normalizedWorksheet = worksheet.toLowerCase();
    const normalizedAddress = normalizeCellAddress(address);
    return snapshot.worksheets
      .find((sheet) => sheet.name.toLowerCase() === normalizedWorksheet)
      ?.cells.find((cell) => normalizeCellAddress(cell.address) === normalizedAddress);
  }

  private getFormulaCells(snapshot: WorkbookSnapshot): CellSnapshot[] {
    return snapshot.worksheets.flatMap((worksheet) =>
      worksheet.cells.filter((cell) => cell.formula?.trim().startsWith("="))
    );
  }

  private toQueryResult(root: DependencyNode, graph: DependencyGraphJSON): DependencyQueryResult {
    return {
      root,
      nodes: graph.nodes.filter((node) => node.id !== root.id),
      edges: graph.edges,
      graph,
      warnings: graph.warnings,
      cycles: graph.cycles
    };
  }
}

function formatParseWarning(cell: CellSnapshot, warning: FormulaParseWarning): string {
  return `${cell.worksheet}!${cell.address}: ${warning.message}`;
}

