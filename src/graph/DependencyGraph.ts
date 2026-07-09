import type {
  DependencyCycle,
  DependencyEdge,
  DependencyGraphJSON,
  DependencyNode,
  DependencyRelationship
} from "../types";

export class DependencyGraph {
  private readonly nodes = new Map<string, DependencyNode>();
  private readonly edges = new Map<string, DependencyEdge>();
  private readonly cycles: DependencyCycle[] = [];
  private readonly warnings = new Set<string>();

  constructor(private rootId?: string) {}

  setRoot(rootId: string): void {
    this.rootId = rootId;
  }

  addNode(node: DependencyNode): void {
    this.nodes.set(node.id, node);
  }

  addEdge(from: string, to: string, relationship: DependencyRelationship, source?: string): void {
    const id = `${from}->${to}:${relationship}:${source ?? ""}`;
    this.edges.set(id, { id, from, to, relationship, source });
  }

  addCycle(nodeIds: string[]): void {
    if (nodeIds.length < 2) {
      return;
    }

    const key = nodeIds.join("->");
    if (this.cycles.some((cycle) => cycle.nodeIds.join("->") === key)) {
      return;
    }

    this.cycles.push({ nodeIds });
  }

  addWarning(warning: string): void {
    if (warning.trim().length > 0) {
      this.warnings.add(warning);
    }
  }

  getNode(id: string): DependencyNode | undefined {
    return this.nodes.get(id);
  }

  getNodes(): DependencyNode[] {
    return [...this.nodes.values()];
  }

  getEdges(): DependencyEdge[] {
    return [...this.edges.values()];
  }

  toJSON(): DependencyGraphJSON {
    return {
      rootId: this.rootId,
      generatedAt: new Date().toISOString(),
      nodes: this.getNodes().sort((left, right) => left.id.localeCompare(right.id)),
      edges: this.getEdges().sort((left, right) => left.id.localeCompare(right.id)),
      cycles: [...this.cycles],
      warnings: [...this.warnings]
    };
  }
}

