import type { CellPrimitiveValue, CellSnapshotType } from "./workbook";

export interface CellAddressObject {
  worksheet?: string;
  address: string;
}

export type CellAddressInput = string | CellAddressObject;

export type DependencyNodeType = CellSnapshotType | "missing";

export interface DependencyNode {
  id: string;
  worksheet: string;
  address: string;
  formula: string | null;
  value: CellPrimitiveValue;
  type: DependencyNodeType;
}

export type DependencyRelationship =
  | "precedent"
  | "dependent"
  | "range-member"
  | "named-range"
  | "structured-reference";

export interface DependencyEdge {
  id: string;
  from: string;
  to: string;
  relationship: DependencyRelationship;
  source?: string;
}

export interface DependencyCycle {
  nodeIds: string[];
}

export interface DependencyGraphJSON {
  rootId?: string;
  generatedAt: string;
  nodes: DependencyNode[];
  edges: DependencyEdge[];
  cycles: DependencyCycle[];
  warnings: string[];
}

export type DependencyDirection = "precedents" | "dependents" | "both";

export interface BuildGraphOptions {
  direction?: DependencyDirection;
  maxDepth?: number;
  includeRoot?: boolean;
  maxRangeCells?: number;
}

export interface DependencyQueryResult {
  root: DependencyNode;
  nodes: DependencyNode[];
  edges: DependencyEdge[];
  graph: DependencyGraphJSON;
  warnings: string[];
  cycles: DependencyCycle[];
}

