import { DependencyAnalysisEngine } from "../dependency-engine";
import { ExcelFormulaParser, parseFormulaExpression } from "../formula-parser";
import { OfficeWorkbookProvider, SampleWorkbookProvider } from "../office";
import { expandRangeToCells, isRangeAddress, normalizeRangeAddress, splitQualifiedReference } from "../reference-resolver/address";
import type {
  DependencyEdge,
  DependencyGraphJSON,
  DependencyNode,
  FormulaExpressionNode,
  FormulaExpressionReference,
  FormulaFunctionArgument,
  FormulaFunctionCall,
  FormulaReference,
  WorkbookDataProvider,
  WorkbookSnapshot
} from "../types";
import "./styles.css";

const TRACE_PRECEDENTS_ACTION = "TracePrecedents";
const TRACE_DEPENDENTS_ACTION = "TraceDependents";
const DEFAULT_PRECEDENTS_SHORTCUT = "Ctrl+W";
const DEFAULT_DEPENDENTS_SHORTCUT = "Ctrl+Shift+W";
const HIGHLIGHT_COLOR = "#FF33CC";

type DependencyRunMode = "precedents" | "dependents";
type RunMode = DependencyRunMode | "graph";
type NavigatorRowKind =
  | "root"
  | "formula"
  | "function"
  | "argument"
  | "group"
  | "cell"
  | "operator"
  | "parentheses"
  | "literal"
  | "reference"
  | "empty";

interface OfficeActionsApi {
  associate?: (actionId: string, actionFunction: () => void | Promise<void | string | undefined>) => void;
  getShortcuts?: () => Promise<Record<string, string | null>>;
  replaceShortcuts?: (shortcuts: Record<string, string | null>) => Promise<void>;
  areShortcutsInUse?: (shortcuts: string[]) => Promise<Array<{ shortcut: string; inUse: boolean }>>;
}

interface NavigatorPayload {
  mode: RunMode;
  rootId?: string;
  rows: NavigatorRow[];
  nodes: Array<{
    id: string;
    worksheet: string;
    address: string;
    formula: string | null;
    value: string;
    type: string;
    isRoot: boolean;
  }>;
  edges: Array<{
    from: string;
    to: string;
    relationship: string;
    source?: string;
  }>;
}

interface NavigatorRow {
  id: string;
  kind: NavigatorRowKind;
  level: number;
  label: string;
  info: string;
  value: string;
  location: string;
  nodeId?: string;
  parentId?: string;
  hasChildren?: boolean;
  defaultExpanded?: boolean;
  highlight: HighlightTarget[];
}

interface NavigatorGroup {
  id: string;
  source: string;
  label: string;
  info: string;
  value: string;
  location: string;
  nodes: DependencyNode[];
  highlight: HighlightTarget[];
}

interface NavigatorFormulaModel {
  formula: string;
  references: FormulaReference[];
  functions: FormulaFunctionCall[];
}

interface NavigatorBuildContext {
  graph: DependencyGraphJSON;
  mode: RunMode;
  nodesById: Map<string, DependencyNode>;
  nextRowIndex: number;
}

interface HighlightTarget {
  worksheet: string;
  address: string;
}

interface ActiveHighlight extends HighlightTarget {
  fillColor: string | null;
}

let resolveAppReady: (app: TaskpaneApp) => void = () => undefined;
let rejectAppReady: (error: unknown) => void = () => undefined;
const appReady = new Promise<TaskpaneApp>((resolve, reject) => {
  resolveAppReady = resolve;
  rejectAppReady = reject;
});

class TaskpaneApp {
  private engine: DependencyAnalysisEngine | null = null;
  private currentGraph: DependencyGraphJSON | null = null;
  private navigatorDialog: Office.Dialog | null = null;
  private lastNavigatorPayload: NavigatorPayload | null = null;
  private activeHighlight: ActiveHighlight[] = [];
  private selectionSyncTimer = 0;
  private selectionClearTimer = 0;
  private highlightClearRetryTimer = 0;
  private highlightClearAttempts = 0;
  private suppressSelectionClearUntil = 0;
  private providerName = "Sample";

  constructor(private readonly root: HTMLElement) {}

  async start(): Promise<void> {
    this.renderShell();
    this.bindEvents();
    this.setStatus("Loading workbook snapshot...");

    const provider = await this.createProvider();
    this.engine = new DependencyAnalysisEngine(provider, { maxRangeCells: 10_000 });
    await this.refreshSnapshot();
    await this.registerSelectionWatcher();
    await this.loadShortcuts();
  }

  async traceSelection(mode: DependencyRunMode): Promise<void> {
    await this.syncSelectionFromExcel(false);
    await this.refreshSnapshot(false);
    await this.run(mode);
  }

  private async createProvider(): Promise<WorkbookDataProvider> {
    if (await isExcelHost()) {
      this.providerName = "Excel";
      return new OfficeWorkbookProvider();
    }

    this.providerName = "Sample";
    return new SampleWorkbookProvider();
  }

  private renderShell(): void {
    this.root.innerHTML = `
      <section class="app-shell">
        <header class="topbar">
          <div>
            <h1>Dependency Explorer</h1>
            <p id="providerLabel">Local engine</p>
          </div>
          <button id="refreshButton" class="icon-button" title="Refresh workbook snapshot" aria-label="Refresh workbook snapshot">Refresh</button>
        </header>

        <section class="controls-band">
          <label class="field">
            <span>Cell</span>
            <input id="cellInput" value="B1" spellcheck="false" />
          </label>
          <label class="field depth-field">
            <span>Depth</span>
            <input id="depthInput" type="number" min="1" max="50" value="8" />
          </label>
          <button id="selectionButton" class="secondary-button">Use Selection</button>
        </section>

        <section class="action-row" aria-label="Dependency actions">
          <button id="precedentsButton" class="primary-button">Precedents</button>
          <button id="dependentsButton" class="primary-button">Dependents</button>
          <button id="graphButton" class="secondary-button">Full Graph</button>
          <button id="navigatorButton" class="secondary-button" disabled>Navigator</button>
          <button id="exportButton" class="secondary-button" disabled>Export JSON</button>
        </section>

        <section class="shortcut-band" aria-label="Keyboard shortcuts">
          <div class="section-heading">
            <h2>Shortcuts</h2>
            <button id="resetShortcutsButton" class="secondary-button">Reset</button>
          </div>
          <div class="shortcut-grid">
            <label class="field">
              <span>Precedents</span>
              <input id="precedentsShortcutInput" value="${DEFAULT_PRECEDENTS_SHORTCUT}" spellcheck="false" />
            </label>
            <label class="field">
              <span>Dependents</span>
              <input id="dependentsShortcutInput" value="${DEFAULT_DEPENDENTS_SHORTCUT}" spellcheck="false" />
            </label>
            <button id="saveShortcutsButton" class="primary-button">Save</button>
          </div>
          <div id="shortcutStatus" class="shortcut-status"></div>
        </section>

        <div id="status" class="status">Ready</div>

        <section id="summary" class="summary-grid"></section>
        <section id="results" class="results"></section>
      </section>
    `;
  }

  private bindEvents(): void {
    this.getElement("refreshButton").addEventListener("click", () => void this.refreshSnapshot());
    this.getElement("selectionButton").addEventListener("click", () => void this.useSelection());
    this.getElement("precedentsButton").addEventListener("click", () => void this.run("precedents"));
    this.getElement("dependentsButton").addEventListener("click", () => void this.run("dependents"));
    this.getElement("graphButton").addEventListener("click", () => void this.run("graph"));
    this.getElement("navigatorButton").addEventListener("click", () => void this.openNavigator());
    this.getElement("exportButton").addEventListener("click", () => this.exportGraph());
    this.getElement("saveShortcutsButton").addEventListener("click", () => void this.saveShortcuts());
    this.getElement("resetShortcutsButton").addEventListener("click", () => void this.resetShortcuts());
    this.results.addEventListener("click", (event) => void this.handleResultClick(event));
    window.addEventListener("message", (event) => {
      if (event.origin && event.origin !== window.location.origin) {
        return;
      }
      void this.handleNavigatorMessage(event.data);
    });

    for (const input of [this.precedentsShortcutInput, this.dependentsShortcutInput]) {
      input.addEventListener("keydown", (event) => this.recordShortcut(event));
      input.addEventListener("blur", () => {
        input.value = normalizeShortcutText(input.value);
      });
    }
  }

  private async refreshSnapshot(syncSelection = true): Promise<void> {
    if (!this.engine) {
      return;
    }

    this.disableActions(true);
    this.setStatus("Reading workbook locally...");

    try {
      const snapshot = await this.engine.refreshSnapshot();
      this.renderSnapshotSummary(snapshot);
      if (syncSelection) {
        await this.useSelection(false);
      }
      this.setStatus(`Ready. Source: ${this.providerName}.`);
    } catch (error) {
      this.setStatus(errorToMessage(error), true);
    } finally {
      this.disableActions(false);
    }
  }

  private async useSelection(showStatus = true): Promise<void> {
    if (!(await isExcelHost())) {
      return;
    }

    try {
      const address = await getSelectedCellAddress();
      this.cellInput.value = address;
      if (showStatus) {
        this.setStatus(`Selected ${address}.`);
      }
    } catch (error) {
      if (showStatus) {
        this.setStatus(errorToMessage(error), true);
      }
    }
  }

  private async syncSelectionFromExcel(showStatus = false): Promise<void> {
    await this.useSelection(showStatus);
  }

  private async registerSelectionWatcher(): Promise<void> {
    if (!(await isExcelHost())) {
      return;
    }

    try {
      await Excel.run(async (context) => {
        context.workbook.onSelectionChanged.add(async () => {
          this.queueSelectionSync();
          this.queueManualHighlightClear();
        });
        await context.sync();
      });
    } catch (error) {
      this.shortcutStatus.textContent = `Selection sync unavailable: ${errorToMessage(error)}`;
    }
  }

  private queueSelectionSync(): void {
    window.clearTimeout(this.selectionSyncTimer);
    this.selectionSyncTimer = window.setTimeout(() => {
      void this.syncSelectionFromExcel(false);
    }, 120);
  }

  private queueManualHighlightClear(): void {
    window.clearTimeout(this.selectionClearTimer);
    if (this.activeHighlight.length === 0) {
      return;
    }

    this.selectionClearTimer = window.setTimeout(() => {
      if (Date.now() < this.suppressSelectionClearUntil) {
        return;
      }
      void this.clearHighlight();
    }, 180);
  }

  private async run(mode: RunMode): Promise<void> {
    if (!this.engine) {
      return;
    }

    const cell = this.cellInput.value.trim();
    const depth = this.depth;
    if (!cell) {
      this.setStatus("Enter a cell address first.", true);
      return;
    }

    this.disableActions(true);
    this.setStatus("Analyzing formulas locally...");

    try {
      await this.clearHighlight();
      if (mode === "precedents") {
        const result = await this.engine.getPrecedents(cell, { maxDepth: depth });
        this.currentGraph = result.graph;
      } else if (mode === "dependents") {
        const result = await this.engine.getDependents(cell, { maxDepth: depth });
        this.currentGraph = result.graph;
      } else {
        this.currentGraph = await this.engine.buildDependencyGraph(cell, {
          direction: "both",
          maxDepth: depth
        });
      }

      this.renderGraph(this.currentGraph, mode);
      this.lastNavigatorPayload = createNavigatorPayload(this.currentGraph, mode);
      this.navigatorButton.disabled = false;
      this.exportButton.disabled = false;
      await this.openNavigator();
      this.setStatus("Analysis complete. Click Go to jump to a cell.");
    } catch (error) {
      this.setStatus(errorToMessage(error), true);
    } finally {
      this.disableActions(false);
    }
  }

  private renderSnapshotSummary(snapshot: WorkbookSnapshot): void {
    const formulaCount = snapshot.worksheets.reduce(
      (count, worksheet) => count + worksheet.cells.filter((cell) => cell.type === "formula").length,
      0
    );
    const cellCount = snapshot.worksheets.reduce((count, worksheet) => count + worksheet.cells.length, 0);

    this.providerLabel.textContent = `${this.providerName} workbook`;
    this.summary.innerHTML = `
      ${metric("Worksheets", snapshot.worksheets.length)}
      ${metric("Cells", cellCount)}
      ${metric("Formulas", formulaCount)}
      ${metric("Names", snapshot.names.length)}
      ${metric("Tables", snapshot.tables.length)}
    `;
  }

  private renderGraph(graph: DependencyGraphJSON, mode: RunMode): void {
    const root = graph.nodes.find((node) => node.id === graph.rootId);
    const otherNodes = graph.nodes.filter((node) => node.id !== graph.rootId);
    const orderedNodes = root ? [root, ...otherNodes] : graph.nodes;

    this.results.innerHTML = `
      <section class="result-block">
        <h2>${root ? escapeHtml(root.id) : "Graph"}</h2>
        <div class="mini-summary">
          ${metric("Nodes", graph.nodes.length)}
          ${metric("Edges", graph.edges.length)}
          ${metric("Cycles", graph.cycles.length)}
        </div>
      </section>

      ${graph.warnings.length > 0 ? renderWarnings(graph.warnings) : ""}
      ${graph.cycles.length > 0 ? renderCycles(graph.cycles.map((cycle) => cycle.nodeIds.join(" -> "))) : ""}

      <section class="result-block">
        <h2>${mode === "dependents" ? "Dependents" : mode === "precedents" ? "Precedents" : "Explorer"}</h2>
        ${renderNodeTable(orderedNodes, graph.rootId)}
      </section>

      <section class="result-block">
        <h2>Edges</h2>
        ${renderEdgeTable(graph)}
      </section>
    `;
  }

  private async handleResultClick(event: MouseEvent): Promise<void> {
    const target = event.target instanceof HTMLElement ? event.target.closest<HTMLElement>("[data-go-to-node]") : null;
    const nodeId = target?.dataset.goToNode;
    if (!nodeId || !this.currentGraph) {
      return;
    }

    const node = this.currentGraph.nodes.find((candidate) => candidate.id === nodeId);
    if (!node) {
      return;
    }

    await this.navigateToNode(node);
  }

  private async navigateToNode(node: DependencyNode): Promise<void> {
    await this.navigateToTargets([{ worksheet: node.worksheet, address: node.address }], node.id);
  }

  private async navigateToTargets(targets: HighlightTarget[], label: string): Promise<void> {
    const cleanedTargets = dedupeHighlightTargets(targets);
    if (cleanedTargets.length === 0) {
      this.setStatus(`No range available for ${label}.`, true);
      return;
    }

    if (!(await isExcelHost())) {
      this.setStatus(`Would navigate to ${label}.`);
      return;
    }

    try {
      this.suppressSelectionClearUntil = Date.now() + 1200;
      await Excel.run(async (context) => {
        const firstTarget = cleanedTargets[0];
        const worksheet = context.workbook.worksheets.getItem(firstTarget.worksheet);
        const range = worksheet.getRange(firstTarget.address);
        range.select();
        await context.sync();
      });
      this.cellInput.value = formatTargetLocation(cleanedTargets[0]);
      this.suppressSelectionClearUntil = Date.now() + 1200;
      const highlighted = await this.highlightTargets(cleanedTargets);
      this.setStatus(highlighted ? `Navigated to ${label}.` : `Navigated to ${label}. Highlight skipped.`);
    } catch (error) {
      this.setStatus(errorToMessage(error), true);
    }
  }

  private async highlightTargets(targets: HighlightTarget[]): Promise<boolean> {
    try {
      await Excel.run(async (context) => {
        await this.restoreHighlight(context);
        const cellTargets = expandHighlightTargets(targets);

        const ranges = cellTargets.map((target) => {
          const worksheet = context.workbook.worksheets.getItem(target.worksheet);
          const range = worksheet.getRange(target.address);
          range.format.fill.load("color");
          return { target, range };
        });

        await context.sync();

        this.activeHighlight = ranges.map(({ target, range }) => ({
          worksheet: target.worksheet,
          address: target.address,
          fillColor: range.format.fill.color || null
        }));

        for (const item of ranges) {
          item.range.format.fill.color = HIGHLIGHT_COLOR;
        }

        await context.sync();
      });
      return true;
    } catch (error) {
      console.warn("Could not highlight range.", error);
      return false;
    }
  }

  private async restoreHighlight(context: Excel.RequestContext): Promise<void> {
    if (this.activeHighlight.length === 0) {
      return;
    }

    for (const active of this.activeHighlight) {
      const previousWorksheet = context.workbook.worksheets.getItem(active.worksheet);
      const previousRange = previousWorksheet.getRange(active.address);
      if (active.fillColor) {
        previousRange.format.fill.color = active.fillColor;
      } else {
        previousRange.format.fill.clear();
      }
    }

    this.activeHighlight = [];
  }

  private async clearHighlight(): Promise<void> {
    window.clearTimeout(this.highlightClearRetryTimer);
    if (this.activeHighlight.length === 0 || !(await isExcelHost())) {
      this.activeHighlight = [];
      this.highlightClearAttempts = 0;
      return;
    }

    try {
      await Excel.run(async (context) => {
        await this.restoreHighlight(context);
        await context.sync();
      });
      this.highlightClearAttempts = 0;
    } catch (error) {
      console.warn("Could not clear highlight.", error);
      this.queueHighlightClearRetry();
    }
  }

  private queueHighlightClearRetry(): void {
    if (this.activeHighlight.length === 0 || this.highlightClearAttempts >= 4) {
      return;
    }

    this.highlightClearAttempts += 1;
    this.highlightClearRetryTimer = window.setTimeout(() => {
      void this.clearHighlight();
    }, 250 * this.highlightClearAttempts);
  }

  private async openNavigator(): Promise<void> {
    if (!this.lastNavigatorPayload) {
      return;
    }

    localStorage.setItem("dependencyExplorer.navigator", JSON.stringify(this.lastNavigatorPayload));

    if (this.navigatorDialog) {
      try {
        this.navigatorDialog.messageChild(
          JSON.stringify({ type: "payload", payload: this.lastNavigatorPayload }),
          { targetOrigin: window.location.origin }
        );
        return;
      } catch {
        this.navigatorDialog = null;
      }
    }

    if (!globalThis.Office?.context?.ui?.displayDialogAsync) {
      window.open("/navigator.html", "DependencyExplorerNavigator", "width=780,height=430");
      return;
    }

    await new Promise<void>((resolve) => {
      Office.context.ui.displayDialogAsync(
        `${window.location.origin}/navigator.html`,
        { height: 58, width: 52, displayInIframe: false },
        (result) => {
          if (result.status !== Office.AsyncResultStatus.Succeeded) {
            this.setStatus(result.error?.message ?? "Could not open navigator.", true);
            window.open("/navigator.html", "DependencyExplorerNavigator", "width=780,height=430");
            resolve();
            return;
          }

          this.navigatorDialog = result.value;
          this.navigatorDialog.addEventHandler(Office.EventType.DialogMessageReceived, (args) => {
            if ("message" in args) {
              void this.handleNavigatorMessage(args.message);
            }
          });
          this.navigatorDialog.addEventHandler(Office.EventType.DialogEventReceived, () => {
            this.navigatorDialog = null;
            void this.clearHighlight();
          });
          resolve();
        }
      );
    });
  }

  private async handleNavigatorMessage(message: unknown): Promise<void> {
    let parsed: unknown;
    if (typeof message === "string") {
      try {
        parsed = JSON.parse(message);
      } catch {
        return;
      }
    } else {
      parsed = message;
    }

    if (!parsed || typeof parsed !== "object" || !("type" in parsed)) {
      return;
    }

    const command = parsed as { type: string; nodeId?: string; rowId?: string };
    if (command.type === "ready" && this.lastNavigatorPayload && this.navigatorDialog) {
      this.navigatorDialog.messageChild(
        JSON.stringify({ type: "payload", payload: this.lastNavigatorPayload }),
        { targetOrigin: window.location.origin }
      );
      return;
    }

    if (command.type === "close") {
      await this.clearHighlight();
      this.navigatorDialog?.close();
      this.navigatorDialog = null;
      return;
    }

    if (command.type === "navigate" && command.rowId && this.lastNavigatorPayload) {
      const row = this.lastNavigatorPayload.rows.find((candidate) => candidate.id === command.rowId);
      if (row) {
        if (row.highlight.length > 0) {
          await this.navigateToTargets(row.highlight, row.location || row.label);
          return;
        }

        if (row.nodeId && this.currentGraph) {
          const node = this.currentGraph.nodes.find((candidate) => candidate.id === row.nodeId);
          if (node) {
            await this.navigateToNode(node);
          }
        }
      }
      return;
    }

    if (command.type === "navigate" && command.nodeId && this.currentGraph) {
      const node = this.currentGraph.nodes.find((candidate) => candidate.id === command.nodeId);
      if (node) {
        await this.navigateToNode(node);
      }
    }
  }

  private async loadShortcuts(): Promise<void> {
    const actions = getOfficeActions();
    if (!actions?.getShortcuts) {
      this.shortcutStatus.textContent = "Shortcut editing is available in Excel.";
      return;
    }

    try {
      const shortcuts = await actions.getShortcuts();
      const precedentsShortcut = shortcuts[TRACE_PRECEDENTS_ACTION];
      const dependentsShortcut = shortcuts[TRACE_DEPENDENTS_ACTION];

      this.precedentsShortcutInput.value = precedentsShortcut ?? DEFAULT_PRECEDENTS_SHORTCUT;
      this.dependentsShortcutInput.value = dependentsShortcut ?? DEFAULT_DEPENDENTS_SHORTCUT;
      this.shortcutStatus.textContent =
        precedentsShortcut === null || dependentsShortcut === null
          ? "One shortcut is in conflict. Save another key or choose this add-in if Excel asks."
          : "Active shortcuts loaded.";
    } catch (error) {
      this.shortcutStatus.textContent = errorToMessage(error);
    }
  }

  private async saveShortcuts(): Promise<void> {
    const actions = getOfficeActions();
    if (!actions?.replaceShortcuts) {
      this.shortcutStatus.textContent = "Excel does not expose shortcut editing here.";
      return;
    }

    const precedentsShortcut = normalizeShortcutText(this.precedentsShortcutInput.value);
    const dependentsShortcut = normalizeShortcutText(this.dependentsShortcutInput.value);

    if (!isValidShortcut(precedentsShortcut) || !isValidShortcut(dependentsShortcut)) {
      this.shortcutStatus.textContent = "Use a shortcut like Ctrl+W or Ctrl+Shift+W.";
      return;
    }

    this.precedentsShortcutInput.value = precedentsShortcut;
    this.dependentsShortcutInput.value = dependentsShortcut;
    this.shortcutStatus.textContent = "Saving shortcuts...";

    try {
      await actions.replaceShortcuts({
        [TRACE_PRECEDENTS_ACTION]: precedentsShortcut,
        [TRACE_DEPENDENTS_ACTION]: dependentsShortcut
      });

      const conflicts = actions.areShortcutsInUse
        ? (await actions.areShortcutsInUse([precedentsShortcut, dependentsShortcut])).filter((item) => item.inUse)
        : [];
      this.shortcutStatus.textContent =
        conflicts.length > 0
          ? "Saved. If Excel asks about a conflict, choose Dependency Explorer."
          : "Shortcuts saved.";
    } catch (error) {
      this.shortcutStatus.textContent = errorToMessage(error);
    }
  }

  private async resetShortcuts(): Promise<void> {
    const actions = getOfficeActions();
    if (!actions?.replaceShortcuts) {
      this.precedentsShortcutInput.value = DEFAULT_PRECEDENTS_SHORTCUT;
      this.dependentsShortcutInput.value = DEFAULT_DEPENDENTS_SHORTCUT;
      return;
    }

    try {
      await actions.replaceShortcuts({
        [TRACE_PRECEDENTS_ACTION]: null,
        [TRACE_DEPENDENTS_ACTION]: null
      });
      await this.loadShortcuts();
      this.shortcutStatus.textContent = "Shortcuts reset.";
    } catch (error) {
      this.shortcutStatus.textContent = errorToMessage(error);
    }
  }

  private recordShortcut(event: KeyboardEvent): void {
    if (event.key === "Tab") {
      return;
    }

    event.preventDefault();
    const shortcut = shortcutFromKeyboardEvent(event);
    if (shortcut) {
      (event.currentTarget as HTMLInputElement).value = shortcut;
    }
  }

  private exportGraph(): void {
    if (!this.currentGraph || !this.engine) {
      return;
    }

    const json = this.engine.exportGraphAsJSON(this.currentGraph);
    const blob = new Blob([json], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = `dependency-graph-${Date.now()}.json`;
    link.click();
    URL.revokeObjectURL(url);
  }

  private disableActions(disabled: boolean): void {
    for (const id of ["refreshButton", "selectionButton", "precedentsButton", "dependentsButton", "graphButton"]) {
      (this.getElement(id) as HTMLButtonElement).disabled = disabled;
    }
  }

  private setStatus(message: string, isError = false): void {
    this.status.textContent = message;
    this.status.classList.toggle("error", isError);
  }

  private get depth(): number {
    const value = Number(this.depthInput.value);
    return Number.isFinite(value) ? Math.min(Math.max(value, 1), 50) : 8;
  }

  private get cellInput(): HTMLInputElement {
    return this.getElement("cellInput") as HTMLInputElement;
  }

  private get depthInput(): HTMLInputElement {
    return this.getElement("depthInput") as HTMLInputElement;
  }

  private get precedentsShortcutInput(): HTMLInputElement {
    return this.getElement("precedentsShortcutInput") as HTMLInputElement;
  }

  private get dependentsShortcutInput(): HTMLInputElement {
    return this.getElement("dependentsShortcutInput") as HTMLInputElement;
  }

  private get shortcutStatus(): HTMLElement {
    return this.getElement("shortcutStatus");
  }

  private get status(): HTMLElement {
    return this.getElement("status");
  }

  private get summary(): HTMLElement {
    return this.getElement("summary");
  }

  private get results(): HTMLElement {
    return this.getElement("results");
  }

  private get exportButton(): HTMLButtonElement {
    return this.getElement("exportButton") as HTMLButtonElement;
  }

  private get navigatorButton(): HTMLButtonElement {
    return this.getElement("navigatorButton") as HTMLButtonElement;
  }

  private get providerLabel(): HTMLElement {
    return this.getElement("providerLabel");
  }

  private getElement(id: string): HTMLElement {
    const element = document.getElementById(id);
    if (!element) {
      throw new Error(`Missing UI element ${id}.`);
    }
    return element;
  }
}

function metric(label: string, value: string | number): string {
  return `
    <div class="metric">
      <span>${escapeHtml(String(label))}</span>
      <strong>${escapeHtml(String(value))}</strong>
    </div>
  `;
}

const navigatorFormulaParser = new ExcelFormulaParser();
const MAX_INLINE_RANGE_MEMBERS = 40;
const AGGREGATE_FUNCTIONS = new Set(["SUM", "AVERAGE", "MIN", "MAX", "COUNT", "COUNTA", "PRODUCT"]);
const FUNCTION_ARGUMENT_NAMES: Record<string, string[]> = {
  HLOOKUP: ["lookup_value", "table_array", "row_index_num", "range_lookup"],
  INDEX: ["array", "row_num", "column_num", "area_num"],
  MATCH: ["lookup_value", "lookup_array", "match_type"],
  VLOOKUP: ["lookup_value", "table_array", "col_index_num", "range_lookup"],
  XLOOKUP: ["lookup_value", "lookup_array", "return_array", "if_not_found", "match_mode", "search_mode"],
  SUMIF: ["range", "criteria", "sum_range"],
  SUMIFS: ["sum_range", "criteria_range1", "criteria1", "criteria_range2", "criteria2"],
  COUNTIF: ["range", "criteria"],
  COUNTIFS: ["criteria_range1", "criteria1", "criteria_range2", "criteria2"],
  AVERAGEIF: ["range", "criteria", "average_range"],
  AVERAGEIFS: ["average_range", "criteria_range1", "criteria1", "criteria_range2", "criteria2"],
  IF: ["logical_test", "value_if_true", "value_if_false"],
  IFERROR: ["value", "value_if_error"]
};

function createNavigatorPayload(graph: DependencyGraphJSON, mode: RunMode): NavigatorPayload {
  const root = graph.nodes.find((node) => node.id === graph.rootId);
  const orderedNodes = root ? [root, ...graph.nodes.filter((node) => node.id !== graph.rootId)] : graph.nodes;
  const rows = createNavigatorRows(graph, mode);

  return {
    mode,
    rootId: graph.rootId,
    rows,
    nodes: orderedNodes.map((node) => ({
      id: node.id,
      worksheet: node.worksheet,
      address: node.address,
      formula: node.formula,
      value: formatValue(node.value),
      type: node.type,
      isRoot: node.id === graph.rootId
    })),
    edges: graph.edges.map((edge) => ({
      from: edge.from,
      to: edge.to,
      relationship: edge.relationship,
      source: edge.source
    }))
  };
}

function createNavigatorRows(graph: DependencyGraphJSON, mode: RunMode): NavigatorRow[] {
  const root = graph.nodes.find((node) => node.id === graph.rootId);
  if (!root) {
    return markNavigatorChildren(graph.nodes.map((node, index) => nodeToNavigatorRow(node, index, 0)));
  }

  const context: NavigatorBuildContext = {
    graph,
    mode,
    nodesById: new Map(graph.nodes.map((node) => [node.id, node])),
    nextRowIndex: 1
  };
  const rootRow = nodeToNavigatorRow(root, 0, 0, undefined, true);
  const rows: NavigatorRow[] = [rootRow];

  appendDependencyLayers(rows, root, rootRow.id, 1, context, new Set([root.id]));
  appendEmptyDependencyMessage(rows, rootRow, mode);

  return markNavigatorChildren(rows);
}

function appendEmptyDependencyMessage(rows: NavigatorRow[], rootRow: NavigatorRow, mode: RunMode): void {
  if (rows.length > 1 || mode === "graph") {
    return;
  }

  const message =
    mode === "dependents" ? "No direct dependents found." : "No direct precedents found.";

  rootRow.defaultExpanded = true;
  rows.push({
    id: `empty:${rootRow.id}`,
    kind: "empty",
    level: rootRow.level + 1,
    label: message,
    info: "",
    value: "",
    location: "",
    parentId: rootRow.id,
    highlight: []
  });
}

function appendDependencyLayers(
  rows: NavigatorRow[],
  node: DependencyNode,
  parentId: string,
  level: number,
  context: NavigatorBuildContext,
  path: Set<string>
): void {
  const directEdges = getDirectNavigatorEdges(context.graph.edges, context.mode, node.id);
  const groups = createNavigatorGroups(node, directEdges, context.nodesById, context.mode);

  if (groups.length === 0) {
    return;
  }

  const formulaModel = node.formula && context.mode !== "dependents" ? parseNavigatorFormula(node.formula) : null;
  const topLevelFunctions = formulaModel ? getTopLevelFunctionCalls(formulaModel.functions) : [];
  const useFunctionRows = formulaModel !== null && topLevelFunctions.length > 0;
  const isSingleFunction = node.formula ? isSingleFunctionFormula(node.formula, topLevelFunctions) : false;
  const hasFormulaLayer = Boolean(node.formula && context.mode !== "dependents" && !isSingleFunction);
  const dependencyParentId = hasFormulaLayer ? `formula:${context.nextRowIndex++}:${node.id}` : parentId;

  if (hasFormulaLayer && node.formula) {
    rows.push({
      id: dependencyParentId,
      kind: "formula",
      level,
      label: node.formula,
      info: "formula",
      value: formatValue(node.value),
      location: formatNodeLocation(node),
      nodeId: node.id,
      parentId,
      highlight: [{ worksheet: node.worksheet, address: node.address }]
    });
  }

  const usedGroupIds = new Set<string>();
  if (useFunctionRows && formulaModel) {
    rows.push(
      ...createFunctionNavigatorRows(
        node,
        topLevelFunctions,
        formulaModel,
        groups,
        dependencyParentId,
        level + (hasFormulaLayer ? 1 : 0),
        usedGroupIds,
        context,
        path
      )
    );
  }

  appendGroupRows(
    rows,
    groups.filter((group) => !usedGroupIds.has(group.id)),
    dependencyParentId,
    level + (hasFormulaLayer ? 1 : 0),
    context,
    path
  );
}

function nodeToNavigatorRow(
  node: DependencyNode,
  index: number,
  level: number,
  parentId?: string,
  isRoot = false
): NavigatorRow {
  return {
    id: `${isRoot ? "root" : "cell"}:${index}:${node.id}`,
    kind: isRoot ? "root" : "cell",
    level,
    label: node.address,
    info: node.formula ?? node.type,
    value: formatValue(node.value),
    location: formatNodeLocation(node),
    nodeId: node.id,
    parentId,
    highlight: [{ worksheet: node.worksheet, address: node.address }]
  };
}

function appendNodeRowWithDependencies(
  rows: NavigatorRow[],
  node: DependencyNode,
  index: number,
  level: number,
  parentId: string,
  context: NavigatorBuildContext,
  path: Set<string>
): void {
  const row = nodeToNavigatorRow(node, index, level, parentId);
  rows.push(row);

  if (!node.formula || path.has(node.id)) {
    return;
  }

  const nextPath = new Set(path);
  nextPath.add(node.id);
  appendDependencyLayers(rows, node, row.id, level + 1, context, nextPath);
}

function appendFormulaNodeChildrenForArgument(
  rows: NavigatorRow[],
  groups: NavigatorGroup[],
  parentId: string,
  level: number,
  context: NavigatorBuildContext,
  path: Set<string>
): void {
  for (const group of groups) {
    if (group.nodes.length !== 1) {
      continue;
    }

    const node = group.nodes[0];
    if (!node.formula) {
      continue;
    }

    appendNodeRowWithDependencies(rows, node, context.nextRowIndex++, level, parentId, context, path);
  }
}

function createFunctionNavigatorRows(
  node: DependencyNode,
  functionCalls: FormulaFunctionCall[],
  formulaModel: NavigatorFormulaModel,
  groups: NavigatorGroup[],
  parentId: string,
  level: number,
  usedGroupIds: Set<string>,
  context: NavigatorBuildContext,
  path: Set<string>
): NavigatorRow[] {
  const rows: NavigatorRow[] = [];

  functionCalls.forEach((call, callIndex) => {
    const argumentRows = createFunctionArgumentRows(
      call,
      formulaModel.formula,
      formulaModel.references,
      groups,
      level + 1,
      usedGroupIds,
      context,
      path
    );
    const functionTargets = dedupeHighlightTargets(
      argumentRows.filter((row) => row.kind === "argument").flatMap((row) => row.highlight)
    );
    const functionId = `function:${context.nextRowIndex++}:${callIndex}:${node.id}:${call.name}`;

    rows.push({
      id: functionId,
      kind: "function",
      level,
      label: call.name,
      info: call.raw,
      value: formatValue(node.value),
      location: formatTargetsLocation(functionTargets),
      parentId,
      highlight: functionTargets
    });

    for (const row of argumentRows) {
      rows.push(row.parentId ? row : { ...row, parentId: functionId });
    }
  });

  return rows;
}

function createFunctionArgumentRows(
  call: FormulaFunctionCall,
  formula: string,
  references: FormulaReference[],
  groups: NavigatorGroup[],
  level: number,
  usedGroupIds: Set<string>,
  context: NavigatorBuildContext,
  path: Set<string>
): NavigatorRow[] {
  const rows: NavigatorRow[] = [];

  call.arguments.forEach((argument) => {
    const argumentGroups = findGroupsForArgument(argument, references, groups);
    for (const group of argumentGroups) {
      usedGroupIds.add(group.id);
    }

    const highlight = dedupeHighlightTargets(argumentGroups.flatMap((group) => group.highlight));
    const argumentId = `argument:${context.nextRowIndex++}:${call.name}:${argument.index}:${argument.startIndex}`;
    rows.push({
      id: argumentId,
      kind: "argument",
      level,
      label: argument.raw,
      info: functionArgumentName(call.name, argument.index),
      value: formatArgumentValue(argument, argumentGroups),
      location: formatTargetsLocation(highlight),
      highlight
    });

    const expression = parseFormulaExpression(formula, references, argument.startIndex, argument.endIndex);
    if (expression && shouldRenderExpressionTree(expression)) {
      appendExpressionRows(rows, expression, groups, argumentId, level + 1, context, path);
    } else if (shouldRenderFunctionArgumentChildren(call.name, argumentGroups)) {
      appendFunctionArgumentChildren(rows, call.name, argumentGroups, argumentId, level + 1, context, path);
    } else {
      appendFormulaNodeChildrenForArgument(rows, argumentGroups, argumentId, level + 1, context, path);
    }
  });

  return rows;
}

function appendFunctionArgumentChildren(
  rows: NavigatorRow[],
  functionName: string,
  groups: NavigatorGroup[],
  parentId: string,
  level: number,
  context: NavigatorBuildContext,
  path: Set<string>
): void {
  const isAggregate = AGGREGATE_FUNCTIONS.has(functionName.toUpperCase());

  for (const group of groups) {
    if (group.nodes.length === 1) {
      appendNodeRowWithDependencies(rows, group.nodes[0], context.nextRowIndex++, level, parentId, context, path);
      continue;
    }

    const groupId = `argument-group:${context.nextRowIndex++}:${group.id}`;
    rows.push({
      id: groupId,
      kind: "group",
      level,
      label: group.label,
      info: group.info,
      value: group.value,
      location: group.location,
      parentId,
      highlight: group.highlight
    });

    if (!isAggregate || group.nodes.length > MAX_INLINE_RANGE_MEMBERS) {
      appendFormulaNodeChildrenForArgument(rows, [group], groupId, level + 1, context, path);
      continue;
    }

    for (const node of group.nodes) {
      appendNodeRowWithDependencies(rows, node, context.nextRowIndex++, level + 1, groupId, context, path);
    }
  }
}

function appendExpressionRows(
  rows: NavigatorRow[],
  expression: FormulaExpressionNode,
  groups: NavigatorGroup[],
  parentId: string,
  level: number,
  context: NavigatorBuildContext,
  path: Set<string>
): void {
  if (expression.kind === "reference") {
    appendExpressionReferenceRows(rows, expression, groups, parentId, level, context, path);
    return;
  }

  if (expression.kind === "function") {
    appendExpressionFunctionRows(rows, expression, groups, parentId, level, context, path);
    return;
  }

  const highlight = expressionHighlightTargets(expression, groups);
  const rowId = `expression:${context.nextRowIndex++}:${expression.kind}:${expression.startIndex}`;
  rows.push({
    id: rowId,
    kind: expression.kind,
    level,
    label: expressionLabel(expression),
    info: expressionInfo(expression),
    value: expressionValue(expression, groups),
    location: formatTargetsLocation(highlight),
    parentId,
    highlight
  });

  if (expression.kind === "operator") {
    for (const operand of expression.operands) {
      appendExpressionRows(rows, operand, groups, rowId, level + 1, context, path);
    }
    return;
  }

  if (expression.kind === "parentheses") {
    appendExpressionRows(rows, expression.expression, groups, rowId, level + 1, context, path);
  }
}

function appendExpressionFunctionRows(
  rows: NavigatorRow[],
  expression: Extract<FormulaExpressionNode, { kind: "function" }>,
  groups: NavigatorGroup[],
  parentId: string,
  level: number,
  context: NavigatorBuildContext,
  path: Set<string>
): void {
  const highlight = expressionHighlightTargets(expression, groups);
  const functionId = `expression:${context.nextRowIndex++}:function:${expression.startIndex}:${expression.name}`;
  rows.push({
    id: functionId,
    kind: "function",
    level,
    label: expression.name,
    info: expression.raw,
    value: "",
    location: formatTargetsLocation(highlight),
    parentId,
    highlight
  });

  expression.arguments.forEach((argument, argumentIndex) => {
    const argumentHighlight = expressionHighlightTargets(argument, groups);
    const argumentGroups = expressionGroups(argument, groups);
    const argumentId = `expression-argument:${context.nextRowIndex++}:${expression.name}:${argumentIndex}:${argument.startIndex}`;
    rows.push({
      id: argumentId,
      kind: "argument",
      level: level + 1,
      label: argument.raw,
      info: functionArgumentName(expression.name, argumentIndex),
      value: expressionValue(argument, groups),
      location: formatTargetsLocation(argumentHighlight),
      parentId: functionId,
      highlight: argumentHighlight
    });

    if (shouldRenderExpressionTree(argument)) {
      appendExpressionRows(rows, argument, groups, argumentId, level + 2, context, path);
    } else if (shouldRenderFunctionArgumentChildren(expression.name, argumentGroups)) {
      appendFunctionArgumentChildren(rows, expression.name, argumentGroups, argumentId, level + 2, context, path);
    } else {
      appendFormulaNodeChildrenForArgument(rows, argumentGroups, argumentId, level + 2, context, path);
    }
  });
}

function appendExpressionReferenceRows(
  rows: NavigatorRow[],
  expression: FormulaExpressionReference,
  groups: NavigatorGroup[],
  parentId: string,
  level: number,
  context: NavigatorBuildContext,
  path: Set<string>
): void {
  const referenceGroups = findGroupsForReference(expression.reference, groups);
  if (referenceGroups.length === 0) {
    rows.push({
      id: `expression:${context.nextRowIndex++}:reference:${expression.startIndex}`,
      kind: "reference",
      level,
      label: normalizeSourceLabel(expression.raw),
      info: "reference",
      value: "",
      location: "",
      parentId,
      highlight: []
    });
    return;
  }

  for (const group of referenceGroups) {
    if (group.nodes.length === 1) {
      appendNodeRowWithDependencies(rows, group.nodes[0], context.nextRowIndex++, level, parentId, context, path);
      continue;
    }

    rows.push({
      id: `expression-group:${context.nextRowIndex++}:${group.id}`,
      kind: "group",
      level,
      label: group.label,
      info: group.info,
      value: group.value,
      location: group.location,
      parentId,
      highlight: group.highlight
    });
  }
}

function appendGroupRows(
  rows: NavigatorRow[],
  groups: NavigatorGroup[],
  parentId: string,
  level: number,
  context: NavigatorBuildContext,
  path: Set<string>
): void {
  groups.forEach((group, groupIndex) => {
    if (shouldRenderNavigatorGroup(group)) {
      rows.push({
        id: group.id,
        kind: "group",
        level,
        label: group.label,
        info: group.info,
        value: group.value,
        location: group.location,
        parentId,
        highlight: group.highlight
      });

      if (shouldRenderNavigatorGroupChildren(group)) {
        group.nodes.forEach((node, nodeIndex) => {
          appendNodeRowWithDependencies(
            rows,
            node,
            groupIndex * 1000 + nodeIndex + context.nextRowIndex++,
            level + 1,
            group.id,
            context,
            path
          );
        });
      } else {
        appendFormulaNodeChildrenForArgument(rows, [group], group.id, level + 1, context, path);
      }
      return;
    }

    const node = group.nodes[0];
    if (node) {
      appendNodeRowWithDependencies(rows, node, groupIndex + context.nextRowIndex++, level, parentId, context, path);
    }
  });
}

function createNavigatorGroups(
  root: DependencyNode,
  edges: DependencyEdge[],
  nodesById: Map<string, DependencyNode>,
  mode: RunMode
): NavigatorGroup[] {
  const grouped = new Map<string, { source: string; nodes: DependencyNode[] }>();

  for (const edge of edges) {
    const nodeId = getNavigatorEdgeNodeId(edge, mode, root.id);
    const node = nodesById.get(nodeId);
    if (!node) {
      continue;
    }

    const source = edge.source || node.address;
    const key = `${source}|${node.worksheet}`;
    const group = grouped.get(key) ?? { source, nodes: [] };
    if (!group.nodes.some((candidate) => candidate.id === node.id)) {
      group.nodes.push(node);
    }
    grouped.set(key, group);
  }

  return [...grouped.values()].map((group, index) => {
    const layer = describeFormulaLayer(root.formula, group.source);
    const highlight =
      mode === "dependents"
        ? group.nodes.map((node) => ({ worksheet: node.worksheet, address: node.address }))
        : createGroupHighlightTargets(group.source, group.nodes);

    return {
      id: `group:${index}:${root.id}:${group.source}`,
      source: group.source,
      label: layer.label,
      info: layer.info,
      value: aggregateGroupValue(group.nodes, layer.label),
      location: formatTargetsLocation(highlight),
      nodes: group.nodes,
      highlight
    };
  });
}

function parseNavigatorFormula(formula: string): NavigatorFormulaModel {
  const parsed = navigatorFormulaParser.parse(formula);
  return {
    formula,
    references: parsed.references,
    functions: parsed.functions
  };
}

function getTopLevelFunctionCalls(functions: FormulaFunctionCall[]): FormulaFunctionCall[] {
  return functions.filter(
    (call) =>
      !functions.some(
        (candidate) =>
          candidate !== call && candidate.startIndex < call.startIndex && candidate.endIndex >= call.endIndex
      )
  );
}

function isSingleFunctionFormula(formula: string, functions: FormulaFunctionCall[]): boolean {
  if (functions.length !== 1) {
    return false;
  }

  const normalized = formula.slice(functions[0].startIndex, functions[0].endIndex);
  const outer = formula.replace(/^=/, "").replace(/^\+/, "").trim();
  return compactFormulaText(outer).toLowerCase() === compactFormulaText(normalized).toLowerCase();
}

function findGroupsForArgument(
  argument: FormulaFunctionArgument,
  references: FormulaReference[],
  groups: NavigatorGroup[]
): NavigatorGroup[] {
  const argumentReferences = references.filter(
    (reference) => reference.startIndex >= argument.startIndex && reference.endIndex <= argument.endIndex
  );
  const keys = new Set(argumentReferences.map((reference) => sourceComparisonKey(reference.raw)));

  return groups.filter((group) => keys.has(sourceComparisonKey(group.source)));
}

function findGroupsForReference(reference: FormulaReference, groups: NavigatorGroup[]): NavigatorGroup[] {
  const key = sourceComparisonKey(reference.raw);
  return groups.filter((group) => sourceComparisonKey(group.source) === key);
}

function expressionGroups(expression: FormulaExpressionNode, groups: NavigatorGroup[]): NavigatorGroup[] {
  const references = expressionReferences(expression);
  const keys = new Set(references.map((reference) => sourceComparisonKey(reference.raw)));
  return groups.filter((group) => keys.has(sourceComparisonKey(group.source)));
}

function expressionReferences(expression: FormulaExpressionNode): FormulaReference[] {
  if (expression.kind === "reference") {
    return [expression.reference];
  }

  if (expression.kind === "operator") {
    return expression.operands.flatMap((operand) => expressionReferences(operand));
  }

  if (expression.kind === "parentheses") {
    return expressionReferences(expression.expression);
  }

  if (expression.kind === "function") {
    return expression.arguments.flatMap((argument) => expressionReferences(argument));
  }

  return [];
}

function expressionHighlightTargets(expression: FormulaExpressionNode, groups: NavigatorGroup[]): HighlightTarget[] {
  return dedupeHighlightTargets(expressionGroups(expression, groups).flatMap((group) => group.highlight));
}

function shouldRenderExpressionTree(expression: FormulaExpressionNode): boolean {
  return expression.kind === "operator" || expression.kind === "parentheses" || expression.kind === "function";
}

function expressionLabel(expression: FormulaExpressionNode): string {
  if (expression.kind === "operator") {
    return expression.operator;
  }

  return expression.raw;
}

function expressionInfo(expression: FormulaExpressionNode): string {
  if (expression.kind === "operator") {
    return expression.raw;
  }

  if (expression.kind === "parentheses") {
    return "parentheses";
  }

  if (expression.kind === "literal") {
    return "literal";
  }

  return expression.kind;
}

function expressionValue(expression: FormulaExpressionNode, groups: NavigatorGroup[]): string {
  if (expression.kind === "literal") {
    return expression.raw;
  }

  if (expression.kind !== "reference") {
    return "";
  }

  const referenceGroups = findGroupsForReference(expression.reference, groups);
  if (referenceGroups.length === 1) {
    if (referenceGroups[0].nodes.length === 1) {
      return formatValue(referenceGroups[0].nodes[0].value);
    }
    return "<array>";
  }

  return "";
}

function functionArgumentName(functionName: string, argumentIndex: number): string {
  const names = FUNCTION_ARGUMENT_NAMES[functionName.toUpperCase()];
  if (names?.[argumentIndex]) {
    return names[argumentIndex];
  }

  if (["SUM", "AVERAGE", "MIN", "MAX", "COUNT", "COUNTA", "PRODUCT"].includes(functionName.toUpperCase())) {
    return `number${argumentIndex + 1}`;
  }

  return `argument ${argumentIndex + 1}`;
}

function formatArgumentValue(argument: FormulaFunctionArgument, groups: NavigatorGroup[]): string {
  if (groups.length === 0) {
    return argument.raw;
  }

  if (groups.length === 1) {
    if (groups[0].nodes.length === 1) {
      return formatValue(groups[0].nodes[0].value);
    }

    return "<array>";
  }

  return "";
}

function shouldRenderFunctionArgumentChildren(functionName: string, groups: NavigatorGroup[]): boolean {
  if (groups.length === 0) {
    return false;
  }

  const upperName = functionName.toUpperCase();
  const cellCount = groups.reduce((count, group) => count + group.nodes.length, 0);

  if (cellCount === 0 || cellCount > MAX_INLINE_RANGE_MEMBERS) {
    return false;
  }

  if (AGGREGATE_FUNCTIONS.has(upperName) && cellCount > 1) {
    return true;
  }

  if (groups.length > 1) {
    return true;
  }

  return groups[0].nodes.length === 1 && Boolean(groups[0].nodes[0].formula);
}

function sourceComparisonKey(source: string): string {
  return compactFormulaText(normalizeSourceLabel(source)).toLowerCase();
}

function getDirectNavigatorEdges(edges: DependencyEdge[], mode: RunMode, rootId: string): DependencyEdge[] {
  if (mode === "precedents") {
    return edges.filter((edge) => edge.to === rootId);
  }

  if (mode === "dependents") {
    return edges.filter((edge) => edge.from === rootId);
  }

  return edges.filter((edge) => edge.to === rootId || edge.from === rootId);
}

function getNavigatorEdgeNodeId(edge: DependencyEdge, mode: RunMode, rootId: string): string {
  if (mode === "precedents") {
    return edge.from;
  }

  if (mode === "dependents") {
    return edge.to;
  }

  return edge.to === rootId ? edge.from : edge.to;
}

function shouldRenderNavigatorGroup(group: NavigatorGroup): boolean {
  return (
    group.nodes.length > 1 ||
    isMultiCellReference(group.source) ||
    isStructuredReferenceSource(group.source) ||
    group.label !== normalizeSourceLabel(group.source)
  );
}

function shouldRenderNavigatorGroupChildren(group: NavigatorGroup): boolean {
  return (group.nodes.length > 1 || isMultiCellReference(group.source)) && group.nodes.length <= MAX_INLINE_RANGE_MEMBERS;
}

function isStructuredReferenceSource(source: string): boolean {
  return source.includes("[") && source.includes("]");
}

function createGroupHighlightTargets(source: string, nodes: DependencyNode[]): HighlightTarget[] {
  const sourceTarget = sourceToHighlightTarget(source, nodes);
  if (sourceTarget) {
    return [sourceTarget];
  }

  return nodes.map((node) => ({ worksheet: node.worksheet, address: node.address }));
}

function sourceToHighlightTarget(source: string, nodes: DependencyNode[]): HighlightTarget | null {
  if (nodes.length === 0) {
    return null;
  }

  const split = splitQualifiedReference(source);
  const reference = normalizeRangeAddress(split.reference);
  if (!isRangeAddress(reference)) {
    return null;
  }

  return {
    worksheet: split.worksheet ?? singleWorksheet(nodes) ?? nodes[0].worksheet,
    address: reference
  };
}

function singleWorksheet(nodes: DependencyNode[]): string | null {
  const worksheets = new Set(nodes.map((node) => node.worksheet));
  return worksheets.size === 1 ? nodes[0].worksheet : null;
}

function describeFormulaLayer(formula: string | null, source: string): { label: string; info: string } {
  const normalizedSource = normalizeSourceLabel(source);
  const functionLayer = formula ? findFunctionLayer(formula, normalizedSource) : null;
  if (functionLayer) {
    return {
      label: functionLayer.name,
      info: functionLayer.call
    };
  }

  return {
    label: normalizedSource,
    info: isMultiCellReference(source) ? "range" : "reference"
  };
}

function findFunctionLayer(formula: string, source: string): { name: string; call: string } | null {
  const compactFormula = compactFormulaText(formula.startsWith("=") ? formula.slice(1) : formula);
  const compactSource = compactFormulaText(source);
  const sourceIndex = compactFormula.toLowerCase().indexOf(compactSource.toLowerCase());
  if (sourceIndex === -1) {
    return null;
  }

  const openIndex = compactFormula.lastIndexOf("(", sourceIndex);
  if (openIndex === -1) {
    return null;
  }

  const nameMatch = /([A-Z][A-Z0-9._]*)$/i.exec(compactFormula.slice(0, openIndex));
  if (!nameMatch) {
    return null;
  }

  const name = nameMatch[1].toUpperCase();
  const callStart = openIndex - nameMatch[1].length;
  const closeIndex = findMatchingCloseParen(compactFormula, openIndex);
  const callEnd = closeIndex >= 0 ? closeIndex + 1 : Math.min(compactFormula.length, sourceIndex + compactSource.length);
  return {
    name,
    call: compactFormula.slice(callStart, callEnd)
  };
}

function findMatchingCloseParen(value: string, openIndex: number): number {
  let depth = 0;
  for (let index = openIndex; index < value.length; index += 1) {
    if (value[index] === "(") {
      depth += 1;
    } else if (value[index] === ")") {
      depth -= 1;
      if (depth === 0) {
        return index;
      }
    }
  }
  return -1;
}

function compactFormulaText(value: string): string {
  return value.replace(/\$/g, "").replace(/\s+/g, "");
}

function normalizeSourceLabel(source: string): string {
  const split = splitQualifiedReference(source);
  if (isRangeAddress(split.reference)) {
    const reference = normalizeRangeAddress(split.reference);
    return split.worksheet ? `${split.worksheet}!${reference}` : reference;
  }
  return source.replace(/\$/g, "").trim();
}

function isMultiCellReference(source: string): boolean {
  const split = splitQualifiedReference(source);
  if (!isRangeAddress(split.reference)) {
    return false;
  }
  return normalizeRangeAddress(split.reference).includes(":");
}

function aggregateGroupValue(nodes: DependencyNode[], label: string): string {
  if (nodes.length === 1) {
    return formatValue(nodes[0].value);
  }

  const numbers = nodes.map((node) => numericValue(node.value));
  if (label.toUpperCase() === "SUM" && numbers.every((value) => value !== null)) {
    return formatValue(numbers.reduce((total, value) => total + (value ?? 0), 0));
  }

  return "";
}

function numericValue(value: unknown): number | null {
  if (typeof value === "number" && Number.isFinite(value)) {
    return value;
  }

  if (typeof value === "string" && value.trim() !== "") {
    const numberValue = Number(value);
    return Number.isFinite(numberValue) ? numberValue : null;
  }

  return null;
}

function markNavigatorChildren(rows: NavigatorRow[]): NavigatorRow[] {
  const parentIds = new Set(rows.map((row) => row.parentId).filter((parentId): parentId is string => Boolean(parentId)));
  return rows.map((row) => ({ ...row, hasChildren: parentIds.has(row.id) }));
}

function formatNodeLocation(node: DependencyNode): string {
  return `${node.worksheet}!${node.address}`;
}

function formatTargetLocation(target: HighlightTarget): string {
  return `${target.worksheet}!${target.address}`;
}

function formatTargetsLocation(targets: HighlightTarget[]): string {
  if (targets.length === 0) {
    return "";
  }

  if (targets.length === 1) {
    return formatTargetLocation(targets[0]);
  }

  const worksheet = targets.every((target) => target.worksheet === targets[0].worksheet) ? targets[0].worksheet : "";
  return worksheet ? `${worksheet}!${targets.length} ranges` : `${targets.length} ranges`;
}

function dedupeHighlightTargets(targets: HighlightTarget[]): HighlightTarget[] {
  const seen = new Set<string>();
  const deduped: HighlightTarget[] = [];

  for (const target of targets) {
    const key = `${target.worksheet}!${target.address}`;
    if (!seen.has(key)) {
      seen.add(key);
      deduped.push(target);
    }
  }

  return deduped;
}

function expandHighlightTargets(targets: HighlightTarget[]): HighlightTarget[] {
  const expanded = targets.flatMap((target) => {
    if (!isRangeAddress(target.address)) {
      return [target];
    }

    const cells = expandRangeToCells(target.address, 500);
    if (cells.truncated || cells.cells.length === 0) {
      return [target];
    }

    return cells.cells.map((address) => ({ worksheet: target.worksheet, address }));
  });

  return dedupeHighlightTargets(expanded);
}

function renderNodeTable(nodes: DependencyNode[], rootId?: string): string {
  if (nodes.length === 0) {
    return `<p class="empty">No nodes found.</p>`;
  }

  const rows = nodes
    .map((node) => {
      const isRoot = node.id === rootId;
      return `
        <tr class="${isRoot ? "root-row" : ""}">
          <td>
            <button class="go-button" data-go-to-node="${escapeHtml(node.id)}">Go</button>
          </td>
          <td>${escapeHtml(node.worksheet)}</td>
          <td>${escapeHtml(node.address)}</td>
          <td>${escapeHtml(isRoot ? "root" : node.type)}</td>
          <td>${escapeHtml(node.formula ?? formatValue(node.value))}</td>
        </tr>
      `;
    })
    .join("");

  return `
    <div class="table-wrap">
      <table>
        <thead>
          <tr><th>Go</th><th>Sheet</th><th>Cell</th><th>Type</th><th>Formula / Value</th></tr>
        </thead>
        <tbody>${rows}</tbody>
      </table>
    </div>
  `;
}

function renderEdgeTable(graph: DependencyGraphJSON): string {
  if (graph.edges.length === 0) {
    return `<p class="empty">No edges found.</p>`;
  }

  const rows = graph.edges
    .map(
      (edge) => `
        <tr>
          <td>${escapeHtml(edge.from)}</td>
          <td>${escapeHtml(edge.to)}</td>
          <td>${escapeHtml(edge.relationship)}</td>
          <td>${escapeHtml(edge.source ?? "")}</td>
        </tr>
      `
    )
    .join("");

  return `
    <div class="table-wrap">
      <table>
        <thead>
          <tr><th>From</th><th>To</th><th>Relationship</th><th>Source</th></tr>
        </thead>
        <tbody>${rows}</tbody>
      </table>
    </div>
  `;
}

function renderWarnings(warnings: string[]): string {
  return `
    <section class="result-block warning-block">
      <h2>Warnings</h2>
      <ul>${warnings.map((warning) => `<li>${escapeHtml(warning)}</li>`).join("")}</ul>
    </section>
  `;
}

function renderCycles(cycles: string[]): string {
  return `
    <section class="result-block cycle-block">
      <h2>Cycles</h2>
      <ul>${cycles.map((cycle) => `<li>${escapeHtml(cycle)}</li>`).join("")}</ul>
    </section>
  `;
}

async function isExcelHost(): Promise<boolean> {
  const office = globalThis.Office;
  if (!office?.onReady) {
    return false;
  }

  const info = await office.onReady();
  return info.host === office.HostType.Excel;
}

async function getSelectedCellAddress(): Promise<string> {
  return Excel.run(async (context) => {
    const selectedRange = context.workbook.getSelectedRange();
    selectedRange.load("address");
    await context.sync();
    return selectedRange.address;
  });
}

function registerOfficeActions(): void {
  const office = globalThis.Office;
  if (!office?.onReady) {
    return;
  }

  void office.onReady().then(() => {
    const actions = getOfficeActions();
    if (!actions?.associate) {
      return;
    }

    actions.associate(TRACE_PRECEDENTS_ACTION, () => runTraceShortcut("precedents"));
    actions.associate(TRACE_DEPENDENTS_ACTION, () => runTraceShortcut("dependents"));
  });
}

async function runTraceShortcut(mode: DependencyRunMode): Promise<void | string> {
  try {
    const app = await appReady;
    await app.traceSelection(mode);
    return undefined;
  } catch (error) {
    console.error(error);
    return errorToMessage(error);
  }
}

function getOfficeActions(): OfficeActionsApi | null {
  const office = globalThis.Office as unknown as { actions?: OfficeActionsApi } | undefined;
  return office?.actions ?? null;
}

function shortcutFromKeyboardEvent(event: KeyboardEvent): string {
  const key = normalizeShortcutKey(event.key);
  if (!key) {
    return "";
  }

  const parts: string[] = [];
  if (event.ctrlKey) {
    parts.push("Ctrl");
  }
  if (event.metaKey) {
    parts.push("Cmd");
  }
  if (event.altKey) {
    parts.push("Alt");
  }
  if (event.shiftKey) {
    parts.push("Shift");
  }

  if (parts.length === 0) {
    return "";
  }

  parts.push(key);
  return parts.join("+");
}

function normalizeShortcutText(value: string): string {
  const parts = value
    .split("+")
    .map((part) => part.trim())
    .filter(Boolean);

  if (parts.length === 0) {
    return "";
  }

  const modifiers: string[] = [];
  let key = "";

  for (const part of parts) {
    const normalized = normalizeShortcutModifier(part);
    if (normalized) {
      if (!modifiers.includes(normalized)) {
        modifiers.push(normalized);
      }
    } else {
      key = normalizeShortcutKey(part);
    }
  }

  return [...modifiers, key].filter(Boolean).join("+");
}

function normalizeShortcutModifier(value: string): string {
  const upper = value.toUpperCase();
  if (upper === "CONTROL" || upper === "CTRL") {
    return "Ctrl";
  }
  if (upper === "COMMAND" || upper === "CMD" || upper === "META") {
    return "Cmd";
  }
  if (upper === "OPTION" || upper === "ALT") {
    return "Alt";
  }
  if (upper === "SHIFT") {
    return "Shift";
  }
  return "";
}

function normalizeShortcutKey(value: string): string {
  const specialKeys: Record<string, string> = {
    " ": "Space",
    ARROWUP: "Up",
    ARROWDOWN: "Down",
    ARROWLEFT: "Left",
    ARROWRIGHT: "Right",
    ESCAPE: "Esc"
  };
  const upper = value.toUpperCase();

  if (["CONTROL", "CTRL", "SHIFT", "ALT", "OPTION", "COMMAND", "CMD", "META"].includes(upper)) {
    return "";
  }

  return specialKeys[upper] ?? (value.length === 1 ? value.toUpperCase() : value);
}

function isValidShortcut(value: string): boolean {
  const parts = value.split("+").filter(Boolean);
  const modifiers = parts.filter((part) => ["Ctrl", "Cmd", "Alt", "Shift"].includes(part));
  const nonModifiers = parts.filter((part) => !["Ctrl", "Cmd", "Alt", "Shift"].includes(part));
  return modifiers.length > 0 && nonModifiers.length === 1 && !(modifiers.length === 1 && modifiers[0] === "Shift");
}

function formatValue(value: unknown): string {
  if (value === null || value === undefined) {
    return "";
  }
  return String(value);
}

function escapeHtml(value: string): string {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}

function errorToMessage(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}

registerOfficeActions();

const root = document.getElementById("app");
if (!root) {
  const error = new Error("Missing app root.");
  rejectAppReady(error);
  throw error;
}

const app = new TaskpaneApp(root);
void app
  .start()
  .then(() => resolveAppReady(app))
  .catch((error) => {
    rejectAppReady(error);
    throw error;
  });
