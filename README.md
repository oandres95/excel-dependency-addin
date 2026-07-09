# Dependency Explorer for Excel

Local-first Office.js add-in for analyzing Excel formula dependencies. The dependency engine runs entirely in the task pane process and does not call any AI service.

## What is implemented

- Office.js task pane add-in for Excel.
- TypeScript, strict typing, ES modules and Vite.
- Dependency engine independent from the UI.
- Workbook snapshot reader for formulas, values, worksheets, names and tables.
- Formula reference discovery for A1 references, sheet references, ranges, named ranges and structured table references.
- Graph model with nodes, edges, cycle detection, cache and JSON export.
- Floating dependency navigator with keyboard navigation, formula layers, expression highlighting and Excel range highlighting.
- Editable keyboard shortcuts for tracing precedents and dependents.
- Unit tests for parser, resolver and engine behavior.

## Project layout

```text
src/
  cache/
  dependency-engine/
  formula-parser/
  graph/
  office/
  reference-resolver/
  types/
  ui/
tests/
manifest.xml
manifest.production.xml
taskpane.html
```

## Run locally

```bash
npm install
npm run build
npm run serve-dist
```

Keep that terminal open. The add-in is served at:

```text
https://127.0.0.1:3000/taskpane.html
```

Then sideload `manifest.xml` into Excel. On Windows, the easiest path is:

```bash
npm run sideload
```

If Windows asks whether to trust the local development certificate, accept it. Office task panes require HTTPS.
This project starts Excel with debugging disabled, so it should not show the event-handler debug prompt.

You can also sideload manually from Excel:

1. Open Excel.
2. Go to **Insert > Add-ins > My Add-ins**.
3. Choose **Upload My Add-in**.
4. Select this project's `manifest.xml`.

## Use the add-in

1. Open or create a workbook with formulas.
2. Build and start the local server with `npm run build` and `npm run serve-dist`.
3. Sideload the manifest.
4. In Excel, open the **Home** tab and click the **Dependency Explorer** button. It is usually near the right side of the ribbon.
5. Select a cell, click **Use Selection**, then choose **Precedents**, **Dependents**, or **Full Graph**.
6. Click **Export JSON** to download the current graph.

## Keyboard shortcuts

Default shortcuts on Windows:

- `Ctrl+W`: trace precedents for the selected cell.
- `Ctrl+Shift+W`: trace dependents for the selected cell.

The task pane has a **Shortcuts** section where you can record or type different shortcuts and click **Save**. Click **Reset** to return to the defaults from `public/shortcuts.json`.

If Excel shows a conflict dialog for `Ctrl+W`, choose the Dependency Explorer action. Microsoft Office owns many common shortcuts, so conflicts are expected with aggressive shortcuts like these.

After running a trace, click **Go** beside any result to jump to that worksheet cell.

When a trace runs, the add-in also opens a floating **Dependency Navigator** window. Use **Previous**, **Next**, **Go**, the arrow keys, or Enter to navigate. The active Excel cell or range is selected and temporarily highlighted in fuchsia. The previous highlight is restored when you move to another result or close the navigator.

The navigator also shows formula layers for functions, arguments, operators and parentheses. As you move through the tree, the relevant reference in the formula text is highlighted in the navigator.

The selected cell in the task pane updates automatically when you move around Excel, so shortcuts analyze the current selection without pressing **Refresh** first.

## Production hosting

The local development manifest is `manifest.xml` and points to `https://127.0.0.1:3000`.

The production manifest is `manifest.production.xml` and points to:

```text
https://oandres95.github.io/excel-dependency-addin/taskpane.html
```

For GitHub Pages builds, use:

```bash
npm run build:pages
```

The included GitHub Actions workflow can build `dist/` and deploy it to GitHub Pages when manually triggered.

GitHub Pages support for private repositories depends on the GitHub account/organization plan. If private Pages is unavailable, keep this source repo private and publish only the compiled `dist/` output to a separate public Pages repo, or deploy the static files to an approved company hosting service. The production manifest can then be sideloaded or centrally deployed by Microsoft 365 admins.

## Development checks

```bash
npm run test
npm run typecheck
npm run build
npm run validate-manifest
```

## Notes

The engine intentionally performs dependency discovery without any LLM. Future AI features should consume the exported graph JSON instead of reading workbook formulas directly.

Implemented dependency support includes:

- Same-sheet and cross-sheet A1 references.
- Ranges such as `A1:B20`.
- Absolute references such as `$A$1`.
- Workbook and worksheet named ranges when Office.js exposes formula/value/address data.
- Excel tables and structured references such as `Table1[Amount]`.
- Circular reference detection with depth limits.
- Cached forward and reverse indexes for repeated queries.

Known edges to expand later:

- External workbook references are detected but skipped.
- Some advanced dynamic Excel constructs such as `INDIRECT`, `OFFSET`, spilled ranges and lambda-generated references require specialized handling.
- The first visual graph explorer can use `exportGraphAsJSON()` without changing the engine.
