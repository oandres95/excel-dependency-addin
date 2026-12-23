# Dependency Explorer for Excel

## Install (no Node, no local server)

The add-in is hosted on GitHub Pages. Anyone can install it in about two minutes:

1. Go to **https://oandres95.github.io/excel-dependency-addin/** and download `manifest.xml`.
2. Follow the step-by-step instructions on that page (Windows Trusted Add-in Catalog, or the Mac `wef` folder).
3. Restart Excel, then **Home → Add-ins → More Add-ins → Shared Folder → Dependency Explorer → Add**.

Updates are automatic: Excel always loads the latest hosted version. The optional
Windows companion for global `Ctrl+W` / `Ctrl+Shift+W` shortcuts is in
[`desktop-companion/`](desktop-companion/README.md) and in Releases.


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
- Formula Map toggle: colors every cell by type (input, formula, sheet link,
  external link, text, error) with a legend and counts; toggling off restores
  the original fills, even across sessions.
- Its own **Dependency Explorer** ribbon tab (Explore / Map / Tools groups),
  plus a compact group on the Home tab, each command with its own icon.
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

Important: this development sideload opens a temporary Excel workbook with the add-in loaded. It does not install the add-in globally in Excel. If you open a separate blank workbook where the add-in is not loaded, `Ctrl+W` remains Excel's native close-workbook shortcut.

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

Shortcuts only work in workbooks where Dependency Explorer is loaded. They cannot launch the add-in from a completely blank Excel session where the add-in has not been installed or inserted yet. This is a limitation of Office.js add-ins; Arixcel behaves differently because it is installed as an application-level Excel add-in.

After running a trace, click **Go** beside any result to jump to that worksheet cell.

When a trace runs, the add-in also opens a floating **Dependency Navigator** window. Use **Previous**, **Next**, **Go**, the arrow keys, or Enter to navigate. The active Excel cell or range is selected and temporarily highlighted in fuchsia. The previous highlight is restored when you move to another result or close the navigator.

The navigator also shows formula layers for functions, arguments, operators and parentheses. As you move through the tree, the relevant reference in the formula text is highlighted in the navigator.

The selected cell in the task pane updates automatically when you move around Excel, so shortcuts analyze the current selection without pressing **Refresh** first.

### Windows desktop companion

This repository also includes a Windows companion in [`desktop-companion/`](desktop-companion/README.md). It captures `Ctrl+W` and `Ctrl+Shift+W` only while Excel is in the foreground and invokes the matching command in the open Dependency Explorer task pane. Keep that task pane open while using the shortcuts. The companion does not replace or host the Office.js add-in.

The companion has a prebuilt executable and a per-user installer; it does not require Node.js or administrator rights. The executable is unsigned, so review the source or build it yourself before running it.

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

For normal daily use across new workbooks, ask IT to deploy the production manifest through Microsoft 365 centralized deployment or an approved company add-in catalog. A local development sideload is only for testing.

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
