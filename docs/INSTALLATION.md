# Installing Dependency Explorer

Dependency Explorer is an Office.js add-in. That means it only receives keyboard shortcuts after Excel has loaded the add-in.

## Development mode

Use this when changing code:

```bash
pnpm run build
pnpm run dev
pnpm run sideload
```

This opens a temporary Excel workbook with the add-in loaded. Shortcuts work only in that workbook/session.

## Normal use

For a normal user experience across workbooks, deploy `manifest.production.xml` through one of these routes:

- Microsoft 365 centralized deployment by IT.
- An approved company Office add-in catalog.
- A Windows shared-folder catalog for testing only.

After the add-in is installed from a catalog, the Windows companion can open its task pane on demand when you press `Ctrl+W` or `Ctrl+Shift+W`. The companion must be running, and the add-in must already be installed in Excel.

## Important limitation

The Windows companion intercepts `Ctrl+W` and `Ctrl+Shift+W` while Excel is active. Without the companion running, Excel uses its built-in meaning for those shortcuts. The companion and add-in must be installed separately.

Arixcel can behave like an always-on Excel tool because it is an application-level add-in. To get that exact behavior, this project would need a different packaging layer such as a COM/VSTO add-in or an XLAM helper, not only Office.js.
