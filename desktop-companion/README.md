# Dependency Explorer Windows Companion

This small Windows app provides global Excel shortcuts. It does not contain or host the Office.js add-in; it forwards shortcuts to the matching button in the add-in task pane.

## Requirements

- Windows desktop Excel.
- The Dependency Explorer add-in installed in Excel and its web app reachable from this computer.
- The add-in's HTTPS site reachable from this computer.

`Ctrl+W` opens precedents and `Ctrl+Shift+W` opens dependents. The shortcuts are intercepted only while Excel is the foreground application. If the task pane is closed, the companion opens it, waits for it to load, and then runs the requested action.

## Run

The prebuilt executable is in `dist/DependencyExplorerDesktopVisible.exe`. Double-click it to start the companion. It does not require Node.js. The binary is unsigned; review this source or build the executable yourself before running it.

## Build

Build with the .NET Framework C# compiler available on Windows:

```powershell
.\build.ps1
```

The executable is written to `dist/DependencyExplorerDesktopVisible.exe`.

## Install for the current Windows user

This does not require administrator rights. It copies the executable to the user's LocalAppData folder and creates a shortcut in the user's Startup folder:

```powershell
.\install-local.ps1
```

To remove that startup shortcut and the installed copy:

```powershell
.\uninstall-local.ps1
```

## Hosting

The companion only forwards commands; it does not make the web add-in available on another computer. For multi-computer use, host the Office.js add-in at a reachable HTTPS URL and install its production manifest in Excel. The development `manifest.xml` points to `https://localhost:3000`, which is reachable only on the computer running the local server. `manifest.production.xml` points to the GitHub Pages site.
