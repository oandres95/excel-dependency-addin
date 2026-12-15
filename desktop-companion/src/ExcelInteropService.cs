using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;

namespace DependencyExplorerDesktop
{
    public sealed class ExcelInteropService
    {
        private readonly List<HighlightSnapshot> activeHighlights = new List<HighlightSnapshot>();
        private readonly int highlightColor = ColorTranslator.ToOle(Color.FromArgb(255, 51, 204));

        public ExplorerPayload BuildExplorerPayload(ExploreMode mode)
        {
            dynamic excel = GetExcelApplication();
            CellSnapshot root = GetActiveCellSnapshot(excel);
            ExplorerPayload payload = new ExplorerPayload();
            payload.Mode = mode;
            payload.Root = root;

            payload.Items.Add(new ExplorerItem
            {
                Element = root.Address,
                Info = root.Formula,
                Value = root.Value,
                Location = root.Location,
                Target = new ExcelTarget { Worksheet = root.Worksheet, Address = root.Address, Label = root.Address }
            });

            if (mode == ExploreMode.Precedents)
            {
                AddPrecedents(payload, root);
            }
            else
            {
                AddDependents(payload, excel, root);
            }

            return payload;
        }

        public void NavigateAndHighlight(ExcelTarget target)
        {
            if (target == null || string.IsNullOrEmpty(target.Worksheet) || string.IsNullOrEmpty(target.Address))
            {
                return;
            }

            dynamic excel = GetExcelApplication();
            RestoreHighlight();

            dynamic workbook = excel.ActiveWorkbook;
            dynamic worksheet = workbook.Worksheets[target.Worksheet];
            dynamic range = worksheet.Range[target.Address];
            worksheet.Activate();
            range.Select();

            activeHighlights.Add(new HighlightSnapshot
            {
                Worksheet = target.Worksheet,
                Address = target.Address,
                Color = ReadInteriorColor(range)
            });

            range.Interior.Color = highlightColor;
        }

        public void RestoreHighlight()
        {
            if (activeHighlights.Count == 0)
            {
                return;
            }

            try
            {
                dynamic excel = GetExcelApplication();
                dynamic workbook = excel.ActiveWorkbook;

                foreach (HighlightSnapshot snapshot in activeHighlights)
                {
                    dynamic worksheet = workbook.Worksheets[snapshot.Worksheet];
                    dynamic range = worksheet.Range[snapshot.Address];
                    if (snapshot.Color == null)
                    {
                        range.Interior.Pattern = -4142;
                    }
                    else
                    {
                        range.Interior.Color = snapshot.Color.Value;
                    }
                }
            }
            catch
            {
            }
            finally
            {
                activeHighlights.Clear();
            }
        }

        private static dynamic GetExcelApplication()
        {
            Exception lastError = null;
            for (int attempt = 0; attempt < 12; attempt++)
            {
                IntPtr foreground = GetForegroundWindow();
                if (foreground != IntPtr.Zero && IsExcelProcessWindow(foreground))
                {
                    object foregroundApplication = TryGetExcelApplicationFromWindow(foreground);
                    if (foregroundApplication != null)
                    {
                        return foregroundApplication;
                    }
                }

                try
                {
                    return Marshal.GetActiveObject("Excel.Application");
                }
                catch (Exception ex)
                {
                    lastError = ex;
                }

                object application = TryGetExcelApplicationFromWindows();
                if (application != null)
                {
                    return application;
                }

                Thread.Sleep(75);
            }

            string detail = lastError == null ? "" : " Last Excel connection error: " + lastError.Message;
            throw new InvalidOperationException("Dependency Explorer v2 could not connect to Excel. Click inside the workbook, select a normal cell, then try again." + detail);
        }

        private static object TryGetExcelApplicationFromWindows()
        {
            foreach (IntPtr window in GetExcelWindows())
            {
                object application = TryGetExcelApplicationFromWindow(window);
                if (application != null)
                {
                    return application;
                }
            }

            return null;
        }

        private static object TryGetExcelApplicationFromWindow(IntPtr window)
        {
            IntPtr rootWindow = GetAncestor(window, GA_ROOT);
            if (rootWindow != IntPtr.Zero)
            {
                window = rootWindow;
            }

            IntPtr excelGridWindow = FindDescendantByClass(window, "EXCEL7");
            if (excelGridWindow == IntPtr.Zero)
            {
                return null;
            }

            object nativeObject;
            Guid dispatchId = new Guid("00020400-0000-0000-C000-000000000046");
            int result = AccessibleObjectFromWindow(excelGridWindow, OBJID_NATIVEOM, ref dispatchId, out nativeObject);
            if (result < 0 || nativeObject == null)
            {
                return null;
            }

            try
            {
                dynamic native = nativeObject;
                return native.Application;
            }
            catch
            {
                return null;
            }
        }

        private static List<IntPtr> GetExcelWindows()
        {
            List<IntPtr> windows = new List<IntPtr>();
            IntPtr foreground = GetForegroundWindow();
            if (foreground != IntPtr.Zero && IsExcelProcessWindow(foreground))
            {
                IntPtr rootWindow = GetAncestor(foreground, GA_ROOT);
                windows.Add(rootWindow == IntPtr.Zero ? foreground : rootWindow);
            }

            EnumWindows(delegate(IntPtr window, IntPtr parameter)
            {
                if (IsExcelProcessWindow(window) && !windows.Contains(window))
                {
                    windows.Add(window);
                }

                return true;
            }, IntPtr.Zero);

            return windows;
        }

        private static bool IsExcelProcessWindow(IntPtr window)
        {
            int processId;
            GetWindowThreadProcessId(window, out processId);
            if (processId == 0)
            {
                return false;
            }

            try
            {
                Process process = Process.GetProcessById(processId);
                return string.Equals(process.ProcessName, "EXCEL", StringComparison.OrdinalIgnoreCase);
            }
            catch
            {
                return false;
            }
        }

        private static IntPtr FindDescendantByClass(IntPtr parent, string className)
        {
            IntPtr found = IntPtr.Zero;
            EnumChildWindows(parent, delegate(IntPtr child, IntPtr parameter)
            {
                if (string.Equals(GetWindowClassName(child), className, StringComparison.OrdinalIgnoreCase))
                {
                    found = child;
                    return false;
                }

                return true;
            }, IntPtr.Zero);

            return found;
        }

        private static string GetWindowClassName(IntPtr window)
        {
            StringBuilder builder = new StringBuilder(256);
            GetClassName(window, builder, builder.Capacity);
            return builder.ToString();
        }

        private static CellSnapshot GetActiveCellSnapshot(dynamic excel)
        {
            dynamic workbook = excel.ActiveWorkbook;
            if (workbook == null)
            {
                throw new InvalidOperationException("Excel is connected, but the active window has no workbook open. Open or create a workbook, select a cell, and try the shortcut again.");
            }

            dynamic cell = excel.ActiveCell;
            dynamic worksheet = cell.Worksheet;

            return new CellSnapshot
            {
                Workbook = Convert.ToString(workbook.Name),
                Worksheet = Convert.ToString(worksheet.Name),
                Address = CleanAddress(Convert.ToString(cell.Address(false, false))),
                Formula = Convert.ToString(cell.Formula),
                Value = Convert.ToString(cell.Text)
            };
        }

        private static void AddPrecedents(ExplorerPayload payload, CellSnapshot root)
        {
            List<FormulaReference> references = FormulaReferenceParser.Parse(root.Formula, root.Worksheet);
            if (references.Count == 0)
            {
                payload.Items.Add(new ExplorerItem
                {
                    Element = "No direct precedents found.",
                    Info = "",
                    Value = "",
                    Location = "",
                    IsMessage = true
                });
                return;
            }

            foreach (FormulaReference reference in references)
            {
                payload.Items.Add(new ExplorerItem
                {
                    Element = reference.Text,
                    Info = "precedent",
                    Value = ReadTargetValue(reference.Worksheet, reference.Address),
                    Location = reference.Worksheet + "!" + reference.Address,
                    Target = new ExcelTarget { Worksheet = reference.Worksheet, Address = reference.Address, Label = reference.Text }
                });
            }
        }

        private static void AddDependents(ExplorerPayload payload, dynamic excel, CellSnapshot root)
        {
            int found = 0;
            dynamic workbook = excel.ActiveWorkbook;
            int worksheetCount = workbook.Worksheets.Count;

            for (int sheetIndex = 1; sheetIndex <= worksheetCount && found < 200; sheetIndex++)
            {
                dynamic worksheet = workbook.Worksheets[sheetIndex];
                string worksheetName = Convert.ToString(worksheet.Name);
                dynamic usedRange = worksheet.UsedRange;
                int rows = usedRange.Rows.Count;
                int columns = usedRange.Columns.Count;
                int scanned = 0;

                for (int row = 1; row <= rows && found < 200; row++)
                {
                    for (int column = 1; column <= columns && found < 200; column++)
                    {
                        scanned++;
                        if (scanned > 20000)
                        {
                            break;
                        }

                        dynamic cell = usedRange.Cells[row, column];
                        string formula = Convert.ToString(cell.Formula);
                        if (string.IsNullOrEmpty(formula) || formula.Length == 0 || formula[0] != '=')
                        {
                            continue;
                        }

                        List<FormulaReference> references = FormulaReferenceParser.Parse(formula, worksheetName);
                        if (ReferencesCell(references, root.Worksheet, root.Address))
                        {
                            string address = CleanAddress(Convert.ToString(cell.Address(false, false)));
                            payload.Items.Add(new ExplorerItem
                            {
                                Element = address,
                                Info = formula,
                                Value = Convert.ToString(cell.Text),
                                Location = worksheetName + "!" + address,
                                Target = new ExcelTarget { Worksheet = worksheetName, Address = address, Label = address }
                            });
                            found++;
                        }
                    }
                }
            }

            if (found == 0)
            {
                payload.Items.Add(new ExplorerItem
                {
                    Element = "No direct dependents found.",
                    Info = "",
                    Value = "",
                    Location = "",
                    IsMessage = true
                });
            }
        }

        private static bool ReferencesCell(List<FormulaReference> references, string worksheet, string address)
        {
            foreach (FormulaReference reference in references)
            {
                if (string.Equals(reference.Worksheet, worksheet, StringComparison.OrdinalIgnoreCase) &&
                    AddressContains(reference.Address, address))
                {
                    return true;
                }
            }

            return false;
        }

        private static string ReadTargetValue(string worksheetName, string address)
        {
            try
            {
                dynamic excel = GetExcelApplication();
                dynamic workbook = excel.ActiveWorkbook;
                dynamic worksheet = workbook.Worksheets[worksheetName];
                dynamic range = worksheet.Range[address];
                if (IsRange(address))
                {
                    return "<range>";
                }
                return Convert.ToString(range.Text);
            }
            catch
            {
                return "";
            }
        }

        private static bool AddressContains(string rangeAddress, string cellAddress)
        {
            CellRef cell = ParseCell(cellAddress);
            if (cell == null)
            {
                return false;
            }

            string[] parts = rangeAddress.Split(':');
            CellRef start = ParseCell(parts[0]);
            CellRef end = parts.Length > 1 ? ParseCell(parts[1]) : start;
            if (start == null || end == null)
            {
                return false;
            }

            int minRow = Math.Min(start.Row, end.Row);
            int maxRow = Math.Max(start.Row, end.Row);
            int minColumn = Math.Min(start.Column, end.Column);
            int maxColumn = Math.Max(start.Column, end.Column);

            return cell.Row >= minRow && cell.Row <= maxRow && cell.Column >= minColumn && cell.Column <= maxColumn;
        }

        private static CellRef ParseCell(string address)
        {
            if (string.IsNullOrEmpty(address))
            {
                return null;
            }

            string clean = CleanAddress(address);
            int index = 0;
            while (index < clean.Length && char.IsLetter(clean[index]))
            {
                index++;
            }

            if (index == 0 || index >= clean.Length)
            {
                return null;
            }

            string columnText = clean.Substring(0, index);
            string rowText = clean.Substring(index);
            int row;
            if (!int.TryParse(rowText, out row))
            {
                return null;
            }

            return new CellRef { Column = ColumnToNumber(columnText), Row = row };
        }

        private static int ColumnToNumber(string column)
        {
            int result = 0;
            for (int i = 0; i < column.Length; i++)
            {
                result *= 26;
                result += char.ToUpperInvariant(column[i]) - 'A' + 1;
            }
            return result;
        }

        private static string CleanAddress(string address)
        {
            return address.Replace("$", "").ToUpperInvariant();
        }

        private static bool IsRange(string address)
        {
            return address.IndexOf(':') >= 0;
        }

        private static int? ReadInteriorColor(dynamic range)
        {
            try
            {
                object value = range.Interior.Color;
                if (value == null)
                {
                    return null;
                }
                return Convert.ToInt32(value);
            }
            catch
            {
                return null;
            }
        }

        private sealed class HighlightSnapshot
        {
            public string Worksheet;
            public string Address;
            public int? Color;
        }

        private sealed class CellRef
        {
            public int Row;
            public int Column;
        }

        private const uint OBJID_NATIVEOM = 0xFFFFFFF0;
        private const uint GA_ROOT = 2;

        private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        [DllImport("oleacc.dll")]
        private static extern int AccessibleObjectFromWindow(
            IntPtr hwnd,
            uint dwObjectID,
            ref Guid riid,
            [MarshalAs(UnmanagedType.IDispatch)] out object ppvObject);

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        private static extern IntPtr GetAncestor(IntPtr hwnd, uint gaFlags);

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out int lpdwProcessId);

        [DllImport("user32.dll")]
        private static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern bool EnumChildWindows(IntPtr hWndParent, EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);
    }
}
