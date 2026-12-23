using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Automation;

namespace DependencyExplorerDesktop
{
    internal static class ExcelRibbonCommandService
    {
        private const uint GA_ROOT = 2;
        private const int TaskpaneLoadTimeoutMilliseconds = 4000;
        private const int PollIntervalMilliseconds = 250;
        private static readonly Dictionary<string, AutomationElement> ButtonCache =
            new Dictionary<string, AutomationElement>();

        public static void Invoke(ExploreMode mode)
        {
            IntPtr foreground = GetForegroundWindow();
            IntPtr root = foreground == IntPtr.Zero ? IntPtr.Zero : GetAncestor(foreground, GA_ROOT);
            if (root == IntPtr.Zero)
            {
                root = foreground;
            }

            if (root == IntPtr.Zero)
            {
                throw new InvalidOperationException("Excel is not active. Select a workbook cell and try the shortcut again.");
            }

            string actionName = mode == ExploreMode.Precedents ? "Precedents" : "Dependents";
            AutomationElement window = AutomationElement.FromHandle(root);

            // Invoking an ExecuteFunction ribbon button before the add-in
            // runtime has loaded makes Excel show a misleading
            // "add-ins inserted during development" error, even for a
            // catalog-installed add-in. Load the task pane first
            // (ShowTaskpane is safe cold), wait until its UI exists,
            // and only then invoke the action button.
            if (!IsTaskpaneLoaded(window))
            {
                // The UIA tree can lag behind the visible ribbon (Excel
                // busy calculating, pane webview not yet exposed), so
                // retry the button search before giving up. If the pane
                // markers appear meanwhile, skip straight to the action.
                bool opened = false;
                DateTime searchDeadline = DateTime.UtcNow.AddMilliseconds(5000);
                while (DateTime.UtcNow < searchDeadline)
                {
                    window = AutomationElement.FromHandle(root);
                    if (IsTaskpaneLoaded(window))
                    {
                        opened = true;
                        break;
                    }

                    if (TryInvokeButton(window, "Open Explorer"))
                    {
                        opened = true;
                        break;
                    }

                    Thread.Sleep(PollIntervalMilliseconds);
                }

                if (!opened)
                {
                    // Last resort: the pane may be loaded even though UIA
                    // cannot see its markers or the ribbon button. Try the
                    // action button directly before reporting failure.
                    window = AutomationElement.FromHandle(root);
                    if (TryInvokeButton(window, actionName))
                    {
                        return;
                    }

                    throw new InvalidOperationException("Excel could not find the 'Open Explorer' ribbon button. Make sure Dependency Explorer is installed in Excel and that Excel can reach its hosted page.");
                }

                DateTime deadline = DateTime.UtcNow.AddMilliseconds(TaskpaneLoadTimeoutMilliseconds);
                while (DateTime.UtcNow < deadline)
                {
                    Thread.Sleep(PollIntervalMilliseconds);
                    window = AutomationElement.FromHandle(root);
                    if (IsTaskpaneLoaded(window))
                    {
                        break;
                    }
                }
            }

            window = AutomationElement.FromHandle(root);
            if (TryInvokeButton(window, actionName))
            {
                return;
            }

            throw new InvalidOperationException("Dependency Explorer opened, but its '" + actionName + "' button did not become available. Check that the task pane finished loading, then try again.");
        }

        private static bool IsTaskpaneLoaded(AutomationElement window)
        {
            // Elements that only exist inside the loaded task pane webview.
            string[] markers = { "Shortcuts", "Formula Map: Off", "Formula Map: On" };
            foreach (AutomationElement root in SearchRoots(window))
            {
                foreach (AutomationElement element in WalkRaw(root, 30000))
                {
                    string name = Normalize(element.Current.Name ?? string.Empty);
                    foreach (string marker in markers)
                    {
                        if (string.Equals(name, marker, StringComparison.OrdinalIgnoreCase))
                        {
                            return true;
                        }
                    }

                    // Excel exposes the task pane container even when the
                    // webview contents are not in the UIA tree.
                    if (element.Current.ControlType == ControlType.Pane
                        && name.IndexOf("Dependency Explorer", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        return true;
                    }
                }
            }

            return false;
        }

        private static bool TryInvokeButton(AutomationElement window, string buttonName)
        {
            AutomationElement cached;
            if (ButtonCache.TryGetValue(buttonName, out cached))
            {
                try
                {
                    object cachedPattern;
                    if (NameMatches(cached.Current.Name, buttonName)
                        && cached.TryGetCurrentPattern(InvokePattern.Pattern, out cachedPattern))
                    {
                        LogInvoke(cached, buttonName);
                        ((InvokePattern)cachedPattern).Invoke();
                        return true;
                    }
                }
                catch
                {
                    ButtonCache.Remove(buttonName);
                }
            }

            foreach (AutomationElement root in SearchRoots(window))
            {
                // FindAll with a ControlType condition does not reach the
                // ribbon subtree in some Excel windows (only window chrome
                // buttons come back). Walk the raw view instead and match
                // normalized names on any element that supports Invoke.
                // Ribbon labels can wrap ("Open\nExplorer").
                AutomationElement fallback = null;
                foreach (AutomationElement element in WalkRaw(root, 30000))
                {
                    if (!NameMatches(element.Current.Name, buttonName))
                    {
                        continue;
                    }

                    object pattern;
                    if (!element.TryGetCurrentPattern(InvokePattern.Pattern, out pattern))
                    {
                        continue;
                    }

                    if (fallback == null)
                    {
                        fallback = element;
                    }

                    if (!element.Current.IsOffscreen)
                    {
                        ButtonCache[buttonName] = element;
                        LogInvoke(element, buttonName);
                        ((InvokePattern)pattern).Invoke();
                        return true;
                    }
                }

                if (fallback != null)
                {
                    object pattern;
                    if (fallback.TryGetCurrentPattern(InvokePattern.Pattern, out pattern))
                    {
                        ButtonCache[buttonName] = fallback;
                        LogInvoke(fallback, buttonName);
                        ((InvokePattern)pattern).Invoke();
                        return true;
                    }
                }
            }

            LogDiagnostics(window, buttonName);
            return false;
        }

        private static IEnumerable<AutomationElement> WalkRaw(AutomationElement root, int maxNodes)
        {
            TreeWalker walker = TreeWalker.RawViewWalker;
            Stack<AutomationElement> stack = new Stack<AutomationElement>();
            stack.Push(root);
            int seen = 0;
            while (stack.Count > 0 && seen < maxNodes)
            {
                AutomationElement current = stack.Pop();
                seen++;
                yield return current;

                List<AutomationElement> children = new List<AutomationElement>();
                AutomationElement child = null;
                try
                {
                    child = walker.GetFirstChild(current);
                }
                catch
                {
                    child = null;
                }

                while (child != null)
                {
                    children.Add(child);
                    try
                    {
                        child = walker.GetNextSibling(child);
                    }
                    catch
                    {
                        child = null;
                    }
                }

                // Push reversed so the stack pops in document order;
                // the ribbon comes before the grid/pane subtrees.
                for (int i = children.Count - 1; i >= 0; i--)
                {
                    stack.Push(children[i]);
                }
            }
        }

        private static IEnumerable<AutomationElement> SearchRoots(AutomationElement window)
        {
            yield return window;

            // The task pane webview and ribbon can live in sibling
            // top-level windows of the same Excel process.
            int processId = window.Current.ProcessId;
            AutomationElementCollection children = AutomationElement.RootElement.FindAll(
                TreeScope.Children,
                new PropertyCondition(AutomationElement.ProcessIdProperty, processId));
            foreach (AutomationElement child in children)
            {
                if (child.Current.NativeWindowHandle != window.Current.NativeWindowHandle)
                {
                    yield return child;
                }
            }
        }

        private static AutomationElement FindByNormalizedName(AutomationElement root, string name)
        {
            foreach (AutomationElement element in WalkRaw(root, 30000))
            {
                if (NameMatches(element.Current.Name, name))
                {
                    return element;
                }
            }

            return null;
        }

        private static bool NameMatches(string candidate, string target)
        {
            if (string.IsNullOrEmpty(candidate))
            {
                return false;
            }

            return string.Equals(Normalize(candidate), Normalize(target), StringComparison.OrdinalIgnoreCase);
        }

        private static string Normalize(string value)
        {
            StringBuilder builder = new StringBuilder();
            bool lastWasSpace = true;
            foreach (char c in value)
            {
                if (char.IsWhiteSpace(c))
                {
                    if (!lastWasSpace)
                    {
                        builder.Append(' ');
                        lastWasSpace = true;
                    }
                }
                else
                {
                    builder.Append(c);
                    lastWasSpace = false;
                }
            }

            return builder.ToString().Trim();
        }

        private static void LogInvoke(AutomationElement element, string buttonName)
        {
            try
            {
                string dir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "DependencyExplorerDesktop");
                Directory.CreateDirectory(dir);
                File.AppendAllText(
                    Path.Combine(dir, "companion.log"),
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + " invoke [" + buttonName + "]"
                    + " name=[" + Normalize(element.Current.Name ?? string.Empty) + "]"
                    + " type=" + element.Current.ControlType.ProgrammaticName
                    + " class=" + element.Current.ClassName
                    + " offscreen=" + element.Current.IsOffscreen
                    + " automationId=" + element.Current.AutomationId
                    + Environment.NewLine);
            }
            catch
            {
                // Diagnostics must never break the shortcut.
            }
        }

        private static void LogDiagnostics(AutomationElement window, string buttonName)
        {
            try
            {
                string dir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "DependencyExplorerDesktop");
                Directory.CreateDirectory(dir);
                StringBuilder log = new StringBuilder();
                log.AppendLine(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + " button not found: " + buttonName);
                foreach (AutomationElement root in SearchRoots(window))
                {
                    log.AppendLine(" window: " + root.Current.Name + " class=" + root.Current.ClassName);
                    int shown = 0;
                    int total = 0;
                    foreach (AutomationElement element in WalkRaw(root, 30000))
                    {
                        total++;
                        string name = Normalize(element.Current.Name ?? string.Empty);
                        if (name.Length == 0)
                        {
                            continue;
                        }

                        if (name.IndexOf("Explorer", StringComparison.OrdinalIgnoreCase) >= 0
                            || name.IndexOf("Precedent", StringComparison.OrdinalIgnoreCase) >= 0
                            || name.IndexOf("Formula", StringComparison.OrdinalIgnoreCase) >= 0
                            || name.IndexOf("Shortcuts", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            log.AppendLine("  match: [" + name + "] type=" + element.Current.ControlType.ProgrammaticName
                                + " class=" + element.Current.ClassName + " offscreen=" + element.Current.IsOffscreen);
                            shown++;
                        }
                    }

                    log.AppendLine("  raw nodes walked: " + total + ", name matches: " + shown);
                }

                File.AppendAllText(Path.Combine(dir, "companion.log"), log.ToString());
            }
            catch
            {
                // Diagnostics must never break the shortcut.
            }
        }

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        private static extern IntPtr GetAncestor(IntPtr hWnd, uint gaFlags);
    }
}
