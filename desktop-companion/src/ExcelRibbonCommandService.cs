using System;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Automation;

namespace DependencyExplorerDesktop
{
    internal static class ExcelRibbonCommandService
    {
        private const uint GA_ROOT = 2;
        private const int TaskpaneLoadTimeoutMilliseconds = 15000;
        private const int PollIntervalMilliseconds = 250;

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
            foreach (string marker in markers)
            {
                Condition condition = new PropertyCondition(AutomationElement.NameProperty, marker);
                if (window.FindFirst(TreeScope.Descendants, condition) != null)
                {
                    return true;
                }
            }

            return false;
        }

        private static bool TryInvokeButton(AutomationElement window, string buttonName)
        {
            Condition commandCondition = new AndCondition(
                new OrCondition(
                    new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Button),
                    new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.SplitButton)),
                new PropertyCondition(AutomationElement.NameProperty, buttonName));
            AutomationElementCollection buttons = window.FindAll(TreeScope.Descendants, commandCondition);

            // The same command exists on the Home group and on the
            // Dependency Explorer tab; prefer a visible (on-screen) one.
            AutomationElement fallback = null;
            foreach (AutomationElement button in buttons)
            {
                object pattern;
                if (!button.TryGetCurrentPattern(InvokePattern.Pattern, out pattern))
                {
                    continue;
                }

                if (fallback == null)
                {
                    fallback = button;
                }

                if (!button.Current.IsOffscreen)
                {
                    ((InvokePattern)pattern).Invoke();
                    return true;
                }
            }

            if (fallback != null)
            {
                object pattern;
                if (fallback.TryGetCurrentPattern(InvokePattern.Pattern, out pattern))
                {
                    ((InvokePattern)pattern).Invoke();
                    return true;
                }
            }

            return false;
        }

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        private static extern IntPtr GetAncestor(IntPtr hWnd, uint gaFlags);
    }
}
