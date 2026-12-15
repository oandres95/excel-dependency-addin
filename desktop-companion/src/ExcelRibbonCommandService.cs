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

            AutomationElement window = AutomationElement.FromHandle(root);
            string actionName = mode == ExploreMode.Precedents ? "Precedents" : "Dependents";
            if (TryInvokeButton(window, actionName))
            {
                return;
            }

            if (!TryInvokeButton(window, "Open Explorer"))
            {
                throw new InvalidOperationException("Excel could not find the 'Open Explorer' ribbon button. Make sure Dependency Explorer is installed in Excel and that Excel can reach its hosted page.");
            }

            DateTime deadline = DateTime.UtcNow.AddMilliseconds(TaskpaneLoadTimeoutMilliseconds);
            while (DateTime.UtcNow < deadline)
            {
                Thread.Sleep(PollIntervalMilliseconds);
                window = AutomationElement.FromHandle(root);
                if (TryInvokeButton(window, actionName))
                {
                    return;
                }
            }

            throw new InvalidOperationException("Dependency Explorer opened, but its '" + actionName + "' button did not become available within 15 seconds. Check that the task pane finished loading, then try again.");
        }

        private static bool TryInvokeButton(AutomationElement window, string buttonName)
        {
            Condition commandCondition = new AndCondition(
                new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Button),
                new PropertyCondition(AutomationElement.NameProperty, buttonName));
            AutomationElement button = window.FindFirst(TreeScope.Descendants, commandCondition);
            if (button == null)
            {
                return false;
            }

            object pattern;
            if (!button.TryGetCurrentPattern(InvokePattern.Pattern, out pattern))
            {
                return false;
            }

            ((InvokePattern)pattern).Invoke();
            return true;
        }

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        private static extern IntPtr GetAncestor(IntPtr hWnd, uint gaFlags);
    }
}
