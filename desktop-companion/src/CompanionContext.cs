using System;
using System.Drawing;
using System.Windows.Forms;

namespace DependencyExplorerDesktop
{
    public sealed class CompanionContext : ApplicationContext
    {
        private readonly NotifyIcon notifyIcon;
        private readonly KeyboardHook keyboardHook;
        private readonly ExcelInteropService excel = new ExcelInteropService();
        private readonly Control uiInvoker = new Control();
        private ExplorerForm currentForm;
        private StatusForm statusForm;

        public CompanionContext()
        {
            notifyIcon = new NotifyIcon();
            notifyIcon.Icon = SystemIcons.Application;
            notifyIcon.Text = "Dependency Explorer v2";
            notifyIcon.Visible = true;
            notifyIcon.ContextMenuStrip = BuildMenu();
            notifyIcon.DoubleClick += delegate { ShowExplorer(ExploreMode.Precedents); };
            IntPtr handle = uiInvoker.Handle;

            keyboardHook = new KeyboardHook();
            keyboardHook.ShortcutPressed += OnShortcutPressed;
            keyboardHook.Start();

            notifyIcon.ShowBalloonTip(2500, "Dependency Explorer v2", "Ctrl+W and Ctrl+Shift+W open the matching Excel add-in navigator.", ToolTipIcon.Info);
            ShowStatusWindow();
        }

        private ContextMenuStrip BuildMenu()
        {
            ContextMenuStrip menu = new ContextMenuStrip();
            menu.Items.Add("Show status", null, delegate { ShowStatusWindow(); });
            menu.Items.Add("Trace precedents", null, delegate { ShowExplorer(ExploreMode.Precedents); });
            menu.Items.Add("Trace dependents", null, delegate { ShowExplorer(ExploreMode.Dependents); });
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add("Exit", null, delegate { ExitThread(); });
            return menu;
        }

        private void OnShortcutPressed(object sender, ShortcutPressedEventArgs e)
        {
            if (uiInvoker.IsHandleCreated)
            {
                ExploreMode mode = e.Mode;
                uiInvoker.BeginInvoke((MethodInvoker)delegate { InvokeExcelAddinCommand(mode); });
            }
        }

        private void InvokeExcelAddinCommand(ExploreMode mode)
        {
            try
            {
                ExcelRibbonCommandService.Invoke(mode);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Dependency Explorer v2", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void ShowExplorer(ExploreMode mode)
        {
            try
            {
                ExplorerPayload payload = excel.BuildExplorerPayload(mode);
                if (currentForm == null || currentForm.IsDisposed)
                {
                    currentForm = new ExplorerForm(excel);
                }

                currentForm.LoadPayload(payload);
                currentForm.Show();
                currentForm.Activate();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Dependency Explorer v2", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void ShowStatusWindow()
        {
            if (statusForm == null || statusForm.IsDisposed)
            {
                statusForm = new StatusForm(
                    delegate { ShowExplorer(ExploreMode.Precedents); },
                    delegate { ShowExplorer(ExploreMode.Dependents); },
                    delegate { TestExcelConnection(); },
                    delegate { ExitThread(); });
            }

            statusForm.Show();
            statusForm.Activate();
        }

        private void TestExcelConnection()
        {
            try
            {
                ExplorerPayload payload = excel.BuildExplorerPayload(ExploreMode.Precedents);
                MessageBox.Show("Connected to Excel. Selected cell: " + payload.Root.Location, "Dependency Explorer v2", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Dependency Explorer v2", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        protected override void ExitThreadCore()
        {
            keyboardHook.Dispose();
            if (currentForm != null && !currentForm.IsDisposed)
            {
                currentForm.Close();
            }
            if (statusForm != null && !statusForm.IsDisposed)
            {
                statusForm.Close();
            }
            notifyIcon.Visible = false;
            notifyIcon.Dispose();
            uiInvoker.Dispose();
            base.ExitThreadCore();
        }
    }
}
