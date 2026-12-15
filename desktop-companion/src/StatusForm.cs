using System;
using System.Drawing;
using System.Windows.Forms;

namespace DependencyExplorerDesktop
{
    public sealed class StatusForm : Form
    {
        private readonly Action tracePrecedents;
        private readonly Action traceDependents;
        private readonly Action testExcel;
        private readonly Action exitApp;
        private bool allowClose;

        public StatusForm(Action tracePrecedents, Action traceDependents, Action testExcel, Action exitApp)
        {
            this.tracePrecedents = tracePrecedents;
            this.traceDependents = traceDependents;
            this.testExcel = testExcel;
            this.exitApp = exitApp;

            Text = "Dependency Explorer Desktop v2";
            Width = 440;
            Height = 250;
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;

            Label title = new Label();
            title.Text = "Dependency Explorer v2 is running";
            title.Font = new Font(FontFamily.GenericSansSerif, 11.0f, FontStyle.Bold);
            title.Left = 18;
            title.Top = 18;
            title.Width = 390;
            title.Height = 28;

            Label help = new Label();
            help.Text = "Ctrl+W / Ctrl+Shift+W open the Excel add-in navigator. These buttons open standalone navigation.";
            help.Left = 18;
            help.Top = 56;
            help.Width = 390;
            help.Height = 72;

            Button testButton = CreateButton("Test Excel", 18, 138, delegate { this.testExcel(); });
            Button precedentsButton = CreateButton("Precedents", 124, 138, delegate { this.tracePrecedents(); });
            Button dependentsButton = CreateButton("Dependents", 230, 138, delegate { this.traceDependents(); });
            Button hideButton = CreateButton("Hide", 18, 176, delegate { Hide(); });
            Button exitButton = CreateButton("Exit", 124, 176, delegate { allowClose = true; this.exitApp(); });

            Controls.Add(title);
            Controls.Add(help);
            Controls.Add(testButton);
            Controls.Add(precedentsButton);
            Controls.Add(dependentsButton);
            Controls.Add(hideButton);
            Controls.Add(exitButton);
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (!allowClose && e.CloseReason == CloseReason.UserClosing)
            {
                e.Cancel = true;
                Hide();
                return;
            }

            base.OnFormClosing(e);
        }

        private static Button CreateButton(string text, int left, int top, EventHandler onClick)
        {
            Button button = new Button();
            button.Text = text;
            button.Left = left;
            button.Top = top;
            button.Width = 98;
            button.Height = 30;
            button.Click += onClick;
            return button;
        }
    }
}
