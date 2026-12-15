using System;
using System.Drawing;
using System.Windows.Forms;

namespace DependencyExplorerDesktop
{
    public sealed class ExplorerForm : Form
    {
        private readonly ExcelInteropService excel;
        private readonly ListView listView;
        private readonly Label formulaLabel;
        private readonly Button previousButton;
        private readonly Button nextButton;
        private readonly Button goButton;
        private ExplorerPayload payload;

        public ExplorerForm(ExcelInteropService excel)
        {
            this.excel = excel;
            Text = "Dependency Explorer";
            Width = 760;
            Height = 430;
            StartPosition = FormStartPosition.CenterScreen;
            TopMost = true;

            listView = new ListView();
            listView.View = View.Details;
            listView.FullRowSelect = true;
            listView.HideSelection = false;
            listView.Dock = DockStyle.Fill;
            listView.Columns.Add("Element", 180);
            listView.Columns.Add("Info", 260);
            listView.Columns.Add("Value", 120);
            listView.Columns.Add("Location", 180);
            listView.SelectedIndexChanged += delegate { NavigateSelected(false); };
            listView.DoubleClick += delegate { NavigateSelected(true); };

            formulaLabel = new Label();
            formulaLabel.Dock = DockStyle.Top;
            formulaLabel.Height = 44;
            formulaLabel.Padding = new Padding(8);
            formulaLabel.Font = new Font(FontFamily.GenericSansSerif, 9.0f, FontStyle.Bold);

            Panel footer = new Panel();
            footer.Dock = DockStyle.Bottom;
            footer.Height = 46;

            previousButton = new Button();
            previousButton.Text = "Previous";
            previousButton.Left = 8;
            previousButton.Top = 8;
            previousButton.Width = 90;
            previousButton.Click += delegate { MoveSelection(-1); };

            nextButton = new Button();
            nextButton.Text = "Next";
            nextButton.Left = 104;
            nextButton.Top = 8;
            nextButton.Width = 90;
            nextButton.Click += delegate { MoveSelection(1); };

            goButton = new Button();
            goButton.Text = "Go";
            goButton.Left = 200;
            goButton.Top = 8;
            goButton.Width = 70;
            goButton.Click += delegate { NavigateSelected(true); };

            footer.Controls.Add(previousButton);
            footer.Controls.Add(nextButton);
            footer.Controls.Add(goButton);

            Controls.Add(listView);
            Controls.Add(formulaLabel);
            Controls.Add(footer);

            FormClosed += delegate { excel.RestoreHighlight(); };
        }

        public void LoadPayload(ExplorerPayload newPayload)
        {
            payload = newPayload;
            Text = payload.Mode == ExploreMode.Dependents ? "Dependency Explorer - Dependents" : "Dependency Explorer - Precedents";
            formulaLabel.Text = payload.Root.Location + "    " + payload.Root.Formula;

            listView.Items.Clear();
            foreach (ExplorerItem item in payload.Items)
            {
                ListViewItem row = new ListViewItem(item.Element);
                row.SubItems.Add(item.Info);
                row.SubItems.Add(item.Value);
                row.SubItems.Add(item.Location);
                row.Tag = item;

                if (item.IsMessage)
                {
                    row.ForeColor = Color.Gray;
                }

                listView.Items.Add(row);
            }

            if (listView.Items.Count > 0)
            {
                listView.Items[0].Selected = true;
                listView.Items[0].Focused = true;
            }
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == Keys.Down)
            {
                MoveSelection(1);
                return true;
            }
            if (keyData == Keys.Up)
            {
                MoveSelection(-1);
                return true;
            }
            if (keyData == Keys.Enter)
            {
                NavigateSelected(true);
                return true;
            }
            if (keyData == Keys.Escape)
            {
                Close();
                return true;
            }

            return base.ProcessCmdKey(ref msg, keyData);
        }

        private void MoveSelection(int delta)
        {
            if (listView.Items.Count == 0)
            {
                return;
            }

            int index = listView.SelectedIndices.Count > 0 ? listView.SelectedIndices[0] : 0;
            index += delta;
            if (index < 0)
            {
                index = 0;
            }
            if (index >= listView.Items.Count)
            {
                index = listView.Items.Count - 1;
            }

            listView.Items[index].Selected = true;
            listView.Items[index].Focused = true;
            listView.Items[index].EnsureVisible();
        }

        private void NavigateSelected(bool activateExcel)
        {
            if (listView.SelectedItems.Count == 0)
            {
                return;
            }

            ExplorerItem item = listView.SelectedItems[0].Tag as ExplorerItem;
            if (item == null || item.Target == null)
            {
                return;
            }

            try
            {
                excel.NavigateAndHighlight(item.Target);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Dependency Explorer", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
    }
}
