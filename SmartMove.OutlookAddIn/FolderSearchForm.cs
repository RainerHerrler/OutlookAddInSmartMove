using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace SmartMove.OutlookAddIn
{
    internal sealed class FolderSearchForm : Form
    {
        private readonly IReadOnlyList<MoveSuggestion> folders;
        private readonly TextBox searchBox;
        private readonly ListBox results;
        private readonly Label status;
        private readonly Button moveButton;

        public MoveSuggestion SelectedFolder => results.SelectedItem as MoveSuggestion;

        public FolderSearchForm(IReadOnlyList<MoveSuggestion> folders)
        {
            this.folders = folders;
            Text = "SmartMove – Search";
            AutoScaleDimensions = new SizeF(96F, 96F);
            AutoScaleMode = AutoScaleMode.Dpi;
            Font = new Font("Segoe UI", 10F, FontStyle.Regular, GraphicsUnit.Point);
            ClientSize = new Size(960, 500);
            MinimumSize = new Size(600, 360);
            StartPosition = FormStartPosition.CenterParent;
            MinimizeBox = false;
            MaximizeBox = false;
            ShowInTaskbar = false;

            // Rows and buttons size themselves, so nothing is clipped at any DPI or font scaling.
            var layout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(16, 12, 16, 12),
                ColumnCount = 1,
                RowCount = 5
            };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var label = new Label
            {
                Text = "Zielordner suchen (Name oder Pfad):",
                AutoSize = true,
                Margin = new Padding(0, 0, 0, 6)
            };
            searchBox = new TextBox
            {
                Dock = DockStyle.Fill,
                Margin = new Padding(0, 0, 0, 10),
                TabIndex = 0
            };
            results = new ListBox
            {
                Dock = DockStyle.Fill,
                Margin = new Padding(0),
                FormattingEnabled = true,
                HorizontalScrollbar = true,
                IntegralHeight = false,
                TabIndex = 1
            };
            results.Format += (sender, args) => args.Value = DisplayPath(args.ListItem as MoveSuggestion);
            status = new Label
            {
                AutoSize = true,
                Margin = new Padding(0, 10, 0, 10)
            };
            moveButton = CreateButton("Verschieben", 2);
            var cancelButton = CreateButton("Abbrechen", 3);
            cancelButton.DialogResult = DialogResult.Cancel;
            cancelButton.Margin = new Padding(10, 0, 0, 0);
            var buttons = new FlowLayoutPanel
            {
                FlowDirection = FlowDirection.RightToLeft,
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = false,
                Margin = new Padding(0)
            };
            buttons.Controls.Add(cancelButton);
            buttons.Controls.Add(moveButton);

            layout.Controls.Add(label, 0, 0);
            layout.Controls.Add(searchBox, 0, 1);
            layout.Controls.Add(results, 0, 2);
            layout.Controls.Add(status, 0, 3);
            layout.Controls.Add(buttons, 0, 4);
            Controls.Add(layout);
            AcceptButton = moveButton;
            CancelButton = cancelButton;
            searchBox.TextChanged += (sender, args) => FilterFolders();
            searchBox.KeyDown += OnSearchKeyDown;
            results.SelectedIndexChanged += (sender, args) => moveButton.Enabled = SelectedFolder != null;
            results.MouseDoubleClick += (sender, args) =>
            {
                if (args.Button == MouseButtons.Left && results.IndexFromPoint(args.Location) != ListBox.NoMatches)
                {
                    ChooseFolder();
                }
            };
            moveButton.Click += (sender, args) => ChooseFolder();
            Shown += (sender, args) => searchBox.Focus();
            FilterFolders();
        }

        private static Button CreateButton(string text, int tabIndex)
        {
            return new Button
            {
                Text = text,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                MinimumSize = new Size(130, 36),
                Padding = new Padding(14, 4, 14, 4),
                Margin = new Padding(0),
                TabIndex = tabIndex
            };
        }

        // Folder paths start with the account/store name ("\\konto@example.org\Posteingang\…"); show them without it.
        private static string DisplayPath(MoveSuggestion folder)
        {
            string path = (folder?.FolderPath ?? string.Empty).TrimStart('\\');
            int separator = path.IndexOf('\\');
            return separator >= 0 && separator < path.Length - 1 ? path.Substring(separator + 1) : path;
        }

        private void FilterFolders()
        {
            MoveSuggestion previous = SelectedFolder;
            string[] terms = searchBox.Text.Split((char[])null, StringSplitOptions.RemoveEmptyEntries);
            results.BeginUpdate();
            try
            {
                results.Items.Clear();
                foreach (MoveSuggestion folder in folders)
                {
                    string path = DisplayPath(folder);
                    if (terms.All(term => path.IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0))
                    {
                        results.Items.Add(folder);
                    }
                }
                if (results.Items.Count > 0)
                {
                    int previousIndex = previous == null ? -1 : results.Items.IndexOf(previous);
                    results.SelectedIndex = previousIndex >= 0 ? previousIndex : 0;
                }
                moveButton.Enabled = SelectedFolder != null;
                status.Text = results.Items.Count == 0
                    ? "Keine passenden Zielordner gefunden."
                    : string.Format("{0:N0} Zielordner – Enter / Doppelklick: verschieben · Esc: abbrechen", results.Items.Count);
            }
            finally
            {
                results.EndUpdate();
            }
        }

        private void OnSearchKeyDown(object sender, KeyEventArgs args)
        {
            if ((args.KeyCode == Keys.Down || args.KeyCode == Keys.Up) && results.Items.Count > 0)
            {
                int step = args.KeyCode == Keys.Down ? 1 : -1;
                results.SelectedIndex = Math.Max(0, Math.Min(results.Items.Count - 1, results.SelectedIndex + step));
                args.SuppressKeyPress = true;
            }
        }

        private void ChooseFolder()
        {
            if (SelectedFolder != null)
            {
                DialogResult = DialogResult.OK;
                Close();
            }
        }
    }
}
