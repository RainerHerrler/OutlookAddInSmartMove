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
            ClientSize = new Size(780, 440);
            MinimumSize = new Size(540, 320);
            StartPosition = FormStartPosition.CenterParent;
            MinimizeBox = false;
            MaximizeBox = false;
            ShowInTaskbar = false;

            var label = new Label
            {
                Text = "Zielordner suchen (Name oder Pfad):",
                Location = new Point(16, 14),
                AutoSize = true
            };
            searchBox = new TextBox
            {
                Location = new Point(16, 38),
                Size = new Size(748, 24),
                Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
                TabIndex = 0
            };
            results = new ListBox
            {
                Location = new Point(16, 72),
                Size = new Size(748, 302),
                Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right,
                DisplayMember = nameof(MoveSuggestion.FolderPath),
                HorizontalScrollbar = true,
                IntegralHeight = false,
                TabIndex = 1
            };
            status = new Label
            {
                Location = new Point(16, 384),
                Size = new Size(748, 18),
                Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right
            };
            moveButton = new Button
            {
                Text = "Verschieben",
                Location = new Point(526, 408),
                Size = new Size(114, 26),
                Anchor = AnchorStyles.Bottom | AnchorStyles.Right,
                TabIndex = 2
            };
            var cancelButton = new Button
            {
                Text = "Abbrechen",
                DialogResult = DialogResult.Cancel,
                Location = new Point(650, 408),
                Size = new Size(114, 26),
                Anchor = AnchorStyles.Bottom | AnchorStyles.Right,
                TabIndex = 3
            };
            Controls.AddRange(new Control[] { label, searchBox, results, status, moveButton, cancelButton });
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
                    if (terms.All(term => folder.FolderPath.IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0))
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
