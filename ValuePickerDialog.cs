using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace GridForge
{
    public sealed class ValuePickerDialog : Form
    {
        private readonly TextBox txtSearch;
        private readonly CheckedListBox chkValues;
        private readonly Button btnSelectAll;
        private readonly Button btnUnselectAll;
        private readonly Button btnExcludeChecked;
        private readonly Button btnIncludeChecked;
        private readonly Button btnCancel;

        private readonly List<(string Val, int Count)> _allItems;
        private readonly HashSet<string> _checkedSet = new(StringComparer.OrdinalIgnoreCase);
        private readonly int _lang; // 0 = EN, 1 = RU, 2 = TR

        public FilterOperator ChosenOperator { get; private set; } = FilterOperator.ExcludeEquals;
        public List<string> SelectedValues => _checkedSet.ToList();

        public ValuePickerDialog(string columnTitle, Dictionary<string, int> frequencies, int lang)
        {
            _lang = lang;
            _allItems = frequencies
                .OrderByDescending(x => x.Value)
                .ThenBy(x => x.Key, StringComparer.OrdinalIgnoreCase)
                .Select(x => (x.Key, x.Value))
                .ToList();

            Text = _lang switch
            {
                1 => $"Значения столбца: {columnTitle}",
                2 => $"Sütun Değerleri: {columnTitle}",
                _ => $"Column Values: {columnTitle}"
            };

            Size = new Size(560, 520);
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            BackColor = Color.FromArgb(248, 250, 252);

            var lblHint = new Label
            {
                Text = _lang switch
                {
                    1 => $"Найдено уникальных значений: {_allItems.Count:N0}. Отметьте галочками нужные:",
                    2 => $"Benzersiz değer sayısı: {_allItems.Count:N0}. Filtrelemek istediklerinizi işaretleyin:",
                    _ => $"Found {_allItems.Count:N0} unique values. Check items to filter:"
                },
                Location = new Point(16, 14),
                AutoSize = true,
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                ForeColor = Color.FromArgb(24, 58, 92)
            };

            txtSearch = new TextBox
            {
                Location = new Point(16, 40),
                Size = new Size(510, 25),
                Font = new Font("Segoe UI", 9.5f),
                PlaceholderText = _lang switch
                {
                    1 => "Быстрый поиск по значениям...",
                    2 => "Değerler içinde hızlı ara...",
                    _ => "Search values..."
                }
            };
            txtSearch.TextChanged += (_, _) => PopulateList(txtSearch.Text.Trim());

            chkValues = new CheckedListBox
            {
                Location = new Point(16, 74),
                Size = new Size(510, 300),
                CheckOnClick = true,
                Font = new Font("Segoe UI", 9f),
                BorderStyle = BorderStyle.FixedSingle
            };
            chkValues.ItemCheck += ChkValues_ItemCheck;

            btnSelectAll = new Button
            {
                Text = _lang switch { 1 => "Отметить видимые", 2 => "Görünenleri İşaretle", _ => "Check Visible" },
                Location = new Point(16, 382),
                Size = new Size(150, 28),
                Font = new Font("Segoe UI", 8.5f)
            };
            btnSelectAll.Click += (_, _) => SetAllVisibleChecked(true);

            btnUnselectAll = new Button
            {
                Text = _lang switch { 1 => "Снять все", 2 => "Tümünü Kaldır", _ => "Uncheck All" },
                Location = new Point(174, 382),
                Size = new Size(125, 28),
                Font = new Font("Segoe UI", 8.5f)
            };
            btnUnselectAll.Click += (_, _) =>
            {
                _checkedSet.Clear();
                PopulateList(txtSearch.Text.Trim());
            };

            btnExcludeChecked = new Button
            {
                Text = _lang switch { 1 => "ИСКЛЮЧИТЬ отмеченные", 2 => "İŞARETLİLERİ ÇIKAR", _ => "EXCLUDE Checked" },
                Location = new Point(16, 424),
                Size = new Size(195, 38),
                BackColor = Color.FromArgb(185, 28, 28),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnExcludeChecked.FlatAppearance.BorderSize = 0;
            btnExcludeChecked.Click += (_, _) =>
            {
                ChosenOperator = FilterOperator.ExcludeEquals;
                DialogResult = DialogResult.OK;
                Close();
            };

            btnIncludeChecked = new Button
            {
                Text = _lang switch { 1 => "ОСТАВИТЬ только отмеченные", 2 => "SADECE İŞARETLİLERİ AL", _ => "INCLUDE Only Checked" },
                Location = new Point(219, 424),
                Size = new Size(205, 38),
                BackColor = Color.FromArgb(22, 101, 52),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btnIncludeChecked.FlatAppearance.BorderSize = 0;
            btnIncludeChecked.Click += (_, _) =>
            {
                ChosenOperator = FilterOperator.IncludeEquals;
                DialogResult = DialogResult.OK;
                Close();
            };

            btnCancel = new Button
            {
                Text = _lang switch { 1 => "Отмена", 2 => "İptal", _ => "Cancel" },
                Location = new Point(432, 424),
                Size = new Size(94, 38),
                Font = new Font("Segoe UI", 9f)
            };
            btnCancel.Click += (_, _) => { DialogResult = DialogResult.Cancel; Close(); };

            Controls.AddRange(new Control[] { lblHint, txtSearch, chkValues, btnSelectAll, btnUnselectAll, btnExcludeChecked, btnIncludeChecked, btnCancel });
            PopulateList("");
        }

        private void PopulateList(string query)
        {
            chkValues.ItemCheck -= ChkValues_ItemCheck;
            chkValues.BeginUpdate();
            chkValues.Items.Clear();

            foreach (var item in _allItems)
            {
                if (query.Length > 0 && !item.Val.Contains(query, StringComparison.OrdinalIgnoreCase))
                    continue;

                string display = item.Val.Length == 0
                    ? _lang switch
                    {
                        1 => $"<Пусто>  ({item.Count:N0} стр.)",
                        2 => $"<Boş>  ({item.Count:N0} satır)",
                        _ => $"<Blank>  ({item.Count:N0} rows)"
                    }
                    : $"{item.Val}  ({item.Count:N0})";

                int idx = chkValues.Items.Add(new ValueItem(item.Val, display));
                if (_checkedSet.Contains(item.Val))
                    chkValues.SetItemChecked(idx, true);
            }

            chkValues.EndUpdate();
            chkValues.ItemCheck += ChkValues_ItemCheck;
        }

        private void ChkValues_ItemCheck(object? sender, ItemCheckEventArgs e)
        {
            if (chkValues.Items[e.Index] is ValueItem vi)
            {
                if (e.NewValue == CheckState.Checked) _checkedSet.Add(vi.RawValue);
                else _checkedSet.Remove(vi.RawValue);
            }
        }

        private void SetAllVisibleChecked(bool state)
        {
            for (int i = 0; i < chkValues.Items.Count; i++)
                chkValues.SetItemChecked(i, state);
        }

        private sealed class ValueItem
        {
            public string RawValue { get; }
            private readonly string _display;
            public ValueItem(string raw, string display) { RawValue = raw; _display = display; }
            public override string ToString() => _display;
        }
    }
}
