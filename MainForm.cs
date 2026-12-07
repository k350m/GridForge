using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;


namespace GridForge
{
    public sealed class MainForm : Form
    {
        private readonly Panel pnlHeader;
        private readonly Label lblAppTitle;
        private readonly Label lblAppSub;
        private readonly Button btnLang;

        private readonly GroupBox grpSource;
        private readonly Button btnSelectFiles;
        private readonly Button btnSelectFolder;
        private readonly Button btnClearFiles;
        private readonly Label lblFilesInfo;

        private readonly GroupBox grpConfig;
        private readonly Label lblSheet;
        private readonly ComboBox cmbSheet;
        private readonly Label lblHeaderRows;
        private readonly NumericUpDown numHeaderRows;
        private readonly Label lblMaxRows;
        private readonly NumericUpDown numMaxRows;
        private readonly CheckBox chkAddSourceCol;

        private readonly GroupBox grpColumns;
        private readonly CheckedListBox chkListColumns;
        private readonly Button btnColsAll;
        private readonly Button btnColsNone;
        private readonly Button btnRefreshCols;

        private readonly GroupBox grpRules;
        private readonly DataGridView gridRules;
        private readonly Button btnPickValues;
        private readonly Button btnAddRule;
        private readonly Button btnDelRule;
        private readonly Button btnClearRules;
        private readonly Button btnSavePreset;
        private readonly Button btnLoadPreset;

        private readonly RadioButton rbXlsb;
        private readonly RadioButton rbXlsx;
        private readonly CheckBox chkOpenAfter;

        private readonly Button btnRun;
        private readonly Button btnCancel;
        private readonly ProgressBar progressBar;
        private readonly Label lblStatus;

        private List<string> _files = new();
        private List<ColumnInfo> _detectedColumns = new();
        private CancellationTokenSource? _cts;
        private bool _isRu = false;

        public MainForm()
        {
            Size = new Size(980, 710);
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            BackColor = Color.FromArgb(248, 250, 252);
            Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
            AllowDrop = true;

            AllowDrop = true;
            DragEnter += (_, e) => { if (e.Data?.GetDataPresent(DataFormats.FileDrop) == true) e.Effect = DragDropEffects.Copy; };
            DragDrop += MainForm_DragDrop;

            pnlHeader = new Panel { Dock = DockStyle.Top, Height = 62, BackColor = Color.FromArgb(24, 58, 92) };
            lblAppTitle = new Label
            {
                Font = new Font("Segoe UI", 13f, FontStyle.Bold),
                ForeColor = Color.White,
                Location = new Point(20, 10),
                AutoSize = true
            };
            lblAppSub = new Label
            {
                Font = new Font("Segoe UI", 8.5f),
                ForeColor = Color.FromArgb(203, 213, 225),
                Location = new Point(22, 36),
                AutoSize = true
            };
            btnLang = new Button
            {
                Text = "EN / RU",
                Font = new Font("Segoe UI", 8.5f, FontStyle.Bold),
                ForeColor = Color.White,
                BackColor = Color.FromArgb(37, 84, 130),
                FlatStyle = FlatStyle.Flat,
                Location = new Point(875, 16),
                Size = new Size(72, 30),
                Cursor = Cursors.Hand
            };
            btnLang.FlatAppearance.BorderColor = Color.FromArgb(71, 118, 164);
            btnLang.Click += (_, _) => { _isRu = !_isRu; UpdateLocalization(); };
            pnlHeader.Controls.AddRange(new Control[] { lblAppTitle, lblAppSub, btnLang });
            grpSource = new GroupBox
            {
                Location = new Point(18, 70),
                Size = new Size(928, 72),
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(24, 58, 92)
            };
            btnSelectFiles = CreateStyledButton(new Point(14, 24), new Size(165, 34), Color.FromArgb(24, 58, 92), Color.White);
            btnSelectFiles.Click += BtnSelectFiles_Click;

            btnSelectFolder = CreateStyledButton(new Point(186, 24), new Size(165, 34), Color.FromArgb(226, 232, 240), Color.FromArgb(30, 41, 59));
            btnSelectFolder.Click += BtnSelectFolder_Click;

            btnClearFiles = CreateStyledButton(new Point(358, 24), new Size(85, 34), Color.FromArgb(241, 245, 249), Color.FromArgb(100, 116, 139));
            btnClearFiles.Click += (_, _) =>
            {
                _files.Clear();
                _detectedColumns.Clear();
                chkListColumns.Items.Clear();
                UpdateFilesLabel();
            };

            lblFilesInfo = new Label
            {
                Location = new Point(455, 31),
                Size = new Size(460, 22),
                Font = new Font("Segoe UI", 9f, FontStyle.Italic),
                ForeColor = Color.FromArgb(71, 85, 105)
            };
            grpSource.Controls.AddRange(new Control[] { btnSelectFiles, btnSelectFolder, btnClearFiles, lblFilesInfo });

            grpConfig = new GroupBox
            {
                Location = new Point(18, 148),
                Size = new Size(928, 74),
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(24, 58, 92)
            };
            lblSheet = new Label { Location = new Point(14, 30), AutoSize = true, Font = new Font("Segoe UI", 9f), ForeColor = Color.Black };
            cmbSheet = new ComboBox { Location = new Point(145, 27), Size = new Size(185, 24), Font = new Font("Segoe UI", 9f), Text = "SteelStructureDATA" };
            cmbSheet.SelectedIndexChanged += (_, _) => ReloadColumnsFromSelectedFile();

            lblHeaderRows = new Label { Location = new Point(345, 30), AutoSize = true, Font = new Font("Segoe UI", 9f), ForeColor = Color.Black };
            numHeaderRows = new NumericUpDown { Location = new Point(485, 27), Size = new Size(60, 24), Minimum = 1, Maximum = 50, Value = 4, Font = new Font("Segoe UI", 9f) };
            numHeaderRows.ValueChanged += (_, _) => ReloadColumnsFromSelectedFile();

            lblMaxRows = new Label { Location = new Point(560, 30), AutoSize = true, Font = new Font("Segoe UI", 9f), ForeColor = Color.Black };
            numMaxRows = new NumericUpDown
            {
                Location = new Point(685, 27),
                Size = new Size(105, 24),
                Minimum = 1000,
                Maximum = 1040000,
                Increment = 50000,
                ThousandsSeparator = true,
                Value = 900000,
                Font = new Font("Segoe UI", 9f)
            };

            chkAddSourceCol = new CheckBox
            {
                Location = new Point(800, 29),
                AutoSize = true,
                Font = new Font("Segoe UI", 8.8f),
                ForeColor = Color.FromArgb(51, 65, 85),
                Checked = false
            };
            grpConfig.Controls.AddRange(new Control[] { lblSheet, cmbSheet, lblHeaderRows, numHeaderRows, lblMaxRows, numMaxRows, chkAddSourceCol });

            grpColumns = new GroupBox
            {
                Location = new Point(18, 230),
                Size = new Size(320, 330),
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(24, 58, 92)
            };
            chkListColumns = new CheckedListBox
            {
                Location = new Point(12, 24),
                Size = new Size(296, 258),
                CheckOnClick = true,
                Font = new Font("Segoe UI", 8.8f),
                BorderStyle = BorderStyle.FixedSingle
            };
            btnColsAll = CreateStyledButton(new Point(12, 290), new Size(92, 28), Color.FromArgb(226, 232, 240), Color.Black);
            btnColsAll.Click += (_, _) => SetAllColumnsChecked(true);

            btnColsNone = CreateStyledButton(new Point(110, 290), new Size(92, 28), Color.FromArgb(241, 245, 249), Color.FromArgb(71, 85, 105));
            btnColsNone.Click += (_, _) => SetAllColumnsChecked(false);

            btnRefreshCols = CreateStyledButton(new Point(208, 290), new Size(100, 28), Color.FromArgb(240, 249, 255), Color.FromArgb(3, 105, 161));
            btnRefreshCols.Click += (_, _) => ReloadColumnsFromSelectedFile();

            grpColumns.Controls.AddRange(new Control[] { chkListColumns, btnColsAll, btnColsNone, btnRefreshCols });

            grpRules = new GroupBox
            {
                Location = new Point(348, 230),
                Size = new Size(598, 330),
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(24, 58, 92)
            };

            btnPickValues = CreateStyledButton(new Point(12, 24), new Size(574, 32), Color.FromArgb(3, 105, 161), Color.White);
            btnPickValues.Click += BtnPickValues_Click;

            gridRules = new DataGridView
            {
                Location = new Point(12, 64),
                Size = new Size(574, 218),
                AllowUserToAddRows = false,
                RowHeadersVisible = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                Font = new Font("Segoe UI", 8.8f)
            };

            var colLetter = new DataGridViewComboBoxColumn
            {
                Name = "ColLetter",
                Width = 180,
                DisplayStyle = DataGridViewComboBoxDisplayStyle.DropDownButton
            };
            var colOp = new DataGridViewComboBoxColumn
            {
                Name = "ColOp",
                Width = 145,
                DataSource = Enum.GetValues(typeof(FilterOperator))
            };
            var colVal = new DataGridViewTextBoxColumn { Name = "ColVal", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill };
            gridRules.Columns.AddRange(new DataGridViewColumn[] { colLetter, colOp, colVal });
            gridRules.DataError += (_, _) => { };

            btnAddRule = CreateStyledButton(new Point(12, 290), new Size(105, 28), Color.FromArgb(226, 232, 240), Color.Black);
            btnAddRule.Click += (_, _) =>
            {
                string defaultCol = colLetter.Items.Count > 0 ? colLetter.Items[0]!.ToString()! : "V";
                gridRules.Rows.Add(defaultCol, FilterOperator.ExcludeEquals, "");
            };

            btnDelRule = CreateStyledButton(new Point(123, 290), new Size(95, 28), Color.FromArgb(254, 226, 226), Color.FromArgb(153, 27, 27));
            btnDelRule.Click += (_, _) =>
            {
                foreach (DataGridViewRow r in gridRules.SelectedRows)
                    if (!r.IsNewRow) gridRules.Rows.Remove(r);
            };

            btnClearRules = CreateStyledButton(new Point(224, 290), new Size(85, 28), Color.FromArgb(241, 245, 249), Color.FromArgb(71, 85, 105));
            btnClearRules.Click += (_, _) => gridRules.Rows.Clear();

            btnSavePreset = CreateStyledButton(new Point(368, 290), new Size(105, 28), Color.FromArgb(240, 249, 255), Color.FromArgb(3, 105, 161));
            btnSavePreset.Click += BtnSavePreset_Click;

            btnLoadPreset = CreateStyledButton(new Point(479, 290), new Size(107, 28), Color.FromArgb(240, 249, 255), Color.FromArgb(3, 105, 161));
            btnLoadPreset.Click += BtnLoadPreset_Click;

            grpRules.Controls.AddRange(new Control[] { btnPickValues, gridRules, btnAddRule, btnDelRule, btnClearRules, btnSavePreset, btnLoadPreset });

            rbXlsb = new RadioButton { Location = new Point(20, 570), AutoSize = true, Checked = true, Text = ".XLSB (Binary / Fast)", Font = new Font("Segoe UI", 9f, FontStyle.Bold) };
            rbXlsx = new RadioButton { Location = new Point(175, 570), AutoSize = true, Text = ".XLSX (Standard)", Font = new Font("Segoe UI", 9f) };
            chkOpenAfter = new CheckBox { Location = new Point(330, 570), AutoSize = true, Checked = true, Font = new Font("Segoe UI", 9f) };

            btnRun = CreateStyledButton(new Point(18, 600), new Size(785, 40), Color.FromArgb(22, 101, 52), Color.White);
            btnRun.Font = new Font("Segoe UI", 10f, FontStyle.Bold);
            btnRun.Click += BtnRun_Click;

            btnCancel = CreateStyledButton(new Point(812, 600), new Size(134, 40), Color.FromArgb(226, 232, 240), Color.Black);
            btnCancel.Enabled = false;
            btnCancel.Click += (_, _) => _cts?.Cancel();

            progressBar = new ProgressBar { Location = new Point(18, 646), Size = new Size(928, 12), Minimum = 0, Maximum = 100 };
            lblStatus = new Label { Location = new Point(18, 661), Size = new Size(928, 20), Font = new Font("Segoe UI", 8.5f), ForeColor = Color.FromArgb(71, 85, 105) };

            Controls.AddRange(new Control[] { pnlHeader, grpSource, grpConfig, grpColumns, grpRules, rbXlsb, rbXlsx, chkOpenAfter, btnRun, btnCancel, progressBar, lblStatus });

            UpdateLocalization();
        }
        private static Button CreateStyledButton(Point loc, Size size, Color bg, Color fg)
        {
            var btn = new Button
            {
                Location = loc,
                Size = size,
                BackColor = bg,
                ForeColor = fg,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.8f, FontStyle.Bold),
                Cursor = Cursors.Hand
            };
            btn.FlatAppearance.BorderSize = 0;
            return btn;
        }

        private void UpdateLocalization()
        {
            if (_isRu)
            {
                Text = "GridForge v5.0 — Визуальный конструктор и движок баз Excel";
                lblAppTitle.Text = "GridForge — Потоковый объединитель и визуальный фильтр таблиц Excel";
                lblAppSub.Text = "Автоопределение имен столбцов • Выбор значений галочками • Разбивка по 900 тыс. строк • Экспорт в .XLSB";
                grpSource.Text = "1. Исходные файлы (перетащите сюда или выберите)";
                btnSelectFiles.Text = "Выбрать файлы...";
                btnSelectFolder.Text = "Выбрать папку...";
                btnClearFiles.Text = "Очистить";
                grpConfig.Text = "2. Настройки листа и лимитов";
                lblSheet.Text = "Лист (пусто=все):";
                lblHeaderRows.Text = "Строка шапки:";
                lblMaxRows.Text = "Лимит строк/лист:";
                chkAddSourceCol.Text = "+ Имя файла";
                grpColumns.Text = "3А. Столбцы для выгрузки";
                btnColsAll.Text = "Все";
                btnColsNone.Text = "Снять все";
                btnRefreshCols.Text = "Обновить";
                grpRules.Text = "3Б. Фильтры по столбцам";
                btnPickValues.Text = "🔍 Выбрать столбец и отметить значения для фильтра (как в Excel)...";
                gridRules.Columns["ColLetter"]!.HeaderText = "Столбец";
                gridRules.Columns["ColOp"]!.HeaderText = "Правило";
                gridRules.Columns["ColVal"]!.HeaderText = "Значение";
                btnAddRule.Text = "+ Правило";
                btnDelRule.Text = "- Удалить";
                btnClearRules.Text = "Очистить";
                btnSavePreset.Text = "Сохр. пресет";
                btnLoadPreset.Text = "Загр. пресет";
                chkOpenAfter.Text = "Открыть файл после завершения";
                btnRun.Text = "ЗАПУСТИТЬ ОБЪЕДИНЕНИЕ И ЭКСПОРТ";
                btnCancel.Text = "Отмена";
                if (btnRun.Enabled) lblStatus.Text = "Выберите файлы Excel, чтобы увидеть названия столбцов и настроить фильтры.";
            }
            else
            {
                Text = "GridForge v5.0 — Visual Excel Database Engine";
                lblAppTitle.Text = "GridForge — Streaming Excel Merger & Visual Filter Builder";
                lblAppSub.Text = "Auto Column Header Detection • Excel-Style Value Picker • Auto Sheet Split • Binary .XLSB Export";
                grpSource.Text = "1. Source Workbooks (Drag & Drop files here or browse)";
                btnSelectFiles.Text = "Select Files...";
                btnSelectFolder.Text = "Select Folder...";
                btnClearFiles.Text = "Clear";
                grpConfig.Text = "2. Sheet & Split Settings";
                lblSheet.Text = "Sheet (blank=all):";
                lblHeaderRows.Text = "Header Row:";
                lblMaxRows.Text = "Max Rows/Sheet:";
                chkAddSourceCol.Text = "+ Source File";
                grpColumns.Text = "3A. Columns to Keep";
                btnColsAll.Text = "Select All";
                btnColsNone.Text = "Unselect All";
                btnRefreshCols.Text = "Refresh";
                grpRules.Text = "3B. Column Filter Rules";
                btnPickValues.Text = "🔍 Scan Column & Pick Values to Include / Exclude...";
                gridRules.Columns["ColLetter"]!.HeaderText = "Column";
                gridRules.Columns["ColOp"]!.HeaderText = "Operator";
                gridRules.Columns["ColVal"]!.HeaderText = "Value";
                btnAddRule.Text = "+ Add Rule";
                btnDelRule.Text = "- Remove";
                btnClearRules.Text = "Clear";
                btnSavePreset.Text = "Save Preset";
                btnLoadPreset.Text = "Load Preset";
                chkOpenAfter.Text = "Open output workbook after completion";
                btnRun.Text = "MERGE & EXPORT WORKBOOK";
                btnCancel.Text = "Cancel";
                if (btnRun.Enabled) lblStatus.Text = "Select Excel files to auto-detect column names and configure filters.";
            }
            UpdateFilesLabel();
        }

        private void UpdateFilesLabel()
        {
            if (_files.Count == 0)
                lblFilesInfo.Text = _isRu ? "Файлы не выбраны (можно перетащить мышью)" : "No files selected (Drag & Drop supported)";
            else
                lblFilesInfo.Text = _isRu ? $"Выбрано файлов: {_files.Count} (шапка считана из 1-го файла)" : $"Selected workbooks: {_files.Count} (headers loaded from 1st file)";
        }

        private void AddFilesAndDetectStructure(IEnumerable<string> paths)
        {
            var valid = paths.Where(p =>
            {
                string ext = Path.GetExtension(p).ToLowerInvariant();
                string name = Path.GetFileName(p);
                return !name.StartsWith("~$") && (ext == ".xlsb" || ext == ".xlsx" || ext == ".xlsm");
            }).Distinct(StringComparer.OrdinalIgnoreCase).ToList();

            if (valid.Count == 0) return;
            _files = valid;
            UpdateFilesLabel();

            try
            {
                string prev = cmbSheet.Text;
                var sheets = MergeEngine.ReadSheetNames(_files[0]);
                cmbSheet.Items.Clear();
                foreach (var s in sheets) cmbSheet.Items.Add(s);
                if (sheets.Contains(prev)) cmbSheet.Text = prev;
                else if (sheets.Count > 0) cmbSheet.Text = sheets[0];
            }
            catch { }

            ReloadColumnsFromSelectedFile();
        }

        private void ReloadColumnsFromSelectedFile()
        {
            if (_files.Count == 0) return;
            try
            {
                _detectedColumns = MergeEngine.ReadColumnHeaders(_files[0], cmbSheet.Text.Trim(), (int)numHeaderRows.Value);

                chkListColumns.Items.Clear();
                var comboCol = (DataGridViewComboBoxColumn)gridRules.Columns["ColLetter"]!;
                comboCol.Items.Clear();

                foreach (var c in _detectedColumns)
                {
                    chkListColumns.Items.Add(c, true);
                    comboCol.Items.Add(c.DisplayText);
                }
            }
            catch (Exception ex)
            {
                lblStatus.Text = $"Header scan warning: {ex.Message}";
            }
        }

        private void SetAllColumnsChecked(bool state)
        {
            for (int i = 0; i < chkListColumns.Items.Count; i++)
                chkListColumns.SetItemChecked(i, state);
        }
        private async void BtnPickValues_Click(object? sender, EventArgs e)
        {
            if (_files.Count == 0 || _detectedColumns.Count == 0)
            {
                MessageBox.Show(_isRu ? "Сначала выберите файлы Excel!" : "Please select Excel files first!", "GridForge", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            using var colDialog = new Form
            {
                Text = _isRu ? "Выберите столбец для фильтрации" : "Select Column to Filter",
                Size = new Size(400, 150),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false
            };

            var cmbCol = new ComboBox
            {
                Location = new Point(16, 18),
                Size = new Size(350, 26),
                DropDownStyle = ComboBoxStyle.DropDownList,
                Font = new Font("Segoe UI", 9.5f)
            };
            foreach (var c in _detectedColumns) cmbCol.Items.Add(c);
            int vIdx = _detectedColumns.FindIndex(c => c.Letter == "V");
            cmbCol.SelectedIndex = vIdx >= 0 ? vIdx : 0;

            var btnScan = new Button
            {
                Text = _isRu ? "Загрузить значения столбца" : "Scan Column Values",
                Location = new Point(16, 58),
                Size = new Size(350, 34),
                BackColor = Color.FromArgb(24, 58, 92),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                DialogResult = DialogResult.OK
            };
            colDialog.Controls.AddRange(new Control[] { cmbCol, btnScan });

            if (colDialog.ShowDialog(this) != DialogResult.OK || cmbCol.SelectedItem is not ColumnInfo chosenCol)
                return;

            btnPickValues.Enabled = false;
            lblStatus.Text = _isRu ? $"Сканирование значений столбца {chosenCol.DisplayText}..." : $"Scanning values in {chosenCol.DisplayText}...";

            try
            {
                using var scanCts = new CancellationTokenSource();
                var freqs = await Task.Run(() => MergeEngine.ScanUniqueColumnValues(
                    _files.ToArray(), cmbSheet.Text.Trim(), (int)numHeaderRows.Value, chosenCol.Index, scanCts.Token));

                lblStatus.Text = _isRu ? "Готово." : "Ready.";

                using var valDlg = new ValuePickerDialog(chosenCol.DisplayText, freqs, _isRu);
                if (valDlg.ShowDialog(this) == DialogResult.OK && valDlg.SelectedValues.Count > 0)
                {
                    foreach (var v in valDlg.SelectedValues)
                    {
                        if (string.IsNullOrEmpty(v))
                        {
                            var op = valDlg.ChosenOperator == FilterOperator.ExcludeEquals ? FilterOperator.NotEmpty : FilterOperator.IsEmpty;
                            gridRules.Rows.Add(chosenCol.DisplayText, op, "");
                        }
                        else
                        {
                            gridRules.Rows.Add(chosenCol.DisplayText, valDlg.ChosenOperator, v);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Scan Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                btnPickValues.Enabled = true;
            }
        }

        private void MainForm_DragDrop(object? sender, DragEventArgs e)
        {
            if (e.Data?.GetData(DataFormats.FileDrop) is string[] dropped)
                AddFilesAndDetectStructure(dropped);
        }

        private void BtnSelectFiles_Click(object? sender, EventArgs e)
        {
            using var ofd = new OpenFileDialog
            {
                Title = _isRu ? "Выберите таблицы Excel" : "Select Excel Workbooks",
                Filter = "Excel Files (*.xlsb;*.xlsx;*.xlsm)|*.xlsb;*.xlsx;*.xlsm",
                Multiselect = true
            };
            if (ofd.ShowDialog() == DialogResult.OK)
                AddFilesAndDetectStructure(ofd.FileNames);
        }

        private void BtnSelectFolder_Click(object? sender, EventArgs e)
        {
            using var fbd = new FolderBrowserDialog
            {
                Description = _isRu ? "Выберите папку с таблицами Excel" : "Select folder containing Excel workbooks"
            };
            if (fbd.ShowDialog() == DialogResult.OK)
            {
                var found = Directory.GetFiles(fbd.SelectedPath, "*.xls*", SearchOption.TopDirectoryOnly);
                AddFilesAndDetectStructure(found);
            }
        }

        private MergeProfile GetCurrentProfile()
        {
            var selectedLetters = new List<string>();
            if (chkListColumns.Items.Count > 0 && chkListColumns.CheckedItems.Count < chkListColumns.Items.Count)
            {
                foreach (var item in chkListColumns.CheckedItems)
                {
                    if (item is ColumnInfo ci) selectedLetters.Add(ci.Letter);
                }
            }

            var p = new MergeProfile
            {
                SheetName = cmbSheet.Text.Trim(),
                HeaderRows = (int)numHeaderRows.Value,
                MaxRowsPerSheet = (int)numMaxRows.Value,
                SelectedColumnLetters = selectedLetters,
                ExportAsXlsb = rbXlsb.Checked,
                AddSourceFileColumn = chkAddSourceCol.Checked
            };

            foreach (DataGridViewRow row in gridRules.Rows)
            {
                if (row.IsNewRow) continue;
                string col = row.Cells["ColLetter"].Value?.ToString()?.Trim() ?? "";
                string val = row.Cells["ColVal"].Value?.ToString()?.Trim() ?? "";
                var op = row.Cells["ColOp"].Value is FilterOperator fo ? fo : FilterOperator.ExcludeEquals;
                if (!string.IsNullOrEmpty(col))
                    p.Rules.Add(new FilterRule { ColumnLetter = col, Operator = op, Value = val });
            }
            return p;
        }

        private void BtnSavePreset_Click(object? sender, EventArgs e)
        {
            using var sfd = new SaveFileDialog { Filter = "GridForge Preset (*.json)|*.json", FileName = "GridForge_Preset.json" };
            if (sfd.ShowDialog() != DialogResult.OK) return;
            File.WriteAllText(sfd.FileName, JsonSerializer.Serialize(GetCurrentProfile(), new JsonSerializerOptions { WriteIndented = true }));
        }

        private void BtnLoadPreset_Click(object? sender, EventArgs e)
        {
            using var ofd = new OpenFileDialog { Filter = "GridForge Preset (*.json)|*.json" };
            if (ofd.ShowDialog() != DialogResult.OK) return;
            var p = JsonSerializer.Deserialize<MergeProfile>(File.ReadAllText(ofd.FileName));
            if (p == null) return;

            cmbSheet.Text = p.SheetName;
            numHeaderRows.Value = Math.Clamp(p.HeaderRows, 1, 50);
            numMaxRows.Value = Math.Clamp(p.MaxRowsPerSheet, 1000, 1040000);
            rbXlsb.Checked = p.ExportAsXlsb;
            rbXlsx.Checked = !p.ExportAsXlsb;
            chkAddSourceCol.Checked = p.AddSourceFileColumn;

            if (p.SelectedColumnLetters.Count > 0 && chkListColumns.Items.Count > 0)
            {
                var set = new HashSet<string>(p.SelectedColumnLetters, StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < chkListColumns.Items.Count; i++)
                {
                    if (chkListColumns.Items[i] is ColumnInfo ci)
                        chkListColumns.SetItemChecked(i, set.Contains(ci.Letter));
                }
            }

            gridRules.Rows.Clear();
            foreach (var r in p.Rules)
                gridRules.Rows.Add(r.ColumnLetter, r.Operator, r.Value);
        }

        private async void BtnRun_Click(object? sender, EventArgs e)
        {
            if (_files.Count == 0)
            {
                MessageBox.Show(_isRu ? "Сначала выберите файлы или папку!" : "Please select files or a folder first!", "GridForge", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (chkListColumns.Items.Count > 0 && chkListColumns.CheckedItems.Count == 0)
            {
                MessageBox.Show(_isRu ? "Отметьте хотя бы один столбец для выгрузки!" : "Please check at least one column to export!", "GridForge", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            var profile = GetCurrentProfile();
            string dir = Path.GetDirectoryName(_files[0]) ?? Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
            string ext = profile.ExportAsXlsb ? ".xlsb" : ".xlsx";
            string outPath = Path.Combine(dir, $"GridForge_Export_{DateTime.Now:yyyy-MM-dd_HH-mm}{ext}");

            btnRun.Enabled = false;
            btnSelectFiles.Enabled = false;
            btnSelectFolder.Enabled = false;
            btnCancel.Enabled = true;
            progressBar.Value = 0;
            _cts = new CancellationTokenSource();

            var progress = new Progress<(int pct, string status)>(p =>
            {
                progressBar.Value = Math.Clamp(p.pct, 0, 100);
                lblStatus.Text = p.status;
            });

            try
            {
                var rep = await Task.Run(() => MergeEngine.Run(_files.ToArray(), outPath, profile, _isRu, progress, _cts.Token));

                if (chkOpenAfter.Checked && File.Exists(rep.OutputPath))
                    Process.Start(new ProcessStartInfo(rep.OutputPath) { UseShellExecute = true });

                string msg = _isRu
                    ? $"Обработка завершена за {rep.ElapsedSeconds:F2} сек.!\n\n• Сохранено строк: {rep.KeptRows:N0}\n• Исключено фильтром: {rep.FilteredOutRows:N0}\n• Создано листов: {rep.SheetsCreated}\n\nФайл:\n{rep.OutputPath}"
                    : $"Completed in {rep.ElapsedSeconds:F2} sec.!\n\n• Kept rows: {rep.KeptRows:N0}\n• Filtered out rows: {rep.FilteredOutRows:N0}\n• Sheets created: {rep.SheetsCreated}\n\nSaved to:\n{rep.OutputPath}";

                MessageBox.Show(msg, "GridForge", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (OperationCanceledException)
            {
                lblStatus.Text = _isRu ? "Операция отменена." : "Operation cancelled.";
                progressBar.Value = 0;
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "GridForge Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                btnRun.Enabled = true;
                btnSelectFiles.Enabled = true;
                btnSelectFolder.Enabled = true;
                btnCancel.Enabled = false;
                _cts?.Dispose();
                _cts = null;
            }
        }
    }
}
