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
        private readonly Label lblCols;
        private readonly TextBox txtColumns;
        private readonly CheckBox chkAddSourceCol;

        private readonly GroupBox grpRules;
        private readonly DataGridView gridRules;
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
        private CancellationTokenSource? _cts;
        private bool _isRu = false;

        public MainForm()
        {
            Size = new Size(800, 680);
            StartPosition = FormStartPosition.CenterScreen;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            BackColor = Color.FromArgb(248, 250, 252);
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
                Location = new Point(695, 16),
                Size = new Size(72, 30),
                Cursor = Cursors.Hand
            };
            btnLang.FlatAppearance.BorderColor = Color.FromArgb(71, 118, 164);
            btnLang.Click += (_, _) => { _isRu = !_isRu; UpdateLocalization(); };
            pnlHeader.Controls.AddRange(new Control[] { lblAppTitle, lblAppSub, btnLang });
            grpSource = new GroupBox
            {
                Location = new Point(18, 72),
                Size = new Size(748, 76),
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(24, 58, 92)
            };
            btnSelectFiles = CreateStyledButton(new Point(14, 26), new Size(165, 34), Color.FromArgb(24, 58, 92), Color.White);
            btnSelectFiles.Click += BtnSelectFiles_Click;

            btnSelectFolder = CreateStyledButton(new Point(186, 26), new Size(165, 34), Color.FromArgb(226, 232, 240), Color.FromArgb(30, 41, 59));
            btnSelectFolder.Click += BtnSelectFolder_Click;

            btnClearFiles = CreateStyledButton(new Point(358, 26), new Size(85, 34), Color.FromArgb(241, 245, 249), Color.FromArgb(100, 116, 139));
            btnClearFiles.Click += (_, _) => { _files.Clear(); UpdateFilesLabel(); };

            lblFilesInfo = new Label
            {
                Location = new Point(452, 33),
                Size = new Size(285, 22),
                Font = new Font("Segoe UI", 9f, FontStyle.Italic),
                ForeColor = Color.FromArgb(71, 85, 105)
            };
            grpSource.Controls.AddRange(new Control[] { btnSelectFiles, btnSelectFolder, btnClearFiles, lblFilesInfo });

            grpConfig = new GroupBox
            {
                Location = new Point(18, 156),
                Size = new Size(748, 122),
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(24, 58, 92)
            };
            lblSheet = new Label { Location = new Point(14, 30), AutoSize = true, Font = new Font("Segoe UI", 9f), ForeColor = Color.Black };
            cmbSheet = new ComboBox { Location = new Point(185, 27), Size = new Size(210, 24), Font = new Font("Segoe UI", 9f), Text = "SteelStructureDATA" };

            lblHeaderRows = new Label { Location = new Point(420, 30), AutoSize = true, Font = new Font("Segoe UI", 9f), ForeColor = Color.Black };
            numHeaderRows = new NumericUpDown { Location = new Point(615, 27), Size = new Size(115, 24), Minimum = 0, Maximum = 50, Value = 4, Font = new Font("Segoe UI", 9f) };

            lblMaxRows = new Label { Location = new Point(14, 64), AutoSize = true, Font = new Font("Segoe UI", 9f), ForeColor = Color.Black };
            numMaxRows = new NumericUpDown
            {
                Location = new Point(185, 61),
                Size = new Size(125, 24),
                Minimum = 1000,
                Maximum = 1040000,
                Increment = 50000,
                ThousandsSeparator = true,
                Value = 900000,
                Font = new Font("Segoe UI", 9f)
            };

            lblCols = new Label { Location = new Point(330, 64), AutoSize = true, Font = new Font("Segoe UI", 9f), ForeColor = Color.Black };
            txtColumns = new TextBox
            {
                Location = new Point(495, 61),
                Size = new Size(235, 24),
                Font = new Font("Segoe UI", 9f),
                PlaceholderText = "All (e.g. A-D, L, S, T, W)"
            };

            chkAddSourceCol = new CheckBox
            {
                Location = new Point(14, 93),
                AutoSize = true,
                Font = new Font("Segoe UI", 8.8f),
                ForeColor = Color.FromArgb(51, 65, 85),
                Checked = false
            };

            grpConfig.Controls.AddRange(new Control[] { lblSheet, cmbSheet, lblHeaderRows, numHeaderRows, lblMaxRows, numMaxRows, lblCols, txtColumns, chkAddSourceCol });

            grpRules = new GroupBox
            {
                Location = new Point(18, 286),
                Size = new Size(748, 245),
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                ForeColor = Color.FromArgb(24, 58, 92)
            };

            gridRules = new DataGridView
            {
                Location = new Point(14, 24),
                Size = new Size(720, 172),
                AllowUserToAddRows = false,
                RowHeadersVisible = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                Font = new Font("Segoe UI", 9f)
            };

            var colLetter = new DataGridViewTextBoxColumn { Name = "ColLetter", Width = 85 };
            var colOp = new DataGridViewComboBoxColumn
            {
                Name = "ColOp",
                Width = 175,
                DataSource = Enum.GetValues(typeof(FilterOperator))
            };
            var colVal = new DataGridViewTextBoxColumn { Name = "ColVal", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill };
            gridRules.Columns.AddRange(new DataGridViewColumn[] { colLetter, colOp, colVal });

            btnAddRule = CreateStyledButton(new Point(14, 204), new Size(125, 30), Color.FromArgb(226, 232, 240), Color.Black);
            btnAddRule.Click += (_, _) => gridRules.Rows.Add("V", FilterOperator.ExcludeEquals, "");

            btnDelRule = CreateStyledButton(new Point(146, 204), new Size(125, 30), Color.FromArgb(254, 226, 226), Color.FromArgb(153, 27, 27));
            btnDelRule.Click += (_, _) =>
            {
                foreach (DataGridViewRow r in gridRules.SelectedRows)
                    if (!r.IsNewRow) gridRules.Rows.Remove(r);
            };

            btnClearRules = CreateStyledButton(new Point(278, 204), new Size(105, 30), Color.FromArgb(241, 245, 249), Color.FromArgb(71, 85, 105));
            btnClearRules.Click += (_, _) => gridRules.Rows.Clear();

            btnSavePreset = CreateStyledButton(new Point(486, 204), new Size(120, 30), Color.FromArgb(240, 249, 255), Color.FromArgb(3, 105, 161));
            btnSavePreset.Click += BtnSavePreset_Click;

            btnLoadPreset = CreateStyledButton(new Point(614, 204), new Size(120, 30), Color.FromArgb(240, 249, 255), Color.FromArgb(3, 105, 161));
            btnLoadPreset.Click += BtnLoadPreset_Click;

            grpRules.Controls.AddRange(new Control[] { gridRules, btnAddRule, btnDelRule, btnClearRules, btnSavePreset, btnLoadPreset });

            rbXlsb = new RadioButton { Location = new Point(20, 542), AutoSize = true, Checked = true, Text = ".XLSB (Binary / Fast)", Font = new Font("Segoe UI", 9f, FontStyle.Bold) };
            rbXlsx = new RadioButton { Location = new Point(175, 542), AutoSize = true, Text = ".XLSX (Standard)", Font = new Font("Segoe UI", 9f) };
            chkOpenAfter = new CheckBox { Location = new Point(330, 542), AutoSize = true, Checked = true, Font = new Font("Segoe UI", 9f) };

            btnRun = CreateStyledButton(new Point(18, 572), new Size(610, 40), Color.FromArgb(22, 101, 52), Color.White);
            btnRun.Font = new Font("Segoe UI", 10f, FontStyle.Bold);
            btnRun.Click += BtnRun_Click;

            btnCancel = CreateStyledButton(new Point(636, 572), new Size(130, 40), Color.FromArgb(226, 232, 240), Color.Black);
            btnCancel.Enabled = false;
            btnCancel.Click += (_, _) => _cts?.Cancel();

            progressBar = new ProgressBar { Location = new Point(18, 618), Size = new Size(748, 12), Minimum = 0, Maximum = 100 };
            lblStatus = new Label { Location = new Point(18, 633), Size = new Size(748, 20), Font = new Font("Segoe UI", 8.5f), ForeColor = Color.FromArgb(71, 85, 105) };

            Controls.AddRange(new Control[] { pnlHeader, grpSource, grpConfig, grpRules, rbXlsb, rbXlsx, chkOpenAfter, btnRun, btnCancel, progressBar, lblStatus });

            LoadDefaultPreset();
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

        private void LoadDefaultPreset()
        {
            gridRules.Rows.Clear();
            gridRules.Rows.Add("V", FilterOperator.ExcludeEquals, "Painting of bolt connection");
            gridRules.Rows.Add("V", FilterOperator.ExcludeEquals, "Touch up of primary steel structures for pipe racks");
            gridRules.Rows.Add("V", FilterOperator.ExcludeEquals, "Touch up of primary steel structures for steel buildings and shelters");
            gridRules.Rows.Add("V", FilterOperator.ExcludeEquals, "Touch up of secondary steel structures");
            gridRules.Rows.Add("V", FilterOperator.ExcludeEquals, "Touch up primary metal structures for equipment");
        }

        private void UpdateLocalization()
        {
            if (_isRu)
            {
                Text = "GridForge v4.0 — Универсальный движок баз Excel";
                lblAppTitle.Text = "GridForge — Потоковый объединитель и фильтр таблиц Excel";
                lblAppSub.Text = "Поддержка Drag & Drop • Динамические фильтры • Авто-разбивка листов • Экспорт в .XLSB";
                grpSource.Text = "1. Исходные файлы (перетащите сюда или выберите)";
                btnSelectFiles.Text = "Выбрать файлы...";
                btnSelectFolder.Text = "Выбрать папку...";
                btnClearFiles.Text = "Очистить";
                grpConfig.Text = "2. Настройки листа, структуры и столбцов";
                lblSheet.Text = "Имя листа (пусто = все):";
                lblHeaderRows.Text = "Строк шапки (закрепить):";
                lblMaxRows.Text = "Лимит строк на лист:";
                lblCols.Text = "Столбцы (пусто = все):";
                chkAddSourceCol.Text = "Добавить в конец столбец с именем исходного файла";
                grpRules.Text = "3. Конструктор фильтров (Колонка / Условие / Значение)";
                gridRules.Columns["ColLetter"]!.HeaderText = "Колонка";
                gridRules.Columns["ColOp"]!.HeaderText = "Условие";
                gridRules.Columns["ColVal"]!.HeaderText = "Значение фильтра";
                btnAddRule.Text = "+ Добавить";
                btnDelRule.Text = "- Удалить";
                btnClearRules.Text = "Сбросить";
                btnSavePreset.Text = "Сохранить пресет";
                btnLoadPreset.Text = "Загрузить пресет";
                chkOpenAfter.Text = "Открыть файл после завершения";
                btnRun.Text = "ЗАПУСТИТЬ ОБЪЕДИНЕНИЕ И ЭКСПОРТ";
                btnCancel.Text = "Отмена";
                if (btnRun.Enabled) lblStatus.Text = "Готов к работе.";
            }
            else
            {
                Text = "GridForge v4.0 — Universal Excel Database Engine";
                lblAppTitle.Text = "GridForge — Streaming Excel Merger & Dynamic Filter";
                lblAppSub.Text = "Drag & Drop Support • Custom Filter Rules • Auto Sheet Splitting • Binary .XLSB Export";
                grpSource.Text = "1. Source Workbooks (Drag & Drop files here or browse)";
                btnSelectFiles.Text = "Select Files...";
                btnSelectFolder.Text = "Select Folder...";
                btnClearFiles.Text = "Clear";
                grpConfig.Text = "2. Sheet, Header & Column Extraction Settings";
                lblSheet.Text = "Sheet Name (blank = all):";
                lblHeaderRows.Text = "Header Rows (freeze):";
                lblMaxRows.Text = "Max Rows per Sheet:";
                lblCols.Text = "Columns (blank = all):";
                chkAddSourceCol.Text = "Append 'Source File' column at the end of each row";
                grpRules.Text = "3. Dynamic Filter Rules (Column / Operator / Value)";
                gridRules.Columns["ColLetter"]!.HeaderText = "Column";
                gridRules.Columns["ColOp"]!.HeaderText = "Operator";
                gridRules.Columns["ColVal"]!.HeaderText = "Filter Value";
                btnAddRule.Text = "+ Add Rule";
                btnDelRule.Text = "- Remove";
                btnClearRules.Text = "Clear All";
                btnSavePreset.Text = "Save Preset";
                btnLoadPreset.Text = "Load Preset";
                chkOpenAfter.Text = "Open output workbook after completion";
                btnRun.Text = "MERGE & EXPORT WORKBOOK";
                btnCancel.Text = "Cancel";
                if (btnRun.Enabled) lblStatus.Text = "Ready.";
            }
            UpdateFilesLabel();
        }
        private void UpdateFilesLabel()
        {
            if (_files.Count == 0)
                lblFilesInfo.Text = _isRu ? "Файлы не выбраны (можно перетащить мышью)" : "No files selected (Drag & Drop supported)";
            else
                lblFilesInfo.Text = _isRu ? $"Выбрано файлов: {_files.Count}" : $"Selected workbooks: {_files.Count}";
        }

        private void AddFilesAndDetectSheets(IEnumerable<string> paths)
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
                else if (sheets.Count > 0 && string.IsNullOrWhiteSpace(prev)) cmbSheet.Text = sheets[0];
            }
            catch { }
        }

        private void MainForm_DragDrop(object? sender, DragEventArgs e)
        {
            if (e.Data?.GetData(DataFormats.FileDrop) is string[] dropped)
                AddFilesAndDetectSheets(dropped);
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
                AddFilesAndDetectSheets(ofd.FileNames);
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
                AddFilesAndDetectSheets(found);
            }
        }

        private MergeProfile GetCurrentProfile()
        {
            var p = new MergeProfile
            {
                SheetName = cmbSheet.Text.Trim(),
                HeaderRows = (int)numHeaderRows.Value,
                MaxRowsPerSheet = (int)numMaxRows.Value,
                OutputColumns = txtColumns.Text.Trim(),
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
            numHeaderRows.Value = Math.Clamp(p.HeaderRows, 0, 50);
            numMaxRows.Value = Math.Clamp(p.MaxRowsPerSheet, 1000, 1040000);
            txtColumns.Text = p.OutputColumns;
            rbXlsb.Checked = p.ExportAsXlsb;
            rbXlsx.Checked = !p.ExportAsXlsb;
            chkAddSourceCol.Checked = p.AddSourceFileColumn;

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
