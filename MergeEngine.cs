using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using ClosedXML.Excel;
using ExcelDataReader;

namespace GridForge
{
    public enum FilterOperator
    {
        ExcludeEquals,
        ExcludeContains,
        ExcludeStartsWith,
        IncludeEquals,
        IncludeContains,
        IncludeStartsWith,
        NotEmpty,
        IsEmpty
    }

    public sealed class ColumnInfo
    {
        public int Index { get; set; }
        public string Letter { get; set; } = "";
        public string HeaderName { get; set; } = "";
        public string DisplayText => string.IsNullOrWhiteSpace(HeaderName) ? $"[{Letter}] (Column {Index + 1})" : $"[{Letter}] {HeaderName}";
        public override string ToString() => DisplayText;
    }

    public sealed class FilterRule
    {
        public string ColumnLetter { get; set; } = "";
        public FilterOperator Operator { get; set; } = FilterOperator.ExcludeEquals;
        public string Value { get; set; } = "";
    }

    public sealed class MergeProfile
    {
        public string SheetName { get; set; } = "";
        public int HeaderRows { get; set; } = 4;
        public int MaxRowsPerSheet { get; set; } = 900_000;
        public List<string> SelectedColumnLetters { get; set; } = new();
        public bool ExportAsXlsb { get; set; } = true;
        public bool AddSourceFileColumn { get; set; } = false;
        public List<FilterRule> Rules { get; set; } = new();
    }

    public sealed class MergeReport
    {
        public long KeptRows { get; set; }
        public long FilteredOutRows { get; set; }
        public int SheetsCreated { get; set; }
        public string OutputPath { get; set; } = "";
        public double ElapsedSeconds { get; set; }
    }
    public static class MergeEngine
    {
        public static string IndexToColumnLetter(int index)
        {
            string res = "";
            int n = index + 1;
            while (n > 0)
            {
                int rem = (n - 1) % 26;
                res = (char)('A' + rem) + res;
                n = (n - 1) / 26;
            }
            return res;
        }

        public static int ColumnToIndex(string col)
        {
            if (string.IsNullOrWhiteSpace(col)) return -1;
            string s = col.Trim().ToUpperInvariant();
            if (s.StartsWith("[") && s.Contains(']'))
                s = s.Substring(1, s.IndexOf(']') - 1).Trim();

            int sum = 0;
            for (int i = 0; i < s.Length; i++)
            {
                if (s[i] < 'A' || s[i] > 'Z') return -1;
                sum = sum * 26 + (s[i] - 'A' + 1);
            }
            return sum - 1;
        }
        public static List<ColumnInfo> ReadColumnHeaders(string filePath, string sheetName, int headerRowNumber)
        {
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
            var cols = new List<ColumnInfo>();
            int targetRow = Math.Max(1, headerRowNumber);

            using var stream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 65536);
            using var reader = ExcelReaderFactory.CreateReader(stream);

            do
            {
                if (!string.IsNullOrWhiteSpace(sheetName) &&
                    !reader.Name.Equals(sheetName.Trim(), StringComparison.OrdinalIgnoreCase) &&
                    !reader.Name.Contains(sheetName.Trim(), StringComparison.OrdinalIgnoreCase))
                    continue;

                int r = 0;
                int maxCols = 0;
                string[] lastValidHeaders = Array.Empty<string>();

                while (reader.Read())
                {
                    r++;
                    if (reader.FieldCount > maxCols)
                    {
                        maxCols = reader.FieldCount;
                        Array.Resize(ref lastValidHeaders, maxCols);
                    }

                    for (int c = 0; c < reader.FieldCount; c++)
                    {
                        string val = reader.GetValue(c)?.ToString()?.Replace("\r", " ").Replace("\n", " ").Trim() ?? "";
                        if (!string.IsNullOrEmpty(val))
                            lastValidHeaders[c] = val;
                    }

                    if (r >= targetRow) break;
                }

                for (int c = 0; c < maxCols; c++)
                {
                    cols.Add(new ColumnInfo
                    {
                        Index = c,
                        Letter = IndexToColumnLetter(c),
                        HeaderName = c < lastValidHeaders.Length ? (lastValidHeaders[c] ?? "") : ""
                    });
                }
                break;
            } while (reader.NextResult());

            return cols;
        }

        public static List<string> ReadSheetNames(string filePath)
        {
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
            var list = new List<string>();
            using var stream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 65536);
            using var reader = ExcelReaderFactory.CreateReader(stream);
            do
            {
                list.Add(reader.Name);
            } while (reader.NextResult());
            return list;
        }
        public static Dictionary<string, int> ScanUniqueColumnValues(string[] files, string sheetName, int headerRows, int colIndex, CancellationToken ct)
        {
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
            var freq = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

            foreach (var file in files)
            {
                ct.ThrowIfCancellationRequested();
                using var fs = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 1048576, FileOptions.SequentialScan);
                using var reader = ExcelReaderFactory.CreateReader(fs);

                do
                {
                    if (!string.IsNullOrWhiteSpace(sheetName) &&
                        !reader.Name.Equals(sheetName.Trim(), StringComparison.OrdinalIgnoreCase) &&
                        !reader.Name.Contains(sheetName.Trim(), StringComparison.OrdinalIgnoreCase))
                        continue;

                    int r = 0;
                    while (reader.Read())
                    {
                        r++;
                        if (r <= headerRows) continue;
                        if (r % 50_000 == 0) ct.ThrowIfCancellationRequested();

                        string val = colIndex < reader.FieldCount ? (reader.GetValue(colIndex)?.ToString()?.Trim() ?? "") : "";
                        if (freq.TryGetValue(val, out int cnt))
                        {
                            freq[val] = cnt + 1;
                        }
                        else if (freq.Count < 5000)
                        {
                            freq[val] = 1;
                        }
                    }

                    if (!string.IsNullOrWhiteSpace(sheetName)) break;
                } while (reader.NextResult());
            }

            return freq;
        }
        public static MergeReport Run(
            string[] files, string outputPath, MergeProfile profile, int lang,
            IProgress<(int pct, string status)> progress, CancellationToken ct)
        {
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
            var sw = Stopwatch.StartNew();

            var compiledRules = new List<(int Col, FilterOperator Op, string Val)>();
            foreach (var r in profile.Rules)
            {
                int cIdx = ColumnToIndex(r.ColumnLetter);
                if (cIdx < 0) continue;
                bool needsVal = r.Operator != FilterOperator.NotEmpty && r.Operator != FilterOperator.IsEmpty;
                if (needsVal && string.IsNullOrWhiteSpace(r.Value)) continue;
                compiledRules.Add((cIdx, r.Operator, r.Value.Trim()));
            }

            var includeGroups = compiledRules
                .Where(r => r.Op == FilterOperator.IncludeEquals || r.Op == FilterOperator.IncludeContains ||
                            r.Op == FilterOperator.IncludeStartsWith || r.Op == FilterOperator.NotEmpty || r.Op == FilterOperator.IsEmpty)
                .GroupBy(r => r.Col)
                .ToDictionary(g => g.Key, g => g.ToList());

            var excludeRules = compiledRules
                .Where(r => r.Op == FilterOperator.ExcludeEquals || r.Op == FilterOperator.ExcludeContains || r.Op == FilterOperator.ExcludeStartsWith)
                .ToList();

            var selectedCols = profile.SelectedColumnLetters
                .Select(ColumnToIndex)
                .Where(idx => idx >= 0)
                .Distinct()
                .OrderBy(idx => idx)
                .ToList();

            bool useColFilter = selectedCols.Count > 0;

            long kept = 0;
            long removed = 0;
            int sheetNum = 1;
            int rowsOnSheet = 0;
            int maxCols = 0;

            string baseSheet = string.IsNullOrWhiteSpace(profile.SheetName) ? "MergedData" : profile.SheetName.Trim();
            if (baseSheet.Length > 25) baseSheet = baseSheet.Substring(0, 25);

            var headerCache = new List<object?[]>();
            var buffer = new List<object?[]>(15_000);

            using var wb = new XLWorkbook();
            var ws = wb.Worksheets.Add($"{baseSheet}_{sheetNum}");
            for (int f = 0; f < files.Length; f++)
            {
                ct.ThrowIfCancellationRequested();
                string file = files[f];
                string fName = Path.GetFileName(file);
                int basePct = (f * 78) / files.Length;

                progress?.Report((basePct, lang switch
                {
                    1 => $"Файл {f + 1}/{files.Length}: {fName}",
                    2 => $"Dosya {f + 1}/{files.Length}: {fName}",
                    _ => $"File {f + 1}/{files.Length}: {fName}"
                }));

                using var fs = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 1048576, FileOptions.SequentialScan);
                using var reader = ExcelReaderFactory.CreateReader(fs);

                do
                {
                    if (!string.IsNullOrWhiteSpace(profile.SheetName) &&
                        !reader.Name.Equals(profile.SheetName.Trim(), StringComparison.OrdinalIgnoreCase) &&
                        !reader.Name.Contains(profile.SheetName.Trim(), StringComparison.OrdinalIgnoreCase))
                        continue;

                    int rowIdx = 0;
                    while (reader.Read())
                    {
                        rowIdx++;
                        int fCount = reader.FieldCount;

                        if (rowIdx <= profile.HeaderRows)
                        {
                            if (f == 0)
                            {
                                var hRow = ExtractRow(reader, fCount, selectedCols, useColFilter, profile.AddSourceFileColumn, rowIdx == profile.HeaderRows ? "Source File" : "");
                                if (hRow.Length > maxCols) maxCols = hRow.Length;
                                headerCache.Add(hRow);

                                if (rowIdx == profile.HeaderRows)
                                    FlushRows(ws, headerCache, 1);
                            }
                            continue;
                        }

                        if (rowIdx % 30_000 == 0)
                        {
                            ct.ThrowIfCancellationRequested();
                            double rps = (kept + removed) / Math.Max(0.1, sw.Elapsed.TotalSeconds);
                            progress?.Report((basePct, lang switch
                            {
                                1 => $"Файл {f + 1}/{files.Length} | Строк: {kept:N0} | Лист #{sheetNum} | Скорость: {rps:N0} стр/с",
                                2 => $"Dosya {f + 1}/{files.Length} | Alınan: {kept:N0} | Sayfa #{sheetNum} | Hız: {rps:N0} satır/sn",
                                _ => $"File {f + 1}/{files.Length} | Kept: {kept:N0} | Sheet #{sheetNum} | Speed: {rps:N0} rows/s"
                            }));
                        }

                        if (!EvaluateRow(reader, fCount, includeGroups, excludeRules))
                        {
                            removed++;
                            continue;
                        }

                        var dataRow = ExtractRow(reader, fCount, selectedCols, useColFilter, profile.AddSourceFileColumn, fName);
                        if (dataRow.Length > maxCols) maxCols = dataRow.Length;

                        buffer.Add(dataRow);
                        kept++;
                        rowsOnSheet++;

                        if (buffer.Count >= 15_000)
                        {
                            FlushRows(ws, buffer, profile.HeaderRows + 1 + (rowsOnSheet - buffer.Count));
                            buffer.Clear();
                        }

                        if (rowsOnSheet >= profile.MaxRowsPerSheet)
                        {
                            if (buffer.Count > 0)
                            {
                                FlushRows(ws, buffer, profile.HeaderRows + 1 + (rowsOnSheet - buffer.Count));
                                buffer.Clear();
                            }
                            StyleHeader(ws, profile.HeaderRows, maxCols);
                            sheetNum++;
                            rowsOnSheet = 0;
                            ws = wb.Worksheets.Add($"{baseSheet}_{sheetNum}");
                            if (headerCache.Count > 0) FlushRows(ws, headerCache, 1);
                        }
                    }

                    if (!string.IsNullOrWhiteSpace(profile.SheetName)) break;
                } while (reader.NextResult());
            }
            if (buffer.Count > 0)
            {
                FlushRows(ws, buffer, profile.HeaderRows + 1 + (rowsOnSheet - buffer.Count));
                buffer.Clear();
            }
            StyleHeader(ws, profile.HeaderRows, maxCols);

            string finalPath;
            if (!profile.ExportAsXlsb)
            {
                finalPath = Path.ChangeExtension(outputPath, ".xlsx");
                progress?.Report((85, lang switch { 1 => "Сохранение .xlsx...", 2 => ".xlsx kaydediliyor...", _ => "Saving .xlsx workbook..." }));
                wb.SaveAs(finalPath);
            }
            else
            {
                string tmpXlsx = Path.Combine(Path.GetTempPath(), $"gf_tmp_{Guid.NewGuid():N}.xlsx");
                progress?.Report((82, lang switch { 1 => "Запись буферного файла...", 2 => "Geçici dosya yazılıyor...", _ => "Writing intermediate workbook..." }));
                wb.SaveAs(tmpXlsx);

                progress?.Report((90, lang switch { 1 => "Конвертация в бинарный .xlsb...", 2 => ".xlsb formatına dönüştürülüyor...", _ => "Converting to binary .xlsb..." }));
                finalPath = ConvertToXlsb(tmpXlsx, outputPath);
                try { if (File.Exists(tmpXlsx)) File.Delete(tmpXlsx); } catch { }
            }

            sw.Stop();
            progress?.Report((100, lang switch { 1 => "Завершено!", 2 => "Tamamlandı!", _ => "Completed!" }));

            return new MergeReport
            {
                KeptRows = kept,
                FilteredOutRows = removed,
                SheetsCreated = sheetNum,
                OutputPath = finalPath,
                ElapsedSeconds = sw.Elapsed.TotalSeconds
            };
        }
        private static bool EvaluateRow(
            IExcelDataReader reader, int fCount,
            Dictionary<int, List<(int Col, FilterOperator Op, string Val)>> includeGroups,
            List<(int Col, FilterOperator Op, string Val)> excludeRules)
        {
            foreach (var grp in includeGroups)
            {
                string val = grp.Key < fCount ? (reader.GetValue(grp.Key)?.ToString()?.Trim() ?? "") : "";
                bool ok = false;
                foreach (var r in grp.Value)
                {
                    ok = r.Op switch
                    {
                        FilterOperator.IncludeEquals => val.Equals(r.Val, StringComparison.OrdinalIgnoreCase),
                        FilterOperator.IncludeContains => val.Contains(r.Val, StringComparison.OrdinalIgnoreCase),
                        FilterOperator.IncludeStartsWith => val.StartsWith(r.Val, StringComparison.OrdinalIgnoreCase),
                        FilterOperator.NotEmpty => val.Length > 0,
                        FilterOperator.IsEmpty => val.Length == 0,
                        _ => false
                    };
                    if (ok) break;
                }
                if (!ok) return false;
            }

            foreach (var r in excludeRules)
            {
                string val = r.Col < fCount ? (reader.GetValue(r.Col)?.ToString()?.Trim() ?? "") : "";
                bool hit = r.Op switch
                {
                    FilterOperator.ExcludeEquals => val.Equals(r.Val, StringComparison.OrdinalIgnoreCase),
                    FilterOperator.ExcludeContains => val.Contains(r.Val, StringComparison.OrdinalIgnoreCase),
                    FilterOperator.ExcludeStartsWith => val.StartsWith(r.Val, StringComparison.OrdinalIgnoreCase),
                    _ => false
                };
                if (hit) return false;
            }

            return true;
        }

        private static object?[] ExtractRow(IExcelDataReader reader, int fCount, List<int> cols, bool useFilter, bool addSource, string sourceLabel)
        {
            int baseLen = useFilter ? cols.Count : fCount;
            var arr = new object?[addSource ? baseLen + 1 : baseLen];

            if (!useFilter)
            {
                for (int c = 0; c < fCount; c++) arr[c] = reader.GetValue(c);
            }
            else
            {
                for (int i = 0; i < cols.Count; i++)
                {
                    int src = cols[i];
                    arr[i] = src < fCount ? reader.GetValue(src) : null;
                }
            }

            if (addSource) arr[baseLen] = sourceLabel;
            return arr;
        }

        private static void FlushRows(IXLWorksheet ws, List<object?[]> rows, int startRow)
        {
            for (int r = 0; r < rows.Count; r++)
            {
                var row = rows[r];
                int target = startRow + r;
                for (int c = 0; c < row.Length; c++)
                {
                    if (row[c] != null)
                        ws.Cell(target, c + 1).Value = XLCellValue.FromObject(row[c]);
                }
            }
        }

        private static void StyleHeader(IXLWorksheet ws, int headerRows, int colCount)
        {
            if (headerRows <= 0 || colCount <= 0) return;
            var rng = ws.Range(1, 1, headerRows, colCount);
            rng.Style.Font.FontName = "Segoe UI";
            rng.Style.Font.FontSize = 9;
            rng.Style.Font.Bold = true;
            rng.Style.Fill.BackgroundColor = XLColor.FromArgb(24, 58, 92);
            rng.Style.Font.FontColor = XLColor.White;
            rng.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            rng.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
            rng.Style.Alignment.WrapText = true;
            ws.SheetView.FreezeRows(headerRows);
        }

        private static string ConvertToXlsb(string sourceXlsx, string targetXlsb)
        {
            Type? excelType = Type.GetTypeFromProgID("Excel.Application");
            if (excelType == null)
            {
                string fb = Path.ChangeExtension(targetXlsb, ".xlsx");
                File.Copy(sourceXlsx, fb, true);
                return fb;
            }

            dynamic? app = null, wbs = null, wb = null;
            try
            {
                app = Activator.CreateInstance(excelType);
                app!.Visible = false;
                app.DisplayAlerts = false;
                app.ScreenUpdating = false;
                wbs = app.Workbooks;
                wb = wbs.Open(sourceXlsx);
                wb.SaveAs(targetXlsb, 50);
                wb.Close(false);
                app.Quit();
                return targetXlsb;
            }
            catch
            {
                string fb = Path.ChangeExtension(targetXlsb, ".xlsx");
                File.Copy(sourceXlsx, fb, true);
                return fb;
            }
            finally
            {
                if (wb != null) Marshal.FinalReleaseComObject(wb);
                if (wbs != null) Marshal.FinalReleaseComObject(wbs);
                if (app != null) Marshal.FinalReleaseComObject(app);
            }
        }
    }
}
