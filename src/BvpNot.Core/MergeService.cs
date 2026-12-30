using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using ClosedXML.Excel;

namespace BvpNot.Core
{
    public sealed class MergeService : ITemplateMergeService
    {
        public MergeResult Merge(RegisterKind kind, string inputFolder, string outputFolder) =>
            Merge(kind, inputFolder, outputFolder, null, null);

        public MergeResult Merge(RegisterKind kind, string inputFolder, string outputFolder, string templatePath, string previousPath) =>
            Merge(kind, inputFolder, outputFolder, templatePath, previousPath, null);

        public MergeResult Merge(RegisterKind kind, string inputFolder, string outputFolder, string templatePath,
            string previousPath, Action<string> progress)
        {
            if (kind != RegisterKind.Bvp && kind != RegisterKind.Not) throw new ArgumentOutOfRangeException(nameof(kind));
            var input = Path.GetFullPath(inputFolder).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            var output = Path.GetFullPath(outputFolder).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            if (string.Equals(input, output, StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("Выберите отдельную папку для итоговых файлов.", nameof(outputFolder));

            var allFiles = Directory.GetFiles(inputFolder, "*", SearchOption.TopDirectoryOnly);
            var files = allFiles.Where(IsExcelInput).Where(path => !SameFile(path, templatePath) && !SameFile(path, previousPath))
                .OrderBy(path => path, StringComparer.OrdinalIgnoreCase).ThenBy(path => path, StringComparer.Ordinal).ToArray();
            var schema = new RegisterSchema(kind);
            var diagnostics = new List<Diagnostic>();
            var source = new List<SourceRow>();
            var filesRead = 0;
            var subfolders = Directory.GetDirectories(inputFolder)
                .Where(path => !string.Equals(Path.GetFullPath(path), output, StringComparison.OrdinalIgnoreCase)).ToArray();
            foreach (var folder in subfolders)
                diagnostics.Add(SourceReader.Problem(Path.GetFileName(folder), null, null,
                    "Вложенная папка не обработана. Выберите её отдельно или перенесите нужные книги на верхний уровень."));
            if (files.Length == 0)
                diagnostics.Add(SourceReader.Problem(null, null, null, "В выбранной папке нет Excel-книг."));

            progress?.Invoke("Чтение входных книг…");
            foreach (var file in files)
            {
                if (GeneratedWorkbook.IsGenerated(file))
                {
                    diagnostics.Add(SourceReader.Problem(Path.GetFileName(file), null, null,
                        "Это ранее созданный свод. Уберите его из входной папки и повторите сведение."));
                    continue;
                }
                try
                {
                    if (SourceReader.Read(file, schema, source, diagnostics)) filesRead++;
                }
                catch (Exception error) when (error is IOException || error is UnauthorizedAccessException ||
                    error is ArgumentException || error is FormatException || error is NotSupportedException ||
                    error.GetType().Namespace == "ExcelDataReader.Exceptions" || error is System.Xml.XmlException)
                {
                    diagnostics.Add(SourceReader.Problem(Path.GetFileName(file), null, null, "Книга не прочитана полностью: " + error.Message));
                }
            }

            var weekly = source.SelectMany(row => RowRules.SplitPeople(row, schema, diagnostics)).ToList();
            var prior = new List<SourceRow>();
            var baselineComplete = true;
            var conflicts = false;
            var combined = weekly;
            if (!string.IsNullOrWhiteSpace(previousPath))
            {
                progress?.Invoke("Сверка с предыдущим сводом…");
                baselineComplete = SourceReader.Read(previousPath, schema, prior, diagnostics);
                if (!baselineComplete) throw new InvalidOperationException("Не удалось прочитать предыдущий свод полностью. Проверьте выбранную базу.");
                prior.ForEach(row => row.Previous = true);
                prior = prior.SelectMany(row => RowRules.SplitPeople(row, schema, diagnostics)).ToList();
                combined = WeeklyUpdate.Combine(prior, weekly, schema, diagnostics, out conflicts);
            }
            foreach (var row in combined) RowRules.Validate(row, schema, diagnostics);
            var rows = combined.OrderBy(row => !row.Date.HasValue || row.DateSuspect)
                .ThenBy(row => row.DateSuspect ? null : row.Date).ToList();
            WarnDuplicates(rows, schema, diagnostics);
            Directory.CreateDirectory(outputFolder);
            var name = (kind == RegisterKind.Bvp ? "БВП" : "НОТ") + "_" + DateTime.Now.ToString("yyyy-MM-dd_HH-mm-ss", CultureInfo.InvariantCulture)
                + "_" + Guid.NewGuid().ToString("N").Substring(0, 8);
            if (rows.Count == 0)
                diagnostics.Add(SourceReader.Problem(null, null, null, "Нет строк для свода. Проверьте состав входных книг."));
            var complete = files.Length > 0 && filesRead == files.Length && subfolders.Length == 0 && rows.Count > 0 && baselineComplete && !conflicts;
            var workbookPath = rows.Count > 0
                ? Path.Combine(outputFolder, name + (complete ? "_Свод.xlsx" : "_НЕПОЛНЫЙ.xlsx")) : null;
            var protocolPath = Path.Combine(outputFolder, name + "_Протокол.txt");
            var temporaryBook = workbookPath == null ? null : workbookPath + ".tmp.xlsx";
            var temporaryProtocol = protocolPath + ".tmp";
            try
            {
                progress?.Invoke("Запись свода и протокола…");
                if (temporaryBook != null)
                {
                    if (string.IsNullOrWhiteSpace(templatePath)) WriteWorkbook(temporaryBook, schema, rows);
                    else TemplateWorkbook.Write(temporaryBook, templatePath, schema, rows);
                }
                WriteProtocol(temporaryProtocol, complete, files.Length, filesRead, source.Count, rows, diagnostics, prior.Count,
                    kind == RegisterKind.Bvp && !string.IsNullOrWhiteSpace(templatePath) ? 6 : 2);
                if (temporaryBook != null) File.Move(temporaryBook, workbookPath);
                File.Move(temporaryProtocol, protocolPath);
            }
            catch
            {
                if (temporaryBook != null) File.Delete(temporaryBook);
                File.Delete(temporaryProtocol);
                if (workbookPath != null) File.Delete(workbookPath);
                throw;
            }
            progress?.Invoke(complete ? "Сведение завершено." : "Сведение завершено с неполным результатом.");
            var snapshotPath = complete ? null : workbookPath;
            return new MergeResult(workbookPath, protocolPath, files.Length, filesRead, source.Count, rows.Count,
                diagnostics.AsReadOnly(), complete, snapshotPath);
        }

        private static bool IsExcelInput(string path)
        {
            var extension = Path.GetExtension(path);
            return !Path.GetFileName(path).StartsWith("~$", StringComparison.Ordinal) &&
                new[] { ".xls", ".xlsx", ".xlsm", ".xlsb" }.Contains(extension, StringComparer.OrdinalIgnoreCase);
        }

        private static bool SameFile(string left, string right) => !string.IsNullOrWhiteSpace(left) && !string.IsNullOrWhiteSpace(right) &&
            string.Equals(Path.GetFullPath(left), Path.GetFullPath(right), StringComparison.OrdinalIgnoreCase);

        private static void WarnDuplicates(IEnumerable<SourceRow> rows, RegisterSchema schema, List<Diagnostic> diagnostics)
        {
            var departmentColumn = schema.Kind == RegisterKind.Bvp ? 43 : 0;
            var groups = rows.Where(row => RowRules.Text(row, schema.MaterialColumn) != "" && RowRules.Text(row, departmentColumn) != "")
                .GroupBy(row => new { Date = row.Date?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) ?? Comparable(RowRules.Text(row, schema.DateColumn)),
                    Material = Comparable(RowRules.Text(row, schema.MaterialColumn)),
                    Department = Comparable(RowRules.Text(row, departmentColumn)),
                    Person = schema.Kind == RegisterKind.Bvp ? Comparable(RowRules.Text(row, 0)) : "" }).Where(group => group.Skip(1).Any());
            foreach (var group in groups)
                foreach (var row in group)
                    RowRules.Add(row, schema, schema.MaterialColumn,
                        "Есть другое сообщение с теми же номером, датой и отделом. Все строки сохранены; проверьте повтор или редакцию.", diagnostics, false);
        }

        private static string Comparable(string value) => string.Concat(value.Where(c => !char.IsWhiteSpace(c))).ToUpperInvariant();

        private static void WriteWorkbook(string path, RegisterSchema schema, IList<SourceRow> rows)
        {
            using (var book = new XLWorkbook())
            {
                var sheet = book.AddWorksheet(schema.Kind == RegisterKind.Bvp ? "БВП" : "НОТ");
                var width = schema.Headers.Length;
                var header = sheet.Range(1, 1, 1, width);
                header.Style.Fill.BackgroundColor = XLColor.FromHtml("#234461");
                header.Style.Font.FontColor = XLColor.White;
                header.Style.Font.Bold = true;
                header.Style.Alignment.WrapText = true;
                header.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
                sheet.Row(1).Height = 78;
                for (var col = 0; col < width; col++)
                {
                    sheet.Cell(1, col + 1).SetValue(schema.Headers[col]);
                    sheet.Column(col + 1).Width = schema.Headers[col].Length > 55 ? 35 : 23;
                }
                sheet.SheetView.FreezeRows(1);
                for (var i = 0; i < rows.Count; i++)
                {
                    var entry = rows[i];
                    for (var col = 0; col < width; col++)
                    {
                        var cell = sheet.Cell(i + 2, col + 1);
                        if (entry.Errors.TryGetValue(col, out var error)) cell.SetValue("Ошибка Excel: " + error);
                        else if (col == schema.DateColumn && entry.Date.HasValue) SetDate(cell, entry.Date.Value);
                        else if (col == schema.MaterialColumn || (schema.Kind == RegisterKind.Bvp && col == 15))
                        {
                            if (RegisterSchema.HasValue(entry.Values[col])) cell.SetValue(RowRules.Text(entry, col));
                        }
                        else if (entry.Values[col] is DateTime date) SetDate(cell, date);
                        else if (entry.Values[col] is double number) cell.SetValue(number);
                        else if (entry.Values[col] is int integer) cell.SetValue(integer);
                        else if (entry.Values[col] is bool boolean) cell.SetValue(boolean);
                        else if (entry.Values[col] is string text) cell.SetValue(text);
                        else if (entry.Values[col] != null) cell.SetValue(RowRules.Text(entry, col));
                        if (entry.RedColumns.Contains(col)) cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#FFC7CE");
                        if (entry.Split && col == schema.MaterialColumn) cell.Style.Font.FontColor = XLColor.Blue;
                    }
                }
                sheet.Range(1, 1, rows.Count + 1, width).SetAutoFilter();
                if (rows.Count > 0)
                {
                    var body = sheet.Range(2, 1, rows.Count + 1, width);
                    body.Style.Alignment.WrapText = true;
                    body.Style.Alignment.Vertical = XLAlignmentVerticalValues.Top;
                }
                WriteMetadataSheet(book, rows, schema);
                book.SaveAs(path);
            }
        }

        // Лист метаданных: маркеры программы и отметки о разделённых строках с сигнатурой строки.
        // При повторном чтении этого свода статус разделения восстанавливается из метаданных, цвета не читаются.
        private static void WriteMetadataSheet(XLWorkbook book, IList<SourceRow> rows, RegisterSchema schema)
        {
            var meta = book.AddWorksheet(SummaryMeta.SheetName);
            meta.Cell(1, 1).SetValue(SummaryMeta.Generator);
            meta.Cell(1, 2).SetValue("BvpNot 1.0");
            meta.Cell(2, 1).SetValue("PROGRAM");
            meta.Cell(2, 2).SetValue("БВП и НОТ — сведение реестров");
            meta.Cell(3, 1).SetValue("ROWS");
            meta.Cell(3, 2).SetValue(rows.Count);
            var line = 4;
            for (var i = 0; i < rows.Count; i++)
            {
                if (!rows[i].Split) continue;
                meta.Cell(line, 1).SetValue(SummaryMeta.SplitTag);
                meta.Cell(line, 2).SetValue(i + 1);
                meta.Cell(line, 3).SetValue(SummaryMeta.Signature(rows[i], schema));
                line++;
            }
        }

        private static void SetDate(IXLCell cell, DateTime date)
        {
            cell.SetValue(date);
            cell.Style.DateFormat.Format = date.TimeOfDay == TimeSpan.Zero ? "dd.mm.yyyy" : "dd.mm.yyyy hh:mm:ss";
        }

        private static void WriteProtocol(string path, bool complete, int found, int read, int sourceCount,
            IList<SourceRow> rows, IEnumerable<Diagnostic> diagnostics, int previousCount, int first)
        {
            using (var writer = new StreamWriter(path, false, new UTF8Encoding(true)))
            {
                writer.WriteLine(complete ? "Все обнаруженные книги прочитаны. Проверьте замечания." : "НЕПОЛНЫЙ РЕЗУЛЬТАТ. Проверьте замечания.");
                writer.WriteLine($"Книг найдено: {found}; полностью прочитано: {read}; не прочитано полностью: {found - read}.");
                writer.WriteLine($"Исходных строк: {sourceCount}; строк в своде: {rows.Count}.");
                writer.WriteLine("Источник: файл → лист → строка → строка свода");
                for (var i = 0; i < rows.Count; i++)
                {
                    writer.WriteLine($"{rows[i].File}\t{rows[i].Sheet}\t{rows[i].Row}\t{i + first}");
                    foreach (var prior in rows[i].PriorSources)
                        writer.WriteLine($"{prior.File}\t{prior.Sheet}\t{prior.Row}\t{i + first}");
                }
                if (previousCount > 0) writer.WriteLine($"Строк в предыдущем своде: {previousCount}.");
                writer.WriteLine();
                writer.WriteLine("Замечания: файл → лист → строка → ячейка → значение → ФИО → материал → отдел → подсказка");
                foreach (var item in diagnostics)
                    writer.WriteLine(string.Join("\t", new[] { item.File, item.Sheet, item.Row?.ToString(CultureInfo.InvariantCulture),
                        item.Cell, item.OriginalValue, item.Person, item.Material, item.Department, item.Message }.Select(OneLine)));
            }
        }

        private static string OneLine(string value) => value?.Replace("\r", " ").Replace("\n", " ").Replace("\t", " ") ?? "";
    }
}
