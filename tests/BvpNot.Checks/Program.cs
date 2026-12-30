using System;
using System.IO;
using System.Linq;
using BvpNot.Core;
using ClosedXML.Excel;

internal static class Program
{
    private static int Main(string[] args)
    {
        if (args.Length >= 3)
        {
            var kind = (RegisterKind)Enum.Parse(typeof(RegisterKind), args[0], true);
            var result = new MergeService().Merge(kind, args[1], args[2], args.Length >= 4 ? args[3] : null,
                args.Length >= 5 ? args[4] : null);
            Console.WriteLine($"complete={result.IsComplete}; files={result.FilesRead}/{result.FilesFound}; source={result.SourceRows}; output={result.OutputRows}; diagnostics={result.Diagnostics.Count}");
            Console.WriteLine(result.WorkbookPath);
            Console.WriteLine(result.ProtocolPath);
            foreach (var group in result.Diagnostics.GroupBy(d => d.Message).OrderByDescending(g => g.Count()))
                Console.WriteLine($"{group.Count()}: {group.Key}");
            return result.IsComplete ? 0 : 1;
        }

        var root = Path.Combine(Path.GetTempPath(), "bvp-not-check-" + Guid.NewGuid().ToString("N"));
        var input = Directory.CreateDirectory(Path.Combine(root, "input")).FullName;
        try
        {
            using (var book = new XLWorkbook())
            {
                var sheet = book.AddWorksheet("Лист с изменённой шапкой");
                sheet.Cell(1, 1).SetValue("Журнал учёта");
                var headers = new[] { "Учебный МСО", "Дата регистрации", "Номер материала", "Краткая фабула", "Протокол ОМП",
                    "Заключение СМЭ (Акт)", "Заключение ДНК", "Учёт ДНК", "Дактоучёт", "Проверка ИЦ по учётам БВП",
                    "Дополнительные экспертизы", "Данные, если опознан", "Принятое решение", "Отмены", "Примеч." };
                for (var c = 0; c < headers.Length; c++) sheet.Cell(2, c + 1).SetValue(headers[c]);
                for (var i = 0; i < 8; i++)
                {
                    var row = i + 3;
                    sheet.Cell(row, 1).SetValue(i + 1);
                    if (i < 7) sheet.Cell(row, 2).SetValue(new DateTime(2026, 2, 8 - i));
                    sheet.Cell(row, 3).SetValue($"{i + 1:000}-т");
                    sheet.Cell(row, 4).SetValue("Учебная запись");
                    sheet.Cell(row, 12).SetValue(i == 0 ? "Не опознан" : "Опознан");
                }
                sheet.Row(5).Hide();
                book.SaveAs(Path.Combine(input, "Учебный.xlsx"));
            }

            var result = new MergeService().Merge(RegisterKind.Not, input, Path.Combine(root, "output"));
            Require(result.IsComplete && result.FilesRead == 1, "Book was not read in full");
            Require(result.SourceRows == 8 && result.OutputRows == 8, "A row was lost or duplicated");
            Require(result.Diagnostics.Any(d => d.Cell == "B10"), "Missing registration date has the wrong source address");
            using (var book = new XLWorkbook(result.WorkbookPath))
            {
                var sheet = book.Worksheet(1);
                var ids = Enumerable.Range(2, 8).Select(r => sheet.Cell(r, 2).GetString()).ToArray();
                Require(ids.SequenceEqual(new[] { "007-т", "006-т", "005-т", "004-т", "003-т", "002-т", "001-т", "008-т" }), "Unexpected order or changed identifiers");
                Require(sheet.Cell("A2").GetString() == "Учебный МСО", "Department in the alternate header was lost");
                Require(sheet.Cell("L8").Style.Fill.BackgroundColor != sheet.Cell("L7").Style.Fill.BackgroundColor, "Negative identification not highlighted");
            }
            var links = File.ReadAllLines(result.ProtocolPath).Count(line => line.StartsWith("Учебный.xlsx\tЛист с изменённой шапкой\t") && line.Split('\t').Length == 4);
            Require(links == 8, "Protocol does not trace every row");
            Console.WriteLine("PASS: eight rows reassembled; one hidden and one undated; dates, identifiers, department, color and trace verified.");

            var incremental = Directory.CreateDirectory(Path.Combine(root, "weekly")).FullName;
            using (var book = new XLWorkbook(result.WorkbookPath))
            {
                var sheet = book.Worksheet(1);
                sheet.Rows(4, 9).Delete();
                sheet.Cell("D2").SetValue("Уточнено");
                sheet.Cell("D3").Clear();
                book.SaveAs(Path.Combine(incremental, "Новая неделя.xlsx"));
            }
            var updated = new MergeService().Merge(RegisterKind.Not, incremental, Path.Combine(root, "output"), null, result.WorkbookPath);
            Require(updated.IsComplete && updated.SourceRows == 2 && updated.OutputRows == 8, "Weekly update lost or duplicated previous entries");
            using (var book = new XLWorkbook(updated.WorkbookPath))
            {
                var sheet = book.Worksheet(1);
                Require(sheet.Cell("D2").GetString() == "Уточнено" && sheet.Cell("D3").GetString() == "Учебная запись" &&
                    sheet.Cell("B9").GetString() == "008-т", "Weekly update did not preserve blank or untouched entries");
            }
            Console.WriteLine("PASS: partial week updates matched record, preserves blanks and untouched records.");

            using (var book = new XLWorkbook(Path.Combine(input, "Учебный.xlsx")))
            {
                var sheet = book.Worksheet(1);
                sheet.Row(2).InsertRowsAbove(2);
                sheet.Cell("B2").SetValue("123-до-шапки");
                sheet.Cell("C2").SetValue("Учебная запись без распознанной шапки");
                sheet.Cell("B3").SetValue("456-до-шапки");
                sheet.Cell("E4").Clear();
                sheet.Cell("B5").SetValue("08/02/2026");
                book.Save();
            }
            result = new MergeService().Merge(RegisterKind.Not, input, Path.Combine(root, "output"));
            Require(!result.IsComplete && result.OutputRows == 8, "Unclassified rows or missing column must not produce silent success or drop mapped rows");
            Require(result.Diagnostics.Any(d => d.Row == 2 && d.OriginalValue.Contains("123-до-шапки")) &&
                result.Diagnostics.Any(d => d.Row == 3 && d.OriginalValue.Contains("456-до-шапки")), "Rows above the valid header were not traced");
            Require(result.Diagnostics.Any(d => d.Row == 4 && d.Message.Contains("Протокол ОМП")), "Missing header was not reported");
            using (var book = new XLWorkbook(result.WorkbookPath))
                Require(book.Worksheet(1).Cell("C8").GetDateTime() == new DateTime(2026, 2, 8), "Russian slash date not recognized");

            var suspect = Directory.CreateDirectory(Path.Combine(root, "nested"));
            Directory.CreateDirectory(Path.Combine(suspect.FullName, "район"));
            File.Copy(result.WorkbookPath, Path.Combine(suspect.FullName, Path.GetFileName(result.WorkbookPath)));
            result = new MergeService().Merge(RegisterKind.Not, suspect.FullName, Path.Combine(root, "output"));
            Require(!result.IsComplete && result.WorkbookPath == null && result.OutputRows == 0, "Prior output was treated as input");
            Require(result.Diagnostics.Any(d => d.Message.Contains("Вложенная папка")), "Subfolder was skipped without warning");
            Console.WriteLine("PASS: pre-header rows traceable, missing column retains records, slash date sorted, generated output and subfolder detected.");
            return 0;
        }
        finally
        {
            Directory.Delete(root, true);
        }
    }

    private static void Require(bool condition, string message)
    {
        if (!condition) throw new InvalidOperationException(message);
    }
}
