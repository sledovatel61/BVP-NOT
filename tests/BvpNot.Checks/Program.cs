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
        try
        {
            HeaderVariations(root);
            IncrementalWeek(root);
            PreambleAndOutput(root);
            SuspectDateTail(root);
            SplitAndBlue(root);
            IncompleteWeek(root);
            EmptyCellAndKey(root);
            ChangedKey(root);
            GranularityChange(root);
            SplitSignatureDepartments(root);
            Console.WriteLine("ALL PASS: synthetic scenarios for БВП and НОТ.");
            return 0;
        }
        finally
        {
            Directory.Delete(root, true);
        }
    }

    private static void HeaderVariations(string root)
    {
        var input = Directory.CreateDirectory(Path.Combine(root, "input")).FullName;
        using (var book = new XLWorkbook())
        {
            var sheet = book.AddWorksheet("Лист с изменённой шапкой");
            sheet.Cell(1, 1).SetValue(XLCellValue.FromObject("Журнал учёта"));
            var headers = new[] { "Учебный МСО", "Дата регистрации", "Номер материала", "Краткая фабула", "Протокол ОМП",
                "Заключение СМЭ (Акт)", "Заключение ДНК", "Учёт ДНК", "Дактоучёт", "Проверка ИЦ по учётам БВП",
                "Дополнительные экспертизы", "Данные, если опознан", "Принятое решение", "Отмены", "Примеч." };
            for (var c = 0; c < headers.Length; c++) sheet.Cell(2, c + 1).SetValue(XLCellValue.FromObject(headers[c]));
            for (var i = 0; i < 8; i++)
            {
                var row = i + 3;
                sheet.Cell(row, 1).SetValue(XLCellValue.FromObject(i + 1));
                if (i < 7) sheet.Cell(row, 2).SetValue(XLCellValue.FromObject(new DateTime(2026, 2, 8 - i)));
                sheet.Cell(row, 3).SetValue(XLCellValue.FromObject($"{i + 1:000}-т"));
                sheet.Cell(row, 4).SetValue(XLCellValue.FromObject("Учебная запись"));
                sheet.Cell(row, 12).SetValue(XLCellValue.FromObject(i == 0 ? "Не опознан" : "Опознан"));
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
    }

    private static void IncrementalWeek(string root)
    {
        var output = Path.Combine(root, "output");
        var first = new MergeService().Merge(RegisterKind.Not, Path.Combine(root, "input"), output);
        Require(first.IsComplete, "First НОТ run is not complete");

        var incremental = Directory.CreateDirectory(Path.Combine(root, "weekly")).FullName;
        using (var book = new XLWorkbook(first.WorkbookPath))
        {
            var sheet = book.Worksheet(1);
            sheet.Rows(4, 9).Delete();
            sheet.Cell("D2").SetValue(XLCellValue.FromObject("Уточнено"));
            sheet.Cell("D3").Clear();
            book.SaveAs(Path.Combine(incremental, "Новая неделя.xlsx"));
        }
        var updated = new MergeService().Merge(RegisterKind.Not, incremental, output, null, first.WorkbookPath);
        Require(updated.IsComplete && updated.SourceRows == 2 && updated.OutputRows == 8, "Weekly update lost or duplicated previous entries");
        using (var book = new XLWorkbook(updated.WorkbookPath))
        {
            var sheet = book.Worksheet(1);
            Require(sheet.Cell("D2").GetString() == "Уточнено" && sheet.Cell("D3").GetString() == "Учебная запись" &&
                sheet.Cell("B9").GetString() == "008-т", "Weekly update did not preserve blank or untouched entries");
        }
        Console.WriteLine("PASS: partial week updates matched record, preserves blanks and untouched records.");
    }

    private static void PreambleAndOutput(string root)
    {
        var input = Path.Combine(root, "input");
        using (var book = new XLWorkbook(Path.Combine(input, "Учебный.xlsx")))
        {
            var sheet = book.Worksheet(1);
            sheet.Row(2).InsertRowsAbove(2);
            sheet.Cell("B2").SetValue(XLCellValue.FromObject("123-до-шапки"));
            sheet.Cell("C2").SetValue(XLCellValue.FromObject("Учебная запись без распознанной шапки"));
            sheet.Cell("B3").SetValue(XLCellValue.FromObject("456-до-шапки"));
            sheet.Cell("E4").Clear();
            sheet.Cell("B5").SetValue(XLCellValue.FromObject("08/02/2026"));
            book.Save();
        }
        var output = Path.Combine(root, "output");
        var result = new MergeService().Merge(RegisterKind.Not, input, output);
        Require(!result.IsComplete && result.OutputRows == 8, "Unclassified rows or missing column must not produce silent success or drop mapped rows");
        Require(result.Diagnostics.Any(d => d.Row == 2 && d.OriginalValue.Contains("123-до-шапки")) &&
            result.Diagnostics.Any(d => d.Row == 3 && d.OriginalValue.Contains("456-до-шапки")), "Rows above the valid header were not traced");
        Require(result.Diagnostics.Any(d => d.Row == 4 && d.Message.Contains("Протокол ОМП")), "Missing header was not reported");
        using (var book = new XLWorkbook(result.WorkbookPath))
            Require(book.Worksheet(1).Cell("C8").GetDateTime() == new DateTime(2026, 2, 8), "Russian slash date not recognized");

        var suspect = Directory.CreateDirectory(Path.Combine(root, "nested")).FullName;
        Directory.CreateDirectory(Path.Combine(suspect, "район"));
        File.Copy(result.WorkbookPath, Path.Combine(suspect, Path.GetFileName(result.WorkbookPath)));
        result = new MergeService().Merge(RegisterKind.Not, suspect, output);
        Require(!result.IsComplete && result.WorkbookPath == null && result.OutputRows == 0, "Prior output was treated as input");
        Require(result.Diagnostics.Any(d => d.Message.Contains("Вложенная папка")), "Subfolder was skipped without warning");
        Console.WriteLine("PASS: pre-header rows traceable, missing column retains records, slash date sorted, generated output and subfolder detected.");
    }

    private static void SuspectDateTail(string root)
    {
        var input = Directory.CreateDirectory(Path.Combine(root, "suspect")).FullName;
        WriteBvpFile(input, "Неделя.xlsx", s =>
        {
            BvpRow(s, 2, "Сидоров Сидор Сидорович", "КРСП-100", new DateTime(2023, 3, 10), new DateTime(2023, 3, 5), "Содержание 100");
            BvpRow(s, 3, "Кузнецов Кузьма Кузьмич", "КРСП-101", new DateTime(2023, 3, 31), new DateTime(2026, 3, 30), "Содержание 101");
        });
        var result = new MergeService().Merge(RegisterKind.Bvp, input, Directory.CreateDirectory(Path.Combine(root, "out-suspect")).FullName);
        Require(result.IsComplete, "Suspect-date run is not complete");
        Require(result.Diagnostics.Any(d => d.Message.Contains("Дата регистрации раньше даты исчезновения")), "Suspect date remark missing");
        using (var book = new XLWorkbook(result.WorkbookPath))
        {
            var sheet = book.Worksheet(1);
            Require(MaterialOf(sheet, 3) == "КРСП-101", "Suspect row is not at the end of the summary");
            Require(RegistrationOf(sheet, 3) == new DateTime(2023, 3, 31), "Registration date of the suspect row changed");
            Require(MaterialOf(sheet, 2) == "КРСП-100", "Normal row was lost");
        }
        Console.WriteLine("PASS: suspicious disappearance date moves the row to the tail with a remark; dates and sorting preserved.");
    }

    private static void SplitAndBlue(string root)
    {
        var out1 = Directory.CreateDirectory(Path.Combine(root, "out-split")).FullName;
        var week1 = Directory.CreateDirectory(Path.Combine(root, "split1")).FullName;
        WriteBvpFile(week1, "Неделя1.xlsx", s =>
            BvpRow(s, 2, "Иванов Иван Иванович, Петров Петр Петрович", "КРСП-200", new DateTime(2023, 4, 10), new DateTime(2023, 4, 1), "Содержание 200"));
        var first = new MergeService().Merge(RegisterKind.Bvp, week1, out1);
        Require(first.IsComplete && first.OutputRows == 2, "Split record did not become two rows");
        using (var book = new XLWorkbook(first.WorkbookPath))
        {
            var sheet = book.Worksheet(1);
            Require(MaterialOf(sheet, 2) == "КРСП-200" && MaterialOf(sheet, 3) == "КРСП-200", "Split rows lost material numbers");
            Require(IsBlueFont(sheet.Cell(2, 9)) && IsBlueFont(sheet.Cell(3, 9)), "Split КРСП is not blue in week 1");
            var meta = book.Worksheet("Метаданные");
            Require(meta.Cell(4, 1).GetString() == "SPLIT" && meta.Cell(5, 1).GetString() == "SPLIT", "Metadata rows do not mark split rows");
        }

        var week2 = Directory.CreateDirectory(Path.Combine(root, "split2")).FullName;
        WriteBvpFile(week2, "Неделя2.xlsx", s =>
            BvpRow(s, 2, "Смирнов Семён Семёнович", "КРСП-201", new DateTime(2023, 4, 17), new DateTime(2023, 4, 10), "Содержание 201"));
        var second = new MergeService().Merge(RegisterKind.Bvp, week2, out1, null, first.WorkbookPath);
        Require(second.IsComplete && second.OutputRows == 3, "Second week lost or duplicated rows");
        using (var book = new XLWorkbook(second.WorkbookPath))
        {
            var sheet = book.Worksheet(1);
            var materials = Enumerable.Range(2, 3).Select(r => MaterialOf(sheet, r)).ToArray();
            Require(materials.Count(m => m == "КРСП-200") == 2 && materials.Contains("КРСП-201"), "Weekly update changed split rows");
            var blueRows = Enumerable.Range(2, 3).Where(r => IsBlueFont(sheet.Cell(r, 9))).ToArray();
            Require(blueRows.Length == 2, "Blue КРСП not preserved after re-reading own summary via metadata rows");
        }
        Console.WriteLine("PASS: two split ФИО keep blue КРСП after the second week through metadata rows.");
    }

    private static void IncompleteWeek(string root)
    {
        var out1 = Directory.CreateDirectory(Path.Combine(root, "out-inc")).FullName;
        var week1 = Directory.CreateDirectory(Path.Combine(root, "inc1")).FullName;
        WriteBvpFile(week1, "Неделя1.xlsx", s =>
            BvpRow(s, 2, "Соколов Семён Семёнович", "КРСП-300", new DateTime(2023, 5, 10), new DateTime(2023, 5, 1), "Содержание 300"));
        var first = new MergeService().Merge(RegisterKind.Bvp, week1, out1);
        Require(first.IsComplete && first.SnapshotPath == null, "Complete run must not produce a snapshot");

        var week2 = Directory.CreateDirectory(Path.Combine(root, "inc2")).FullName;
        WriteBvpFile(week2, "Неделя2.xlsx", s =>
            BvpRow(s, 2, "Фёдоров Фёдор Фёдорович", "КРСП-301", new DateTime(2023, 5, 17), new DateTime(2023, 5, 10), "Содержание 301"));
        Directory.CreateDirectory(Path.Combine(week2, "район"));
        var second = new MergeService().Merge(RegisterKind.Bvp, week2, out1, null, first.WorkbookPath);
        Require(!second.IsComplete, "Run with a subfolder must not be complete");
        Require(second.SnapshotPath != null && File.Exists(second.SnapshotPath), "Unfinished summary snapshot was not saved");
        Require(Path.GetFileName(second.SnapshotPath).IndexOf("НЕПОЛНЫЙ", StringComparison.OrdinalIgnoreCase) >= 0, "Snapshot name does not mark it unfinished");
        using (var book = new XLWorkbook(second.SnapshotPath))
        {
            var sheet = book.Worksheet(1);
            var materials = Enumerable.Range(2, second.OutputRows).Select(r => MaterialOf(sheet, r)).ToArray();
            Require(materials.Contains("КРСП-300") && materials.Contains("КРСП-301"), "Snapshot lost found records or baseline records");
        }
        Require(GeneratedWorkbook.FindLatestUnfinished(out1, RegisterKind.Bvp) == second.SnapshotPath, "Latest unfinished summary not found");

        var week3 = Directory.CreateDirectory(Path.Combine(root, "inc3")).FullName;
        WriteBvpFile(week3, "Неделя3.xlsx", s =>
            BvpRow(s, 2, "Гусев Гаврила Гаврилович", "КРСП-302", new DateTime(2023, 5, 24), new DateTime(2023, 5, 17), "Содержание 302"));
        var third = new MergeService().Merge(RegisterKind.Bvp, week3, out1, null, first.WorkbookPath);
        Require(third.IsComplete && third.OutputRows == 2, "Third run lost old records");
        using (var book = new XLWorkbook(third.WorkbookPath))
        {
            var sheet = book.Worksheet(1);
            Require(MaterialOf(sheet, 2) == "КРСП-300" && MaterialOf(sheet, 3) == "КРСП-302", "Confirmed baseline was not preserved across the incomplete week");
        }
        Require(File.Exists(second.SnapshotPath), "Unfinished snapshot disappeared between runs");
        Console.WriteLine("PASS: three runs with an incomplete week keep found records and the confirmed baseline.");
    }

    private static void EmptyCellAndKey(string root)
    {
        var out1 = Directory.CreateDirectory(Path.Combine(root, "out-empty")).FullName;
        var week1 = Directory.CreateDirectory(Path.Combine(root, "empty1")).FullName;
        WriteBvpFile(week1, "Неделя1.xlsx", s =>
            BvpRow(s, 2, "Ларионов Лаврентий Лаврентьевич", "КРСП-400", new DateTime(2023, 6, 10), new DateTime(2023, 6, 1), "Содержание 400"));
        var first = new MergeService().Merge(RegisterKind.Bvp, week1, out1);
        Require(first.IsComplete, "First empty-cell run is not complete");

        var week2 = Directory.CreateDirectory(Path.Combine(root, "empty2")).FullName;
        WriteBvpFile(week2, "Неделя2.xlsx", s =>
        {
            BvpRow(s, 2, "Ларионов Лаврентий Лаврентьевич", "КРСП-400", new DateTime(2023, 6, 10), new DateTime(2023, 6, 1), null);
            s.Cell(2, 12).SetValue(XLCellValue.FromObject("Обстоятельства 400"));
            BvpRow(s, 3, "Ларионов Лаврентий Лаврентьевич", "", new DateTime(2023, 6, 10), new DateTime(2023, 6, 1), "Содержание без номера");
        });
        var second = new MergeService().Merge(RegisterKind.Bvp, week2, out1, null, first.WorkbookPath);
        Require(!second.IsComplete, "Empty key must block automatic confirmation");
        Require(second.OutputRows == 2, "Empty key did not keep both versions");
        using (var book = new XLWorkbook(second.WorkbookPath))
        {
            var sheet = book.Worksheet(1);
            Require(sheet.Cell(2, 11).GetString() == "Содержание 400", "Empty incoming cell overwrote the prior value");
            Require(sheet.Cell(2, 12).GetString() == "Обстоятельства 400", "Updated cell was not applied");
            Require(sheet.Cell(3, 9).GetString() == "", "Empty-key version lost its empty material cell");
        }
        Require(second.Diagnostics.Any(d => d.Message.Contains("Не хватает данных")) ||
            second.Diagnostics.Any(d => d.Message.Contains("Кандидат ручной сверки")), "Empty key has no candidate diagnostic");
        Console.WriteLine("PASS: empty non-key cell keeps the prior value; empty key keeps both versions with a diagnostic.");
    }

    private static void ChangedKey(string root)
    {
        var out1 = Directory.CreateDirectory(Path.Combine(root, "out-key")).FullName;
        var week1 = Directory.CreateDirectory(Path.Combine(root, "key1")).FullName;
        WriteBvpFile(week1, "Неделя1.xlsx", s =>
            BvpRow(s, 2, "Медведев Матвей Матвеевич", "КРСП-500", new DateTime(2023, 7, 10), new DateTime(2023, 7, 1), "Содержание 500"));
        var first = new MergeService().Merge(RegisterKind.Bvp, week1, out1);

        var week2 = Directory.CreateDirectory(Path.Combine(root, "key2")).FullName;
        WriteBvpFile(week2, "Неделя2.xlsx", s =>
            BvpRow(s, 2, "Медведев Матвей Матвеевич", "КРСП-501", new DateTime(2023, 7, 10), new DateTime(2023, 7, 1), "Содержание 501"));
        var second = new MergeService().Merge(RegisterKind.Bvp, week2, out1, null, first.WorkbookPath);
        Require(!second.IsComplete, "Changed key must block automatic confirmation");
        Require(second.OutputRows == 2, "Changed key did not keep both versions");
        using (var book = new XLWorkbook(second.WorkbookPath))
        {
            var sheet = book.Worksheet(1);
            var materials = Enumerable.Range(2, 2).Select(r => MaterialOf(sheet, r)).ToArray();
            Require(materials.Contains("КРСП-500") && materials.Contains("КРСП-501"), "Both versions of the changed key were not kept");
        }
        Require(second.Diagnostics.Any(d => d.Message.Contains("Кандидат ручной сверки") && d.Message.Contains("номер материала")),
            "Changed key has no candidate diagnostic");
        Console.WriteLine("PASS: changed key keeps both versions with a candidate diagnostic for manual review.");
    }

    private static void GranularityChange(string root)
    {
        var out1 = Directory.CreateDirectory(Path.Combine(root, "out-gran")).FullName;
        var week1 = Directory.CreateDirectory(Path.Combine(root, "gran1")).FullName;
        WriteBvpFile(week1, "Неделя1.xlsx", s =>
            BvpRow(s, 2, "Новиков Назар Назарович", "КРСП-600", new DateTime(2023, 8, 10), new DateTime(2023, 8, 1), "Содержание 600"));
        var first = new MergeService().Merge(RegisterKind.Bvp, week1, out1);

        var week2 = Directory.CreateDirectory(Path.Combine(root, "gran2")).FullName;
        WriteBvpFile(week2, "Неделя2.xlsx", s =>
            BvpRow(s, 2, "Новиков Назар Назарович и Пётр Петрович Петров", "КРСП-600", new DateTime(2023, 8, 10), new DateTime(2023, 8, 1), "Содержание 600"));
        var second = new MergeService().Merge(RegisterKind.Bvp, week2, out1, null, first.WorkbookPath);
        Require(!second.IsComplete, "Granularity change must block automatic confirmation");
        Require(second.OutputRows == 3, "Granularity change did not keep both versions");
        using (var book = new XLWorkbook(second.WorkbookPath))
        {
            var sheet = book.Worksheet(1);
            var materials = Enumerable.Range(2, 3).Select(r => MaterialOf(sheet, r)).ToArray();
            Require(materials.All(m => m == "КРСП-600"), "Granularity change lost material numbers");
        }
        Require(second.Diagnostics.Any(d => d.Message.Contains("детализ")), "Granularity change has no diagnostic");
        Console.WriteLine("PASS: ФИО granularity change keeps both versions with a diagnostic.");
    }

    private static void SplitSignatureDepartments(string root)
    {
        var out1 = Directory.CreateDirectory(Path.Combine(root, "out-sig")).FullName;
        var week1 = Directory.CreateDirectory(Path.Combine(root, "sig1")).FullName;
        WriteBvpFile(week1, "Неделя1.xlsx", s =>
        {
            BvpRow(s, 2, "Иванов Иван Иванович, Петров Петр Петрович", "КРСП-700", new DateTime(2023, 8, 10), new DateTime(2023, 8, 1), "Содержание 700", "Следственный отдел А");
            BvpRow(s, 3, "Иванов Иван Иванович, Петров Петр Петрович", "КРСП-700", new DateTime(2023, 8, 10), new DateTime(2023, 8, 1), "Содержание 700", "Следственный отдел Б");
        });
        var first = new MergeService().Merge(RegisterKind.Bvp, week1, out1);
        Require(first.IsComplete && first.OutputRows == 4, "Split rows with the same key from different departments were not kept");

        // Симуляция ручной сортировки: строки свода переставлены в обратном порядке.
        var sortedFolder = Directory.CreateDirectory(Path.Combine(root, "sorted")).FullName;
        using (var book = new XLWorkbook(first.WorkbookPath))
        {
            var sheet = book.Worksheet(1);
            var rows = Enumerable.Range(2, 4).Select(r => Enumerable.Range(1, 44).Select(c => CellValue(sheet.Cell(r, c))).ToArray()).ToArray();
            for (var i = 0; i < 4; i++)
                for (var c = 1; c <= 44; c++)
                {
                    var value = rows[3 - i][c - 1];
                    if (value != null) sheet.Cell(2 + i, c).SetValue(XLCellValue.FromObject(value));
                }
            book.SaveAs(Path.Combine(sortedFolder, "Отсортированный.xlsx"));
        }

        var week2 = Directory.CreateDirectory(Path.Combine(root, "sig2")).FullName;
        WriteBvpFile(week2, "Неделя2.xlsx", s =>
            BvpRow(s, 2, "Смирнов Семён Семёнович", "КРСП-702", new DateTime(2023, 8, 17), new DateTime(2023, 8, 10), "Содержание 702"));
        var second = new MergeService().Merge(RegisterKind.Bvp, week2, out1, null, Path.Combine(sortedFolder, "Отсортированный.xlsx"));
        Require(second.IsComplete && second.OutputRows == 5, "Sorted baseline lost or duplicated rows");
        using (var book = new XLWorkbook(second.WorkbookPath))
        {
            var sheet = book.Worksheet(1);
            var blue = Enumerable.Range(2, 5).Where(r => IsBlueFont(sheet.Cell(r, 9)))
                .Select(r => new { Material = MaterialOf(sheet, r), Department = sheet.Cell(r, 44).GetString() }).ToArray();
            Require(blue.Length == 4, "Blue КРСП not restored for all split rows after sorting");
            Require(blue.All(b => b.Material == "КРСП-700"), "Blue landed on the wrong material");
            Require(blue.GroupBy(b => b.Department).Select(g => g.Key).OrderBy(x => x)
                .SequenceEqual(new[] { "Следственный отдел А", "Следственный отдел Б" }), "Blue landed on rows of the wrong department after sorting");
        }
        Console.WriteLine("PASS: split blue КРСП follows row identity (department) after manual sorting.");
    }

    private static object CellValue(IXLCell cell)
    {
        if (cell.IsEmpty()) return null;
        if (cell.DataType == XLDataType.DateTime) return cell.GetDateTime();
        if (cell.DataType == XLDataType.Number) return cell.GetDouble();
        return cell.GetString();
    }

    private static string WriteBvpFile(string folder, string name, Action<IXLWorksheet> fill)
    {
        var path = Path.Combine(folder, name);
        using (var book = new XLWorkbook())
        {
            var sheet = book.AddWorksheet("Сведения о без вести пропавших");
            for (var c = 0; c < RegisterSchema.Bvp.Length; c++)
                sheet.Cell(1, c + 1).SetValue(XLCellValue.FromObject(RegisterSchema.Bvp[c]));
            fill(sheet);
            book.SaveAs(path);
        }
        return path;
    }

    private static void BvpRow(IXLWorksheet sheet, int row, string person, string krsp, DateTime registration,
        DateTime disappearance, string content, string department = "Следственный отдел")
    {
        Set(sheet, row, 1, person);
        Set(sheet, row, 2, new DateTime(1990, 1, 1));
        Set(sheet, row, 3, "г. Ростов");
        Set(sheet, row, 4, "мужской");
        Set(sheet, row, 5, "совершеннолетний");
        Set(sheet, row, 6, "30 лет");
        Set(sheet, row, 7, disappearance);
        Set(sheet, row, 8, "впервые");
        Set(sheet, row, 9, krsp);
        Set(sheet, row, 10, registration);
        Set(sheet, row, 11, content);
        Set(sheet, row, 12, "Обстоятельства");
        Set(sheet, row, 18, "обычный");
        Set(sheet, row, 19, "не установлено местонахождение");
        Set(sheet, row, 44, department);
    }

    private static void Set(IXLWorksheet sheet, int row, int column, object value)
    {
        if (value == null) return;
        if (value is string text && text == "") return;
        sheet.Cell(row, column).SetValue(XLCellValue.FromObject(value));
    }

    private static string MaterialOf(IXLWorksheet sheet, int row) => sheet.Cell(row, 9).GetString();

    private static DateTime RegistrationOf(IXLWorksheet sheet, int row) => sheet.Cell(row, 10).GetDateTime();

    private static bool IsBlueFont(IXLCell cell) => cell.Style.Font.FontColor.Equals(XLColor.Blue);

    private static void Require(bool condition, string message)
    {
        if (!condition) throw new InvalidOperationException(message);
    }
}
