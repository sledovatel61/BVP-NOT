using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ExcelDataReader;

namespace BvpNot.Core
{
    internal sealed class SourceRow
    {
        internal string File;
        internal string Sheet;
        internal int Row;
        internal int[] Columns;
        internal object[] Values;
        internal Dictionary<int, CellError> Errors = new Dictionary<int, CellError>();
        internal DateTime? Date;
        internal bool DateSuspect;
        internal bool Split;
        internal bool Previous;
        internal List<SourceRow> PriorSources = new List<SourceRow>();
        internal HashSet<int> RedColumns = new HashSet<int>();
    }

    internal static class SourceReader
    {
        private static readonly HashSet<string> ReferenceSheets = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "Списки", "Характеристика личности", "Обстоятельства и проц решение", "Статья УК РФ",
            "Результат и способ розыска", "Принятые меры к розыску", "Профилактика"
        };

        internal static bool Read(string path, RegisterSchema schema, List<SourceRow> output, List<Diagnostic> diagnostics)
        {
            var file = Path.GetFileName(path);
            var found = false;
            var complete = true;
            var metadataSplits = new List<SplitMarker>();
            string firstSheetName = null;
            var rowsInFirstSheet = 0;
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
            using (var reader = ExcelReaderFactory.CreateReader(stream))
            {
                do
                {
                    var reference = schema.Kind == RegisterKind.Bvp && reader.VisibleState != "visible" && ReferenceSheets.Contains(reader.Name);
                    int[] mapping = null;
                    var pending = new List<Diagnostic>();
                    string department = null;
                    var firstBodyRow = false;
                    var sheetHasValues = false;
                    var metadata = false;
                    var sheet = reader.Name;
                    var row = 0;
                    while (reader.Read())
                    {
                        row++;
                        var physical = new object[reader.FieldCount];
                        var errors = new Dictionary<int, CellError>();
                        for (var column = 0; column < physical.Length; column++)
                        {
                            physical[column] = reader.GetValue(column);
                            var error = reader.GetCellError(column);
                            if (error.HasValue) errors.Add(column, error.Value);
                        }
                        if (!physical.Any(RegisterSchema.HasValue) && errors.Count == 0) continue;
                        sheetHasValues = true;

                        // Строки метаданных собственного свода: маркер в начале специального листа,
                        // затем все строки этого листа — не источник данных.
                        if (metadata)
                        {
                            ParseMetadata(physical, metadataSplits);
                            continue;
                        }
                        if (IsMetadataSheet(sheet) && IsMetadataMarker(physical))
                        {
                            metadata = true;
                            ParseMetadata(physical, metadataSplits);
                            continue;
                        }

                        if (schema.TryMap(physical, out var columns, out var headerDepartment, out var ambiguous))
                        {
                            if (ambiguous)
                            {
                                diagnostics.Add(Problem(file, sheet, row, "Проверьте шапку: есть повторяющиеся или отсутствующие графы."));
                                complete = false;
                                mapping = null;
                                continue;
                            }
                            found = true;
                            mapping = columns;
                            if (HasMissingRequiredColumns(schema, columns, headerDepartment))
                            {
                                diagnostics.Add(Problem(file, sheet, row, "В шапке не хватает граф: " + string.Join(", ",
                                    schema.Headers.Where((name, index) => columns[index] < 0 &&
                                        !(schema.Kind == RegisterKind.Not && (index == 13 || index == 0 && headerDepartment != null)))) +
                                    ". Строки сохранены по распознанным графам."));
                                complete = false;
                            }
                            department = headerDepartment;
                            firstBodyRow = true;
                            continue;
                        }

                        if (mapping == null)
                        {
                            if (errors.Count != 0 || !IsKnownPreamble(physical, schema, row))
                                pending.Add(new Diagnostic(file, sheet, row, null,
                                    string.Join(" | ", physical.Select((value, index) => errors.TryGetValue(index, out var error)
                                        ? RowRules.ColumnName(index) + ": " + error
                                        : RegisterSchema.HasValue(value) ? RowRules.ColumnName(index) + ": " + RegisterSchema.Text(value) : null).Where(value => value != null)),
                                    null, null, null, "Строка вне распознанной таблицы. Проверьте, не содержит ли она сообщение."));
                            continue;
                        }
                        if (errors.Count == 0 && ((firstBodyRow && IsNumbering(physical, mapping, schema)) ||
                            schema.Kind == RegisterKind.Bvp && IsRemarkInstruction(physical, mapping)))
                        {
                            firstBodyRow = false;
                            continue;
                        }
                        firstBodyRow = false;

                        if (firstSheetName == null) firstSheetName = sheet;
                        var entry = new SourceRow { File = file, Sheet = sheet, Row = row, Columns = mapping,
                            Values = new object[schema.Headers.Length] };
                        for (var target = 0; target < mapping.Length; target++)
                        {
                            var source = mapping[target];
                            if (source < 0 || source >= physical.Length) continue;
                            entry.Values[target] = physical[source];
                            if (errors.TryGetValue(source, out var error)) entry.Errors.Add(target, error);
                        }
                        if (department != null) entry.Values[0] = department;
                        foreach (var column in Enumerable.Range(0, physical.Length).Where(c => !mapping.Contains(c) &&
                            (RegisterSchema.HasValue(physical[c]) || errors.ContainsKey(c)) &&
                            !(department != null && c == 0 && IsOrdinal(physical[0]) && !errors.ContainsKey(0))))
                        {
                            diagnostics.Add(new Diagnostic(file, sheet, row, RowRules.ColumnName(column) + row,
                                errors.TryGetValue(column, out var error) ? error.ToString() : RegisterSchema.Text(physical[column]),
                                schema.Kind == RegisterKind.Bvp ? RowRules.Text(entry, 0) : null, RowRules.Text(entry, schema.MaterialColumn),
                                RowRules.Text(entry, schema.Kind == RegisterKind.Bvp ? 43 : 0),
                                "Значение вне известных граф сохранено в протоколе. Проверьте, куда его перенести."));
                        }
                        if (firstSheetName != null && string.Equals(sheet, firstSheetName, StringComparison.Ordinal)) rowsInFirstSheet++;
                        output.Add(entry);
                    }

                    if (pending.Count > 0 && !(reference && mapping == null))
                    {
                        diagnostics.AddRange(pending);
                        complete = false;
                    }
                    if (sheetHasValues && mapping == null && !reference && !metadata)
                    {
                        diagnostics.Add(Problem(file, sheet, null, "На непустом листе не удалось распознать таблицу сообщений."));
                        complete = false;
                    }
                } while (reader.NextResult());
            }

            if (metadataSplits.Count > 0) ApplyMetadataSplits(output, rowsInFirstSheet, schema, metadataSplits);

            if (!found && complete) diagnostics.Add(Problem(file, null, null, "Не найдена таблица сообщений."));
            return found && complete;
        }

        // Лист «Метаданные» собственного свода: первая ячейка первой строки — маркер GENERATOR.
        // Разделённые записи отмечены строками SPLIT с порядковым номером и сигнатурой строки.
        // Цвета шаблона не читаются: статус разделения берётся только из метаданных.
        private static bool IsMetadataSheet(string sheet) =>
            string.Equals(sheet, SummaryMeta.SheetName, StringComparison.OrdinalIgnoreCase);

        private static bool IsMetadataMarker(object[] row)
        {
            foreach (var value in row)
                if (RegisterSchema.HasValue(value)) return string.Equals(RegisterSchema.Text(value), SummaryMeta.Generator, StringComparison.Ordinal);
            return false;
        }

        private static void ParseMetadata(object[] row, List<SplitMarker> splits)
        {
            var tag = RegisterSchema.Text(row.Length > 0 ? row[0] : null);
            if (!string.Equals(tag, SummaryMeta.SplitTag, StringComparison.Ordinal)) return;
            int ordinal;
            if (row.Length > 1 && int.TryParse(RegisterSchema.Text(row[1]), out ordinal) && ordinal > 0)
                splits.Add(new SplitMarker { Ordinal = ordinal, Signature = row.Length > 2 ? RegisterSchema.Text(row[2]) : null });
        }

        private static void ApplyMetadataSplits(List<SourceRow> output, int rowsInFirstSheet, RegisterSchema schema, List<SplitMarker> splits)
        {
            var candidates = output.Take(rowsInFirstSheet).ToList();
            foreach (var marker in splits)
            {
                if (marker.Signature != null)
                {
                    // Идентичность строки: ручная сортировка в Excel не ставит синий цвет на чужую строку.
                    var match = candidates.FirstOrDefault(row => SummaryMeta.Signature(row, schema) == marker.Signature);
                    if (match != null) match.Split = true;
                    continue;
                }
                if (marker.Ordinal <= rowsInFirstSheet) output[marker.Ordinal - 1].Split = true;
            }
        }

        private sealed class SplitMarker
        {
            public int Ordinal;
            public string Signature;
        }

        private static bool HasMissingRequiredColumns(RegisterSchema schema, int[] columns, string department)
        {
            for (var index = 0; index < columns.Length; index++)
            {
                if (columns[index] >= 0) continue;
                if (schema.Kind == RegisterKind.Not && (index == 13 || (index == 0 && department != null))) continue;
                return true;
            }
            return false;
        }

        private static bool IsNumbering(object[] row, int[] columns, RegisterSchema schema) => columns.All(c => c >= 0) &&
            row.Count(RegisterSchema.HasValue) == columns.Length && columns
                .Select((source, target) => source < row.Length && RegisterSchema.Text(row[source]) == (target + 1).ToString()).All(matches => matches) ||
            schema.Kind == RegisterKind.Bvp && columns[43] >= 0 && HasOnlyValueIn(row, columns[43]) && RegisterSchema.Text(row[columns[43]]) == "44";

        private static bool IsKnownPreamble(object[] row, RegisterSchema schema, int number)
        {
            var texts = row.Where(RegisterSchema.HasValue).Select(RegisterSchema.Text).ToArray();
            if (schema.Kind == RegisterKind.Not)
                return number == 1 && texts.Length <= 2 && texts.Any(value => value.StartsWith("Журнал уч", StringComparison.OrdinalIgnoreCase));
            if (number == 1) return texts.All(value => value.StartsWith("СВЕДЕНИЯ О БЕЗ ВЕСТИ ПРОПАВШИХ ЛИЦАХ", StringComparison.OrdinalIgnoreCase));
            if (number == 2) return texts.Length <= 5 && texts.Any(value => value.Equals("СЛЕДСТВЕННОЕ УПРАВЛЕНИЕ", StringComparison.OrdinalIgnoreCase)) &&
                (texts.Any(value => value.Equals("ОТЧЕТНЫЙ ПЕРИОД", StringComparison.OrdinalIgnoreCase)) ||
                 texts.Length == 3 && texts.Any(value => value.StartsWith("январь-", StringComparison.OrdinalIgnoreCase)));
            return number == 3 && texts.Length <= 5 && texts.Contains("Характеристика личности без вести пропавшего");
        }

        private static bool IsRemarkInstruction(object[] row, int[] columns) => HasOnlyValueIn(row, columns[43]) &&
            string.Equals(RegisterSchema.Text(row[columns[43]]), "ПИШЕМ НАЗВАНИЕ СО, МСО", StringComparison.OrdinalIgnoreCase);

        private static bool HasOnlyValueIn(object[] row, int column) => column >= 0 && column < row.Length &&
            RegisterSchema.HasValue(row[column]) && !row.Where((value, index) => index != column).Any(RegisterSchema.HasValue);

        private static bool IsOrdinal(object value) => int.TryParse(RegisterSchema.Text(value), out var number) && number > 0;

        internal static Diagnostic Problem(string file, string sheet, int? row, string message) =>
            new Diagnostic(file, sheet, row, null, null, null, null, null, message);
    }
}
