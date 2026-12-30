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
        internal bool Split;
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
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
            using (var reader = ExcelReaderFactory.CreateReader(stream))
            {
                do
                {
                    if (schema.Kind == RegisterKind.Bvp && reader.VisibleState != "visible" && ReferenceSheets.Contains(reader.Name)) continue;
                    int[] mapping = null;
                    string department = null;
                    var firstBodyRow = false;
                    var sheetHasValues = false;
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

                        if (schema.TryMap(physical, out var columns, out var headerDepartment, out var ambiguous))
                        {
                            if (ambiguous || HasMissingRequiredColumns(schema, columns, headerDepartment))
                            {
                                diagnostics.Add(Problem(file, sheet, row, "Проверьте шапку: есть повторяющиеся или отсутствующие графы."));
                                complete = false;
                                mapping = null;
                                continue;
                            }
                            found = true;
                            mapping = columns;
                            department = headerDepartment;
                            firstBodyRow = true;
                            continue;
                        }

                        if (mapping == null) continue;
                        if (schema.Kind == RegisterKind.Bvp && errors.Count == 0 &&
                            ((firstBodyRow && IsNumbering(physical, mapping)) || IsRemarkInstruction(physical, mapping)))
                        {
                            firstBodyRow = false;
                            continue;
                        }
                        firstBodyRow = false;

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
                        output.Add(entry);
                    }

                    if (sheetHasValues && mapping == null)
                    {
                        diagnostics.Add(Problem(file, sheet, null, "На непустом листе не удалось распознать таблицу сообщений."));
                        complete = false;
                    }
                } while (reader.NextResult());
            }

            if (!found && complete) diagnostics.Add(Problem(file, null, null, "Не найдена таблица сообщений."));
            return found && complete;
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

        private static bool IsNumbering(object[] row, int[] columns) => columns
            .Select((source, target) => source < row.Length && RegisterSchema.Text(row[source]) == (target + 1).ToString())
            .All(matches => matches) || (HasOnlyValueIn(row, columns[43]) && RegisterSchema.Text(row[columns[43]]) == "44");

        private static bool IsRemarkInstruction(object[] row, int[] columns) => HasOnlyValueIn(row, columns[43]) &&
            string.Equals(RegisterSchema.Text(row[columns[43]]), "ПИШЕМ НАЗВАНИЕ СО, МСО", StringComparison.OrdinalIgnoreCase);

        private static bool HasOnlyValueIn(object[] row, int column) => column < row.Length &&
            RegisterSchema.HasValue(row[column]) && !row.Where((value, index) => index != column).Any(RegisterSchema.HasValue);

        private static bool IsOrdinal(object value) => int.TryParse(RegisterSchema.Text(value), out var number) && number > 0;

        internal static Diagnostic Problem(string file, string sheet, int? row, string message) =>
            new Diagnostic(file, sheet, row, null, null, null, null, null, message);
    }
}
