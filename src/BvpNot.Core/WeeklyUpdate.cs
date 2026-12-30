using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace BvpNot.Core
{
    internal static class WeeklyUpdate
    {
        private static readonly HashSet<int> FixedBvpColumns = new HashSet<int>(Enumerable.Range(0, 11)
            .Concat(new[] { 12, 14, 16, 19, 20, 21 }));

        internal static List<SourceRow> Combine(List<SourceRow> previous, List<SourceRow> weekly, RegisterSchema schema,
            List<Diagnostic> diagnostics, out bool conflicts)
        {
            conflicts = false;
            var output = new List<SourceRow>(previous);
            var baseline = previous.GroupBy(row => Key(row, schema) ?? "").ToDictionary(g => g.Key, g => g.ToList());
            foreach (var group in weekly.GroupBy(row => Key(row, schema) ?? ""))
            {
                if (group.Key == "")
                {
                    foreach (var row in group)
                        RowRules.Add(row, schema, schema.MaterialColumn, "Не хватает данных для сопоставления с прошлым сводом. Строка добавлена отдельно.", diagnostics, false);
                    output.AddRange(group);
                    continue;
                }
                if (group.Skip(1).Any() || baseline.TryGetValue(group.Key, out var old) && old.Count != 1)
                {
                    conflicts = true;
                    foreach (var row in group)
                        RowRules.Add(row, schema, schema.MaterialColumn, "Ключ повторяется. Все строки сохранены, автоматическое обновление остановлено для этого ключа.", diagnostics, false);
                    output.AddRange(group);
                    continue;
                }
                var incoming = group.Single();
                if (!baseline.TryGetValue(group.Key, out old))
                {
                    output.Add(incoming);
                    continue;
                }
                var prior = old[0];
                var updated = new SourceRow { File = incoming.File, Sheet = incoming.Sheet, Row = incoming.Row, Columns = incoming.Columns,
                    Values = (object[])incoming.Values.Clone(), Errors = incoming.Errors, Split = prior.Split || incoming.Split };
                updated.PriorSources.Add(prior);
                for (var column = 0; column < schema.Headers.Length; column++)
                {
                    if (incoming.Errors.ContainsKey(column) || !RegisterSchema.HasValue(incoming.Values[column]))
                    {
                        updated.Values[column] = prior.Values[column];
                        if (incoming.Errors.ContainsKey(column) && RegisterSchema.HasValue(prior.Values[column]))
                            RowRules.Add(incoming, schema, column, "Ошибка в новой ячейке. Прежнее значение сохранено.", diagnostics, false);
                        continue;
                    }
                    if (Equal(incoming.Values[column], prior.Values[column])) continue;
                    if (schema.Kind == RegisterKind.Bvp && FixedBvpColumns.Contains(column) && RegisterSchema.HasValue(prior.Values[column]))
                    {
                        conflicts = true;
                        updated.Values[column] = prior.Values[column];
                        RowRules.Add(incoming, schema, column, $"Конфликт неизменяемой графы {column + 1}. Сохранено прежнее значение: «{RowRules.Text(prior, column)}». Проверьте обе редакции.", diagnostics, false);
                    }
                    else RowRules.Add(incoming, schema, column, $"Обновлена графа {column + 1}. Прежнее значение: «{RowRules.Text(prior, column)}».", diagnostics, false);
                }
                updated.Errors = incoming.Errors.Where(item => !RegisterSchema.HasValue(prior.Values[item.Key]))
                    .ToDictionary(item => item.Key, item => item.Value);
                output[output.IndexOf(prior)] = updated;
            }
            return output;
        }

        private static bool Equal(object left, object right)
        {
            if (left is DateTime || right is DateTime) return RowRules.ParseDate(left) == RowRules.ParseDate(right);
            return Normalize(left) == Normalize(right);
        }

        private static string Key(SourceRow row, RegisterSchema schema)
        {
            var date = RowRules.ParseDate(row.Values[schema.DateColumn]);
            var bvp = schema.Kind == RegisterKind.Bvp;
            var department = Normalize(row.Values[bvp ? 43 : 0]);
            if (bvp && department.Contains(";")) department = department.Split(';')[0].Trim();
            var person = bvp ? Normalize(row.Values[0]) : "";
            var number = Regex.Replace(Normalize(row.Values[schema.MaterialColumn]), @"\s+", "");
            if (!date.HasValue || number == "" || department == "" || bvp && (person == "" || !RegisterSchema.IsDepartment(department))) return null;
            return string.Join("\u001f", department, number, date.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture), person);
        }

        private static string Normalize(object value) => Regex.Replace(RegisterSchema.Text(value).ToLowerInvariant(), @"\s+", " ");
    }
}
