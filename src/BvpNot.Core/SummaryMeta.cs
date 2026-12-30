using System;
using System.Globalization;
using System.Linq;

namespace BvpNot.Core
{
    // Метаданные собственного свода: лист, маркеры программы и отметки о разделённых записях.
    // Отметка SPLIT связана с идентичностью строки (номер, ФИО, дата), чтобы ручная сортировка
    // в Excel не ставила синий цвет на чужую строку.
    internal static class SummaryMeta
    {
        internal const string SheetName = "Метаданные";
        internal const string Generator = "GENERATOR";
        internal const string SplitTag = "SPLIT";

        internal static string Signature(SourceRow row, RegisterSchema schema)
        {
            // Дата берётся из ячеек, а не из row.Date: на этапе чтения метаданных дата ещё не валидизирована.
            // Отдел входит в сигнатуру, чтобы при одинаковых ФИО/КРСП/дате из разных отделов
            // после перестановки строк синий цвет ставился только на свою строку.
            var bvp = schema.Kind == RegisterKind.Bvp;
            var material = Compact(RowRules.Text(row, schema.MaterialColumn));
            var person = bvp ? Compact(RowRules.Text(row, 0)) : "";
            var department = Compact(RowRules.Text(row, bvp ? 43 : 0));
            var parsed = RowRules.ParseDate(row.Values[schema.DateColumn]);
            var date = parsed.HasValue ? parsed.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) : "";
            return material + "|" + person + "|" + department + "|" + date;
        }

        private static string Compact(string value) =>
            new string(value.Where(c => !char.IsWhiteSpace(c)).ToArray()).ToUpperInvariant();
    }
}
