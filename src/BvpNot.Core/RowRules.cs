using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using ExcelDataReader;

namespace BvpNot.Core
{
    internal static class RowRules
    {
        private static readonly CultureInfo Russian = CultureInfo.GetCultureInfo("ru-RU");
        private static readonly string[] DateFormats = { "d.M.yyyy", "dd.MM.yyyy", "yyyy-MM-dd", "d'/'M'/'yyyy", "d.M.yyyy H:mm:ss" };
        private static readonly Regex FullName = new Regex(@"^[А-ЯЁ][а-яё]+(?:-[А-ЯЁ][а-яё]+)? [А-ЯЁ][а-яё]+(?:-[А-ЯЁ][а-яё]+)? [А-ЯЁ][а-яё]+(?:-[А-ЯЁ][а-яё]+)?$", RegexOptions.CultureInvariant);

        internal static void Validate(SourceRow row, RegisterSchema schema, List<Diagnostic> diagnostics)
        {
            row.Date = ParseDate(row.Values[schema.DateColumn]);
            if (!row.Date.HasValue) Add(row, schema, schema.DateColumn, "Укажите корректную дату регистрации. Строка поставлена в конец свода.", diagnostics);
            Need(row, schema, schema.MaterialColumn, diagnostics);

            foreach (var error in row.Errors)
                Add(row, schema, error.Key, "Исправьте ошибку Excel в исходной ячейке.", diagnostics);

            if (schema.Kind == RegisterKind.Not)
            {
                Need(row, schema, 0, diagnostics);
                var status = Text(row, 11);
                if (Regex.IsMatch(status, @"^не\s*(?:опознан|установлен|идентифицирован)", RegexOptions.IgnoreCase)) row.RedColumns.Add(11);
                else if (status == "" || status == "-" || status == "—" || status == "–")
                    Add(row, schema, 11, "Уточните статус опознания: явный результат в ячейке отсутствует.", diagnostics, false);
                return;
            }

            foreach (var column in new[] { 0, 1, 2, 3, 4, 5, 6, 7, 10, 11, 17, 18 }) Need(row, schema, column, diagnostics);
            foreach (var column in new[] { 1, 6, 14, 21 })
                if (RegisterSchema.HasValue(row.Values[column]) && !row.Errors.ContainsKey(column) && !ParseDate(row.Values[column]).HasValue)
                    Add(row, schema, column, "Проверьте дату: ожидается ДД.ММ.ГГГГ.", diagnostics);
            if (row.Date.HasValue && ParseDate(row.Values[6]) > row.Date)
            {
                Add(row, schema, 9, "Дата регистрации раньше даты исчезновения. Значение сохранено; строка поставлена в конец до сверки.", diagnostics);
                row.DateSuspect = true;
            }
            if (!RegisterSchema.HasValue(row.Values[0]) && !RegisterSchema.HasValue(row.Values[8]) && !row.Date.HasValue)
                Add(row, schema, 0, "Не удалось определить, является ли строка сообщением. Строка сохранена; проверьте её назначение.", diagnostics, false);
            if (!RegisterSchema.IsDepartment(Text(row, 43)))
                Add(row, schema, 43, "Укажите в примечании отдел, в котором зарегистрировано сообщение.", diagnostics);

            var category = Text(row, 4).ToLowerInvariant();
            CheckChoice(row, schema, 3, "мужской", "женский", diagnostics);
            CheckChoice(row, schema, 4, "несовершеннолетний", "совершеннолетний", diagnostics);
            CheckChoice(row, schema, 7, "впервые", "повторно", diagnostics);
            CheckChoice(row, schema, 18, "установлено местонахождение", "не установлено местонахождение", diagnostics);
            var age = Text(row, 5).ToLowerInvariant().Replace('–', '-').Replace('—', '-');
            var minorAge = age == "до года" || Regex.IsMatch(age, @"^(1|6|11|15)\s+\D+\s*-\s*\d+");
            var adultAge = age.StartsWith("старше 75") || Regex.IsMatch(age, @"^(18|45|60)\s+\D+\s*-\s*\d+");
            if (minorAge && category == "совершеннолетний" || adultAge && category == "несовершеннолетний")
                Add(row, schema, 5, "Возраст на момент исчезновения не соответствует возрастной категории (графа 5).", diagnostics);
            if (category == "несовершеннолетний")
            {
                for (var column = 38; column <= 42; column++) Need(row, schema, column, diagnostics);
                foreach (var column in new[] { 38, 40 })
                    if (RegisterSchema.HasValue(row.Values[column]) && (!int.TryParse(Text(row, column), out var count) || count < 0))
                        Add(row, schema, column, "Укажите целое неотрицательное количество; 0 допустим.", diagnostics);
                CheckChoice(row, schema, 39, "внесено", "не внесено", diagnostics);
                CheckChoice(row, schema, 41, "организована", "не организована", diagnostics);
                CheckChoice(row, schema, 42, "направлены", "не направлены", diagnostics);
            }
            else if (category == "совершеннолетний")
                for (var column = 38; column <= 42; column++)
                    if (RegisterSchema.HasValue(row.Values[column])) Add(row, schema, column, "Эта графа заполняется только для несовершеннолетних.", diagnostics);

            var decision = Text(row, 12).ToLowerInvariant();
            if (decision != "") Need(row, schema, 14, diagnostics);
            if (decision.Contains("по территориальности")) Need(row, schema, 13, diagnostics);
            if (decision == "возбуждено уголовное дело")
            {
                Need(row, schema, 15, diagnostics);
                Need(row, schema, 16, diagnostics);
            }

            var searchResult = Text(row, 18).ToLowerInvariant();
            if (searchResult == "установлено местонахождение")
            {
                for (var column = 19; column <= 22; column++) Need(row, schema, column, diagnostics);
                FlagFilledBlock(row, schema, 23, 37, "Графы 24–38 заполняются, если местонахождение не установлено.", diagnostics);
            }
            else if (searchResult == "не установлено местонахождение")
            {
                for (var column = 23; column <= 36; column++) Need(row, schema, column, diagnostics);
                FlagFilledBlock(row, schema, 19, 22, "Графы 20–23 заполняются, когда местонахождение установлено.", diagnostics);
            }
            if (searchResult == "не установлено местонахождение" && Text(row, 11).ToLowerInvariant().Contains("на территории иностранного государства"))
                Need(row, schema, 37, diagnostics);

        }

        internal static IEnumerable<SourceRow> SplitPeople(SourceRow row, RegisterSchema schema, List<Diagnostic> diagnostics)
        {
            if (schema.Kind == RegisterKind.Not)
            {
                yield return row;
                yield break;
            }
            var firstName = Text(row, 0);
            var parts = Regex.Split(firstName, @"\s*(?:\r?\n|;|,|/|\s+и\s+)\s*").Select(s => s.Trim()).ToArray();
            if (parts.Length == 1)
            {
                yield return row;
                yield break;
            }
            if (parts.Any(p => !FullName.IsMatch(p)) || parts.Distinct(StringComparer.OrdinalIgnoreCase).Count() != parts.Length)
            {
                Add(row, schema, 0, "Проверьте, указано ли в ячейке несколько лиц. Автоматически разделить запись нельзя.", diagnostics, false);
                yield return row;
                yield break;
            }

            foreach (var name in parts)
            {
                // Каждая часть получает собственные коллекции: права на изменение одной части не затрагивают другие.
                var values = (object[])row.Values.Clone();
                values[0] = name;
                yield return new SourceRow { File = row.File, Sheet = row.Sheet, Row = row.Row, Columns = (int[])row.Columns.Clone(),
                    Values = values, Errors = new Dictionary<int, CellError>(row.Errors), Date = row.Date,
                    RedColumns = new HashSet<int>(row.RedColumns), Split = true, Previous = row.Previous,
                    PriorSources = new List<SourceRow>(row.PriorSources) };
            }
        }

        internal static void Add(SourceRow row, RegisterSchema schema, int column, string message,
            List<Diagnostic> diagnostics, bool red = true)
        {
            if (red) row.RedColumns.Add(column);
            var address = row.Columns[column] < 0 ? null : ColumnName(row.Columns[column]) + row.Row.ToString(CultureInfo.InvariantCulture);
            var department = schema.Kind == RegisterKind.Not ? Text(row, 0) : Text(row, 43);
            diagnostics.Add(new Diagnostic(row.File, row.Sheet, row.Row, address,
                row.Errors.TryGetValue(column, out var error) ? error.ToString() : Text(row, column),
                schema.Kind == RegisterKind.Bvp ? Text(row, 0) : "", Text(row, schema.MaterialColumn),
                RegisterSchema.IsDepartment(department) ? department : "", message));
        }

        internal static string ColumnName(int index)
        {
            var letters = "";
            for (var number = index + 1; number > 0; number = (number - 1) / 26)
                letters = (char)('A' + (number - 1) % 26) + letters;
            return letters;
        }

        internal static string Text(SourceRow row, int column) => RegisterSchema.Text(row.Values[column]);

        private static void FlagFilledBlock(SourceRow row, RegisterSchema schema, int from, int to, string message, List<Diagnostic> diagnostics)
        {
            var filled = Enumerable.Range(from, to - from + 1).Where(column => RegisterSchema.HasValue(row.Values[column])).ToArray();
            if (filled.Length == 0) return;
            foreach (var column in filled) row.RedColumns.Add(column);
            Add(row, schema, filled[0], message + " Заполненные графы: " + string.Join(", ", filled.Select(column => column + 1)) + ".", diagnostics, false);
        }

        internal static DateTime? ParseDate(object value)
        {
            if (value is DateTime date) return date.Date;
            return DateTime.TryParseExact(RegisterSchema.Text(value), DateFormats, Russian, DateTimeStyles.None, out date)
                ? date.Date : (DateTime?)null;
        }

        private static void Need(SourceRow row, RegisterSchema schema, int column, List<Diagnostic> diagnostics)
        {
            if (!row.Errors.ContainsKey(column) && !RegisterSchema.HasValue(row.Values[column]))
                Add(row, schema, column, $"Заполните графу {column + 1}: «{schema.Headers[column]}».", diagnostics);
        }

        private static void CheckChoice(SourceRow row, RegisterSchema schema, int column, string first, string second,
            List<Diagnostic> diagnostics)
        {
            var value = Text(row, column).ToLowerInvariant();
            if (value != "" && value != first && value != second)
                Add(row, schema, column, $"Выберите «{first}» или «{second}».", diagnostics);
        }
    }
}
