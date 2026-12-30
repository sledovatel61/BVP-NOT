using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace BvpNot.Core
{
    internal sealed class RegisterSchema
    {
        internal static readonly string[] Bvp = {
            "ФИО без вести пропавшего", "Дата рождения", "Место рождения", "Пол", "Возрастная категория",
            "Возраст на момент исчезновения", "Дата исчезновения", "Повторность уходов",
            "Номер регистрации сообщения в КРСП", "Дата регистрации сообщения",
            "Краткое содержание сообщения о безвестном исчезновении лица", "Обстоятельства безвестного исчезновения",
            "Принятое решение по результатам проверки", "Следственный орган, в который сообщение передано по территориальности",
            "Дата решения по результатам процессуальной проверки", "Номер уголовного дела", "Статья УК РФ", "Вид розыска",
            "Результат розыска", "Без вести пропавший на момент установления местонахождения",
            "Регион/Страна установления местонахождения", "Дата установления местонахождения",
            "Меры, способствовавшие установлению местонахождения без вести пропавшего лица",
            "Размещена фотография без вести пропавшего лица на официальном сайте следственного управления",
            "Проверка ДНК-профилей лица либо его биологических родственников по Федеральной базе данных геномной информации",
            "Анализ биллинга и контроль за телефонными соединениями",
            "Анализ открытых источников в сети «Интернет», социальных сетей и мессенджеров",
            "Проверка с использованием систем автоматической регистрации сценариев индексирования видеоинформации (ПАРСИВ, СФЕРА, БЕЗОПАСНЫЙ ГОРОД и т.д.)",
            "Проверка по дактилоскопическим учетам МВД РФ",
            "Проверка по федеральным базам данных МВД РФ с использованием технологий биометрического опознания (БРНС-Ф, Опознание «Биометрическая идентификация» и т.д.)",
            "Проверка по Розыск-Магистрале", "Проверка движения денежных средств по банковским счетам",
            "Проверка сведений о недвижимом и движимом имуществе (ЕГРН, ГИБДД)",
            "Проверка сведений о трудовой деятельности, занятости, налоговых отчислениях (Социальный фонд РФ, ФНС, ЕГРЮЛ, ЕГРП)",
            "Проверка сведений из медицинских и социальных организаций", "Проверка по госуслугам",
            "Проверка пересечения Государственной границы", "Взаимодействие с компетентными органами иностранных государств",
            "Количество направленных информаций в целях профилактики безвестного исчезновения несовершеннолетних",
            "Внесение следователем представлений", "Количество привлеченных к дисциплинарной ответственности лиц по результатам рассмотрения представлений",
            "Организована проверка в порядке ст. 144 УПК РФ", "Направление материалов о привлечении родителей и иных законных представителей к административной ответственности",
            "Примечание"
        };

        internal static readonly string[] Not = {
            "Следственный отдел", "Номер материала", "Дата регистрации", "Краткая фабула", "Протокол ОМП", "Заключение СМЭ (Акт)",
            "Заключение ДНК", "Учёт ДНК", "Дактоучёт", "Проверка ИЦ по учётам БВП", "Дополнительные экспертизы",
            "Данные, если опознан", "Принятое решение", "Дата решения", "Отмены", "Примеч."
        };

        private readonly Dictionary<string, int> headings;
        internal RegisterKind Kind { get; }
        internal string[] Headers { get; }
        internal int DateColumn => Kind == RegisterKind.Bvp ? 9 : 2;
        internal int MaterialColumn => Kind == RegisterKind.Bvp ? 8 : 1;

        internal RegisterSchema(RegisterKind kind)
        {
            Kind = kind;
            Headers = kind == RegisterKind.Bvp ? Bvp : Not;
            headings = Headers.Select((name, index) => new { name, index })
                .ToDictionary(x => Key(x.name), x => x.index, StringComparer.Ordinal);
            if (kind == RegisterKind.Bvp)
            {
                Alias(9, "Дата регистрация сообщения");
                Alias(15, "№ уголовного дела");
                Alias(27, "Проверка с использованием систем автоматической регистрации сценариев индексирования видеоинформации (ПАРСИВ, СФЕРА и т.д.)");
                Alias(30, "Проверка по Розыск-Магистрали");
            }
            else
            {
                Alias(2, "Дата регистрации сообщения");
                Alias(1, "№ материала");
                Alias(3, "Фабула");
                Alias(15, "Примечание");
            }
        }

        private void Alias(int column, string name) => headings[Key(name)] = column;

        internal bool TryMap(object[] row, out int[] columns, out string department, out bool ambiguous)
        {
            columns = Enumerable.Repeat(-1, Headers.Length).ToArray();
            department = null;
            ambiguous = false;
            for (var source = 0; source < row.Length; source++)
            {
                if (!headings.TryGetValue(Key(row[source]), out var target)) continue;
                if (columns[target] >= 0) ambiguous = true;
                columns[target] = source;
            }

            if (columns[MaterialColumn] < 0 || columns[DateColumn] < 0) return false;
            if (Kind == RegisterKind.Bvp) return columns[0] >= 0;
            if (columns[3] < 0 || columns[11] < 0) return false;
            if (columns[0] < 0 && row.Length > 0 && IsDepartment(Text(row[0])))
                department = Text(row[0]);
            return columns[0] >= 0 || department != null;
        }

        internal static bool IsDepartment(string value) => Regex.IsMatch(value ?? "",
            @"(?:\b(?:со|мсо)\b|следственн\w*\s+отдел)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        internal static string Text(object value) => Convert.ToString(value, CultureInfo.InvariantCulture)?.Trim() ?? "";

        internal static bool HasValue(object value) => value != null && (!(value is string text) || !string.IsNullOrWhiteSpace(text));

        private static string Key(object value) => Regex.Replace(Text(value).ToLowerInvariant().Replace('ё', 'е'), @"[^\p{L}\p{Nd}]", "");
    }
}
