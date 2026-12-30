using System;
using System.IO;
using System.Text.RegularExpressions;

namespace BvpNot.Core
{
    /// <summary>
    /// Распознавание книг, созданных этой программой, и поиск самого нового незавершённого свода.
    /// Своды программы ни в коем случае не читаются как исходные данные.
    /// </summary>
    public static class GeneratedWorkbook
    {
        private static readonly Regex Pattern = new Regex(
            @"^(БВП|НОТ)_\d{4}-\d{2}-\d{2}_\d{2}-\d{2}-\d{2}_[a-f0-9]{8}_(Свод|НЕПОЛНЫЙ)\.xlsx$",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        public static bool IsGenerated(string path) =>
            path != null && Pattern.IsMatch(Path.GetFileName(path));

        public static bool IsUnfinished(string path) =>
            IsGenerated(path) &&
            Path.GetFileName(path).IndexOf("_НЕПОЛНЫЙ.", StringComparison.OrdinalIgnoreCase) >= 0;

        /// <summary>Самый новый незавершённый свод в папке (по лексическому порядку имен с временной меткой).</summary>
        public static string FindLatestUnfinished(string folder, RegisterKind kind)
        {
            if (folder == null || !Directory.Exists(folder)) return null;
            var prefix = (kind == RegisterKind.Bvp ? "БВП" : "НОТ") + "_";
            string latest = null;
            foreach (var file in Directory.GetFiles(folder))
            {
                if (!IsUnfinished(file)) continue;
                var name = Path.GetFileName(file);
                if (!name.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) continue;
                if (latest == null || string.CompareOrdinal(name, Path.GetFileName(latest)) > 0) latest = file;
            }
            return latest;
        }
    }
}
