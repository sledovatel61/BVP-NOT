using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Runtime.ExceptionServices;
using System.Threading;
using System.Xml.Linq;

namespace BvpNot.Core
{
    internal static class TemplateWorkbook
    {
        internal static void Write(string output, string template, RegisterSchema schema, IList<SourceRow> rows)
        {
            ExceptionDispatchInfo failure = null;
            var thread = new Thread(() =>
            {
                try { WriteOnSta(output, template, schema, rows); }
                catch (Exception error) { failure = ExceptionDispatchInfo.Capture(error); }
            });
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
            thread.Join();
            failure?.Throw();
            NormalizeStyles(output);
        }

        private static void WriteOnSta(string output, string template, RegisterSchema schema, IList<SourceRow> rows)
        {
            var excelType = Type.GetTypeFromProgID("Excel.Application");
            if (excelType == null) throw new InvalidOperationException("Для сохранения оригинального оформления требуется установленный Microsoft Excel.");
            dynamic excel = Activator.CreateInstance(excelType);
            dynamic books = null;
            dynamic book = null;
            dynamic sheets = null;
            dynamic sheet = null;
            try
            {
                excel.DisplayAlerts = false;
                excel.AutomationSecurity = 3;
                excel.EnableEvents = false;
                excel.ScreenUpdating = false;
                books = excel.Workbooks;
                book = books.Open(Path.GetFullPath(template), 0, true);
                sheets = book.Worksheets;
                sheet = sheets[1];
                var bvp = schema.Kind == RegisterKind.Bvp;
                var first = bvp ? 6 : 2;
                var header = bvp ? 4 : 1;
                var lastColumn = bvp ? "AR" : "P";
                dynamic headerRange = sheet.Range["A" + header, lastColumn + header];
                try
                {
                    var actual = (object[,])headerRange.Value2;
                    var values = new object[schema.Headers.Length];
                    for (var col = 0; col < values.Length; col++) values[col] = actual[1, col + 1];
                    if (!schema.TryMap(values, out var columns, out _, out var ambiguous) || ambiguous)
                        throw new InvalidOperationException("Выбранная книга не соответствует оригинальной форме выбранной вкладки.");
                    for (var col = 0; col < columns.Length; col++)
                        if (columns[col] != col) throw new InvalidOperationException("В шаблоне не совпадает порядок граф оригинальной формы.");
                }
                finally { Release((object)headerRange); }

                if (sheet.FilterMode) sheet.ShowAllData();
                int formattedLast = sheet.AutoFilterMode ? LastFilterRow((object)sheet, first) : first;
                if (sheet.AutoFilterMode) sheet.AutoFilterMode = false;
                ClearTemplateRows(sheet, first);
                var last = Math.Max(first, first + rows.Count - 1);
                if (rows.Count > 0)
                {
                    if (last > formattedLast) ExtendFormats((object)sheet, first, formattedLast + 1, last, lastColumn);
                    dynamic target = sheet.Range["A" + first, lastColumn + last];
                    try
                    {
                        var data = new object[rows.Count, schema.Headers.Length];
                        for (var r = 0; r < rows.Count; r++)
                            for (var c = 0; c < schema.Headers.Length; c++) data[r, c] = ValueForExcel(rows[r], schema, c);
                        target.Value2 = data;
                        target.WrapText = true;
                        target.VerticalAlignment = -4160;
                        dynamic interior = target.Interior;
                        dynamic font = target.Font;
                        try
                        {
                            interior.Pattern = -4142;
                            font.Color = 0;
                            if (!bvp) { font.Name = "Times New Roman"; font.Size = 12; }
                        }
                        finally { Release((object)font); Release((object)interior); }
                        dynamic targetRows = target.EntireRow;
                        try { targetRows.Hidden = false; targetRows.AutoFit(); }
                        finally { Release((object)targetRows); }
                    }
                    finally { Release((object)target); }

                    if (!bvp)
                    {
                        dynamic titles = sheet.Range["A1", "P1"];
                        dynamic titleFont = titles.Font;
                        try { titleFont.Name = "Times New Roman"; titleFont.Size = 12; }
                        finally { Release((object)titleFont); Release((object)titles); }
                    }
                    var dateLetter = RowRules.ColumnName(schema.DateColumn);
                    dynamic dateRange = sheet.Range[dateLetter + first, dateLetter + last];
                    try { dateRange.NumberFormat = "dd.mm.yyyy"; }
                    finally { Release((object)dateRange); }
                    for (var r = 0; r < rows.Count; r++)
                    {
                        foreach (var col in rows[r].RedColumns) Color(sheet, first + r, col, false);
                        if (rows[r].Split) Color(sheet, first + r, schema.MaterialColumn, true);
                    }
                }
                WriteMetadataSheet(sheets, sheet, rows, schema);
                dynamic filter = sheet.Range["A" + header, lastColumn + last];
                try { filter.AutoFilter(); }
                finally { Release((object)filter); }
                book.SaveAs(Path.GetFullPath(output), 51);
            }
            finally
            {
                try { if (book != null) book.Close(false); }
                finally
                {
                    try { excel.Quit(); }
                    finally { Release((object)sheet); Release((object)sheets); Release((object)book); Release((object)books); Release((object)excel); }
                }
            }
        }

        // Лист метаданных: маркеры программы и отметки о разделённых строках с сигнатурой строки.
        // Excel COM не имеет метода Cell: запись производится одним диапазоном A1:C{n} через Value2.
        // Лист добавляется последним, главный активируется, метаданные скрываются.
        // Если метаданные и главный лист — один RCW (книга с одним листом), вторичное
        // FinalReleaseComObject ломает сохранение, поэтому освобождение производится с проверкой.
        private static void WriteMetadataSheet(dynamic sheets, dynamic mainSheet, IList<SourceRow> rows, RegisterSchema schema)
        {
            dynamic meta = sheets.Add();
            try
            {
                meta.Name = SummaryMeta.SheetName;
                var splitCount = 0;
                for (var i = 0; i < rows.Count; i++)
                    if (rows[i].Split) splitCount++;
                var lastLine = 3 + splitCount;
                var data = new object[lastLine, 3];
                data[0, 0] = SummaryMeta.Generator;
                data[0, 1] = "BvpNot 1.0";
                data[1, 0] = "PROGRAM";
                data[1, 1] = "БВП и НОТ — сведение реестров";
                data[2, 0] = "ROWS";
                data[2, 1] = rows.Count;
                var r = 3;
                for (var i = 0; i < rows.Count; i++)
                {
                    if (!rows[i].Split) continue;
                    data[r, 0] = SummaryMeta.SplitTag;
                    data[r, 1] = i + 1;
                    data[r, 2] = SummaryMeta.Signature(rows[i], schema);
                    r++;
                }
                dynamic range = meta.Range["A1", "C" + lastLine];
                try { range.Value2 = data; }
                finally { Release((object)range); }
                mainSheet.Activate();
                meta.Visible = false;
            }
            finally
            {
                if (meta != null && Marshal.IsComObject((object)meta) && !ReferenceEquals((object)meta, (object)mainSheet))
                    Release((object)meta);
            }
        }

        private static void ClearTemplateRows(dynamic sheet, int first)
        {
            dynamic used = sheet.UsedRange;
            dynamic usedRows = used.Rows;
            dynamic usedColumns = used.Columns;
            try
            {
                int lastRow = (int)used.Row + (int)usedRows.Count - 1;
                int lastCol = (int)used.Column + (int)usedColumns.Count - 1;
                if (lastRow < first) return;
                dynamic body = sheet.Range["A" + first, RowRules.ColumnName(lastCol - 1) + lastRow];
                try { body.ClearContents(); }
                finally { Release((object)body); }
            }
            finally { Release((object)usedColumns); Release((object)usedRows); Release((object)used); }
        }

        private static int LastFilterRow(dynamic sheet, int first)
        {
            dynamic filter = sheet.AutoFilter;
            dynamic range = filter.Range;
            dynamic rows = range.Rows;
            try { return Math.Max(first, (int)range.Row + (int)rows.Count - 1); }
            finally { Release((object)rows); Release((object)range); Release((object)filter); }
        }

        private static void NormalizeStyles(string path)
        {
            XNamespace spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            using (var file = File.Open(path, FileMode.Open, FileAccess.ReadWrite))
            using (var archive = new ZipArchive(file, ZipArchiveMode.Update))
            {
                var entry = archive.GetEntry("xl/styles.xml");
                if (entry == null) throw new InvalidDataException("Excel не записал стили итоговой книги.");
                XDocument styles;
                using (var stream = entry.Open()) styles = XDocument.Load(stream);
                var formats = styles.Root.Element(spreadsheet + "numFmts");
                if (formats == null) return;
                var changed = false;
                foreach (var format in formats.Elements(spreadsheet + "numFmt"))
                {
                    var code = (string)format.Attribute("formatCode");
                    // Some localized Excel versions serialize the COM date mask as escaped letters.
                    if (code == null || !code.Contains(@"\d\d")) continue;
                    var unescaped = code.Replace("\\", "");
                    if (!string.Equals(unescaped, "dd/mm/yyyy", StringComparison.OrdinalIgnoreCase) &&
                        !string.Equals(unescaped, "dd.mm.yyyy", StringComparison.OrdinalIgnoreCase)) continue;
                    format.SetAttributeValue("formatCode", "dd.mm.yyyy");
                    changed = true;
                }
                if (!changed) return;
                entry.Delete();
                using (var stream = archive.CreateEntry("xl/styles.xml", CompressionLevel.Optimal).Open()) styles.Save(stream);
            }
        }

        private static void ExtendFormats(dynamic sheet, int exemplar, int from, int to, string lastColumn)
        {
            dynamic source = sheet.Range["A" + exemplar, lastColumn + exemplar];
            dynamic destination = sheet.Range["A" + from, lastColumn + to];
            dynamic rows = destination.EntireRow;
            try
            {
                source.Copy();
                destination.PasteSpecial(-4122);
                rows.RowHeight = source.RowHeight;
            }
            finally { Release((object)rows); Release((object)destination); Release((object)source); }
        }

        private static object ValueForExcel(SourceRow row, RegisterSchema schema, int column)
        {
            if (row.Errors.TryGetValue(column, out var error)) return "'Ошибка Excel: " + error;
            if (column == schema.DateColumn && row.Date.HasValue) return row.Date.Value.ToOADate();
            var value = row.Values[column];
            if (value is DateTime date) return date.ToOADate();
            if (value is string text) return "'" + text;
            if (value != null && (column == schema.MaterialColumn || schema.Kind == RegisterKind.Bvp && column == 15))
                return "'" + RegisterSchema.Text(value);
            return value;
        }

        private static void Color(dynamic sheet, int row, int column, bool blue)
        {
            string address = RowRules.ColumnName(column) + row;
            dynamic cell = sheet.Range[address];
            dynamic color = blue ? cell.Font : cell.Interior;
            try { color.Color = blue ? 0xFF0000 : 0x0000FF; }
            finally { Release((object)color); Release((object)cell); }
        }

        private static void Release(object value)
        {
            if (value != null && Marshal.IsComObject(value)) Marshal.FinalReleaseComObject(value);
        }
    }
}
