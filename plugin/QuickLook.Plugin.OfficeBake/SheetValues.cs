// Computes the missing formula results with Syncfusion XlsIO and hands them to
// the Rust helper as JSON.
//
// This is the only piece that still needs a spreadsheet engine: evaluating
// SUM/VLOOKUP/date logic correctly is not something the Rust side can do, and a
// wrong number is worse than a missing one. Everything else (finding empty
// <v>, rewriting the sheet XML, repacking) lives in qlbake.

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using Syncfusion.XlsIO;

namespace QuickLook.Plugin.OfficeBake
{
    internal static class SheetValues
    {
        /// <summary>
        /// JSON shaped as {"SheetName":{"A1":{"k":"n","v":42}}}; null when nothing
        /// could be computed. `k` is n (number), str (text) or b (boolean).
        /// </summary>
        public static string Compute(string path)
        {
            var buffer = new StringBuilder();
            buffer.Append('{');

            var sheetsWritten = 0;

            using (var engine = new ExcelEngine())
            {
                engine.Excel.DefaultVersion = ExcelVersion.Excel2016;
                var workbook = engine.Excel.Workbooks.Open(path);

                foreach (var sheet in workbook.Worksheets)
                {
                    Dictionary<string, string> values;
                    try
                    {
                        values = ReadSheet(sheet);
                    }
                    catch (Exception e)
                    {
                        BakeRunner.Log("sheet " + sheet.Name + " skipped: " + e.Message);
                        continue;
                    }

                    if (values.Count == 0) continue;

                    if (sheetsWritten > 0) buffer.Append(',');
                    buffer.Append(Quote(sheet.Name)).Append(":{");

                    var cellsWritten = 0;
                    foreach (var pair in values)
                    {
                        if (cellsWritten > 0) buffer.Append(',');
                        buffer.Append(Quote(pair.Key)).Append(':').Append(pair.Value);
                        cellsWritten++;
                    }

                    buffer.Append('}');
                    sheetsWritten++;
                }
            }

            buffer.Append('}');
            return sheetsWritten == 0 ? null : buffer.ToString();
        }

        private static Dictionary<string, string> ReadSheet(IWorksheet sheet)
        {
            var values = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            sheet.EnableSheetCalculations();
            sheet.Calculate();

            var used = sheet.UsedRange;
            for (var row = 1; row <= used.LastRow; row++)
            {
                for (var column = 1; column <= used.LastColumn; column++)
                {
                    var cell = sheet.Range[row, column];
                    if (!cell.HasFormula) continue;

                    var encoded = Encode(cell);
                    if (encoded == null) continue;

                    values[cell.AddressLocal] = encoded;
                }
            }

            return values;
        }

        private static string Encode(IRange cell)
        {
            try
            {
                // XlsIO flags describe the result type; CalculatedValue alone comes
                // back as text, which would turn every number into a string.
                if (cell.HasFormulaErrorValue) return null;

                if (cell.HasFormulaBoolValue)
                    return "{\"k\":\"b\",\"v\":" + (cell.FormulaBoolValue ? "true" : "false") + "}";

                if (cell.HasFormulaNumberValue)
                {
                    var number = cell.FormulaNumberValue;
                    if (double.IsNaN(number) || double.IsInfinity(number)) return null;
                    return "{\"k\":\"n\",\"v\":" + number.ToString("R", CultureInfo.InvariantCulture) + "}";
                }

                if (cell.HasFormulaStringValue)
                {
                    var text = cell.FormulaStringValue;
                    if (string.IsNullOrEmpty(text)) return null;
                    return "{\"k\":\"str\",\"v\":" + Quote(text) + "}";
                }
            }
            catch
            {
                return null;
            }

            return null;
        }

        private static string Quote(string value)
        {
            var buffer = new StringBuilder(value.Length + 2);
            buffer.Append('"');

            foreach (var character in value)
            {
                switch (character)
                {
                    case '"':
                        buffer.Append("\\\"");
                        break;
                    case '\\':
                        buffer.Append("\\\\");
                        break;
                    case '\n':
                        buffer.Append("\\n");
                        break;
                    case '\r':
                        buffer.Append("\\r");
                        break;
                    case '\t':
                        buffer.Append("\\t");
                        break;
                    default:
                        if (character < ' ')
                            buffer.Append("\\u").Append(((int) character).ToString("x4", CultureInfo.InvariantCulture));
                        else
                            buffer.Append(character);
                        break;
                }
            }

            buffer.Append('"');
            return buffer.ToString();
        }
    }
}
