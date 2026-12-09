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
                // back as text, which would turn every number into a string. It also
                // throws on some error cells, so keep it optional.
                string calculated = null;
                try { calculated = cell.CalculatedValue; }
                catch { }

                if (cell.HasFormulaErrorValue)
                {
                    // Keep the literal (#DIV/0!, #N/A …): Excel and WPS show the error,
                    // not a blank cell, and the preview should agree with them.
                    var literal = cell.FormulaErrorValue;
                    if (string.IsNullOrEmpty(literal)) literal = calculated;
                    if (!string.IsNullOrEmpty(literal) && literal[0] == '#') return Error(literal);
                }

                if (cell.HasFormulaBoolValue)
                    return Boolean(cell.FormulaBoolValue);

                // Some error cells only surface through the formatted text.
                if (!string.IsNullOrEmpty(calculated) && calculated[0] == '#') return Error(calculated);

                // Dates live in the file as serial numbers; the display format comes
                // from the cell style. Numbers are checked first because a date cell
                // often reports both flags and only the serial is reliable.
                if (cell.HasFormulaNumberValue)
                {
                    var number = cell.FormulaNumberValue;

                    // 1/0 and friends arrive as non-finite numbers rather than an error
                    // flag; leaving the cell empty would show a blank where Excel shows
                    // #DIV/0!.
                    if (double.IsNaN(number) || double.IsInfinity(number)) return Error("#DIV/0!");

                    return Number(number);
                }

                if (cell.HasFormulaDateTime)
                {
                    var moment = cell.FormulaDateTime;
                    if (moment.Year > 1900)
                    {
                        var serial = moment.ToOADate();
                        if (!double.IsNaN(serial) && !double.IsInfinity(serial)) return Number(serial);
                    }
                }

                if (cell.HasFormulaStringValue)
                {
                    var text = cell.FormulaStringValue;
                    if (string.IsNullOrEmpty(text)) return null;

                    // A DATE()/TODAY() cell without a date number format sometimes comes
                    // back pre-formatted as text; Excel shows the serial number there.
                    if (ReturnsDate(cell.Formula))
                    {
                        DateTime moment;
                        if (DateTime.TryParseExact(text, DateFormats, CultureInfo.InvariantCulture,
                                DateTimeStyles.None, out moment))
                        {
                            return Number(moment.ToOADate());
                        }
                    }

                    return Text(text);
                }

                if (string.IsNullOrEmpty(calculated)) return null;

                if (calculated[0] == '#') return Error(calculated);

                double parsed;
                if (double.TryParse(calculated, NumberStyles.Any, CultureInfo.InvariantCulture, out parsed))
                    return Number(parsed);

                return Text(calculated);
            }
            catch
            {
                return null;
            }
        }

        private static readonly string[] DateFormats =
        {
            "yyyy-MM-dd", "yyyy/M/d", "yyyy-MM-dd HH:mm:ss", "yyyy/M/d HH:mm:ss"
        };

        private static readonly string[] DateFunctions =
        {
            "DATE(", "EDATE(", "TODAY(", "NOW(", "DATEVALUE("
        };

        private static bool ReturnsDate(string formula)
        {
            if (string.IsNullOrEmpty(formula)) return false;

            var trimmed = formula.TrimStart('=', ' ').ToUpperInvariant();
            foreach (var name in DateFunctions)
            {
                if (trimmed.StartsWith(name, StringComparison.Ordinal)) return true;
            }

            return false;
        }

        private static string Number(double value)
        {
            return "{\"k\":\"n\",\"v\":" + value.ToString("R", CultureInfo.InvariantCulture) + "}";
        }

        private static string Text(string value)
        {
            return "{\"k\":\"str\",\"v\":" + Quote(value) + "}";
        }

        private static string Boolean(bool value)
        {
            return "{\"k\":\"b\",\"v\":" + (value ? "true" : "false") + "}";
        }

        private static string Error(string literal)
        {
            return "{\"k\":\"e\",\"v\":" + Quote(literal) + "}";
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
