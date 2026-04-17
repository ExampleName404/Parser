using System;
using System.Globalization;
using System.IO;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace Parser.Core.Parsers
{
    internal static class ExcelUtil
    {
        // HSSF/XSSF is picked by magic bytes: some banks save xlsx content with a .xls name.
        public static IWorkbook OpenWorkbook(string filePath)
        {
            using (var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read))
            {
                var head = new byte[4];
                int read = fs.Read(head, 0, 4);
                fs.Position = 0;
                bool isZip = read >= 4 && head[0] == 0x50 && head[1] == 0x4B &&
                             head[2] == 0x03 && head[3] == 0x04;
                return isZip ? (IWorkbook)new XSSFWorkbook(fs) : new HSSFWorkbook(fs);
            }
        }

        public static string Cell(ISheet sheet, int row, int col)
        {
            var r = sheet.GetRow(row);
            if (r == null) return null;
            var c = r.GetCell(col);
            return c == null ? null : ReadString(c);
        }

        public static string ReadString(ICell cell)
        {
            if (cell == null) return null;
            switch (cell.CellType)
            {
                case CellType.String: return cell.StringCellValue;
                case CellType.Numeric:
                    if (DateUtil.IsCellDateFormatted(cell) && cell.DateCellValue.HasValue)
                        return cell.DateCellValue.Value.ToString("dd.MM.yyyy", CultureInfo.InvariantCulture);
                    return cell.NumericCellValue.ToString("R", CultureInfo.InvariantCulture);
                case CellType.Boolean: return cell.BooleanCellValue.ToString();
                case CellType.Formula:
                    try
                    {
                        return cell.StringCellValue;
                    }
                    catch { return cell.ToString(); }
                case CellType.Blank: return "";
                default: return cell.ToString();
            }
        }

        public static DateTime? ReadDate(ICell cell)
        {
            if (cell == null) return null;
            if (cell.CellType == CellType.Numeric && DateUtil.IsCellDateFormatted(cell))
                return cell.DateCellValue;
            var s = ReadString(cell);
            return TryParseDate(s);
        }

        public static DateTime? TryParseDate(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return null;
            raw = raw.Trim();
            // ForteBank prefixes the date with a time stamp; keep only the date part.
            var space = raw.IndexOf(' ');
            if (space > 0) raw = raw.Substring(0, space);

            var formats = new[]
            {
                "dd.MM.yyyy", "dd-MM-yyyy", "d.M.yyyy",
                "dd.MM.yy", "d.M.yy",
                "yyyy-MM-dd", "dd/MM/yyyy"
            };
            if (DateTime.TryParseExact(raw, formats, CultureInfo.InvariantCulture,
                    DateTimeStyles.None, out var parsed)) return parsed;
            if (DateTime.TryParse(raw, CultureInfo.InvariantCulture, DateTimeStyles.None, out parsed))
                return parsed;
            return null;
        }

        public static decimal? ReadAmount(ICell cell)
        {
            if (cell == null) return null;
            if (cell.CellType == CellType.Numeric)
            {
                var n = cell.NumericCellValue;
                return n == 0 ? (decimal?)null : (decimal)n;
            }
            return TryParseAmount(ReadString(cell));
        }

        public static decimal? TryParseAmount(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return null;
            var normalized = raw.Replace(" ", "").Replace("\u00A0", "").Replace(",", ".");
            if (decimal.TryParse(normalized, NumberStyles.Any, CultureInfo.InvariantCulture, out var d))
                return d == 0 ? (decimal?)null : d;
            return null;
        }

        // RBK/Forte pack counterparty into one cell: Name + БИН/ИИК/БИК on separate lines.
        public static Models.Counterparty ParseCounterpartyBlock(string raw)
        {
            var cp = new Models.Counterparty();
            if (string.IsNullOrWhiteSpace(raw)) return cp;

            var lines = raw.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            for (int i = 0; i < lines.Length; i++)
            {
                var line = lines[i].Trim();
                if (TryExtract(line, "БИН:", out var bin) || TryExtract(line, "ИИН:", out bin))
                    cp.Bin = bin;
                else if (TryExtract(line, "ИИК:", out var iik) || TryExtract(line, "ЖСК:", out iik))
                    cp.Iik = iik;
                else if (TryExtract(line, "БИК:", out var bik) || TryExtract(line, "БСК:", out bik))
                    cp.Bik = bik;
                else if (string.IsNullOrEmpty(cp.Name))
                    cp.Name = line;
                else
                    cp.Name = (cp.Name + " " + line).Trim();
            }
            return cp;
        }

        private static bool TryExtract(string line, string prefix, out string value)
        {
            var idx = line.IndexOf(prefix, StringComparison.OrdinalIgnoreCase);
            if (idx < 0) { value = null; return false; }
            value = line.Substring(idx + prefix.Length).Trim();
            return true;
        }
    }
}
