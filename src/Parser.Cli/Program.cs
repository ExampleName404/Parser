using System;
using System.IO;
using System.Text;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using Parser.Core;

namespace Parser.Cli
{
    internal static class Program
    {
        private static int Main(string[] args)
        {
            Console.OutputEncoding = Encoding.UTF8;

            if (args.Length == 0)
            {
                Console.Error.WriteLine("usage: Parser.Cli [--dump [rows]] <file> [<file> ...]");
                return 2;
            }

            int dumpRows = 0;
            int argStart = 0;
            if (args[0] == "--dump")
            {
                dumpRows = 40;
                argStart = 1;
                if (args.Length > 1 && int.TryParse(args[1], out var n)) { dumpRows = n; argStart = 2; }
            }

            if (dumpRows > 0)
            {
                for (int i = argStart; i < args.Length; i++) DumpExcel(args[i], dumpRows);
                return 0;
            }

            var service = new ParserService();
            int bad = 0;

            foreach (var file in args)
            {
                Console.WriteLine("=== " + Path.GetFileName(file) + " ===");
                var res = service.Parse(file);
                Console.WriteLine("Parser:   " + (res.ParserName ?? "(none)"));
                Console.WriteLine("Payments: " + (res.Payments?.Length ?? 0));
                Console.WriteLine("Errors:   " + (res.Errors?.Length ?? 0));

                if (res.Payments != null)
                {
                    int n = Math.Min(res.Payments.Length, 3);
                    for (int i = 0; i < n; i++)
                    {
                        var p = res.Payments[i];
                        Console.WriteLine(string.Format(
                            "  • #{0} {1:dd.MM.yyyy} debit={2} credit={3} doc={4} -> {5}",
                            i + 1,
                            p.OperationDate ?? DateTime.MinValue,
                            p.Debit, p.Credit,
                            p.DocumentNumber,
                            p.Recipient?.Name));
                    }
                    if (res.Payments.Length > n)
                        Console.WriteLine("  ... (+" + (res.Payments.Length - n) + " more)");
                }

                if (res.Errors != null && res.Errors.Length > 0)
                {
                    int n = Math.Min(res.Errors.Length, 5);
                    for (int i = 0; i < n; i++)
                        Console.WriteLine("  ! " + res.Errors[i]);
                    if (res.Errors.Length > n)
                        Console.WriteLine("  ... (+" + (res.Errors.Length - n) + " more)");
                    if (res.Payments == null || res.Payments.Length == 0) bad++;
                }
                Console.WriteLine();
            }
            return bad > 0 ? 1 : 0;
        }

        private static void DumpExcel(string filePath, int maxRows)
        {
            Console.WriteLine("=== " + Path.GetFileName(filePath) + " ===");
            using (var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read))
            {
                var head = new byte[4];
                int read = fs.Read(head, 0, 4);
                fs.Position = 0;
                bool zip = read >= 4 && head[0] == 0x50 && head[1] == 0x4B;
                IWorkbook wb = zip ? (IWorkbook)new XSSFWorkbook(fs) : new HSSFWorkbook(fs);
                for (int s = 0; s < wb.NumberOfSheets; s++)
                {
                    var sh = wb.GetSheetAt(s);
                    Console.WriteLine("--- sheet[" + s + "]: " + sh.SheetName + " ---");
                    int rowCount = 0;
                    for (int r = sh.FirstRowNum; r <= sh.LastRowNum && rowCount < maxRows; r++, rowCount++)
                    {
                        var row = sh.GetRow(r);
                        if (row == null) { Console.WriteLine("[" + r + "]"); continue; }
                        var cells = new System.Collections.Generic.List<string>();
                        for (int c = 0; c < row.LastCellNum; c++)
                        {
                            var cell = row.GetCell(c);
                            var v = cell == null ? "" : CellValue(cell);
                            if (v.Length > 60) v = v.Substring(0, 60) + "…";
                            cells.Add("[" + c + "]" + v);
                        }
                        Console.WriteLine("r" + r + " | " + string.Join(" | ", cells));
                    }
                }
            }
            Console.WriteLine();
        }

        private static string CellValue(ICell cell)
        {
            switch (cell.CellType)
            {
                case CellType.String: return cell.StringCellValue;
                case CellType.Numeric:
                    if (DateUtil.IsCellDateFormatted(cell) && cell.DateCellValue.HasValue)
                        return cell.DateCellValue.Value.ToString("yyyy-MM-dd");
                    return cell.NumericCellValue.ToString(System.Globalization.CultureInfo.InvariantCulture);
                case CellType.Boolean: return cell.BooleanCellValue.ToString();
                case CellType.Formula: return "f:" + cell.CellFormula;
                case CellType.Blank: return "";
                default: return cell.ToString();
            }
        }
    }
}
