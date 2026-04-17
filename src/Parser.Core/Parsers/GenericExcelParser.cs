using System;
using System.Collections.Generic;
using System.IO;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using Parser.Core.Models;

namespace Parser.Core.Parsers
{
    // Fallback for .xls/.xlsx that no specialized parser claimed.
    public class GenericExcelParser : IParser
    {
        public string Name => "Excel (generic fallback)";

        public bool CanParse(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath)) return false;
            var ext = Path.GetExtension(filePath);
            return string.Equals(ext, ".xls", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(ext, ".xlsx", StringComparison.OrdinalIgnoreCase);
        }

        public ParseResult Parse(string filePath)
        {
            IWorkbook wb;
            try
            {
                using (var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read))
                {
                    // Pick backend by magic bytes: some banks save xlsx content with a .xls name.
                    wb = IsZip(fs) ? (IWorkbook)new XSSFWorkbook(fs) : new HSSFWorkbook(fs);
                }
            }
            catch (Exception ex)
            {
                return ParseResult.FromError("Не удалось открыть Excel-файл: " + ex.Message);
            }

            var errors = new List<ParseError>();
            int sheetCount = wb.NumberOfSheets;
            string firstRowPreview = "";
            if (sheetCount > 0)
            {
                var sheet = wb.GetSheetAt(0);
                var firstRow = sheet.GetRow(sheet.FirstRowNum);
                if (firstRow != null)
                {
                    var parts = new List<string>();
                    for (int i = firstRow.FirstCellNum; i < Math.Min(firstRow.LastCellNum, firstRow.FirstCellNum + 6); i++)
                    {
                        var cell = firstRow.GetCell(i);
                        parts.Add(cell == null ? "" : cell.ToString());
                    }
                    firstRowPreview = string.Join(" | ", parts);
                }
            }

            errors.Add(new ParseError(0, 0,
                "Формат Excel-файла пока не поддерживается специализированным парсером. " +
                "Первая строка: " + firstRowPreview,
                Path.GetFileName(filePath)));

            return new ParseResult { Errors = errors.ToArray() };
        }

        private static bool IsZip(FileStream fs)
        {
            var head = new byte[4];
            int read = fs.Read(head, 0, head.Length);
            fs.Position = 0;
            return read >= 4 && head[0] == 0x50 && head[1] == 0x4B &&
                   head[2] == 0x03 && head[3] == 0x04;
        }
    }
}
