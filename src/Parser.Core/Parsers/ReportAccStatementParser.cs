using System;
using System.Collections.Generic;
using System.IO;
using NPOI.SS.UserModel;
using Parser.Core.Models;

namespace Parser.Core.Parsers
{
    // Covers Bank RBK (.xlsx) and ForteBank (.xls); both export the
    // "report_acc_statement" sheet with columns:
    //   № | Дата | Номер документа | Отправитель | Получатель | Дебет | Кредит | Назначение
    public class ReportAccStatementParser : IParser
    {
        private const string SheetName = "report_acc_statement";

        public string Name => "Excel (report_acc_statement)";

        public bool CanParse(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath)) return false;
            var ext = Path.GetExtension(filePath);
            if (!string.Equals(ext, ".xls", StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(ext, ".xlsx", StringComparison.OrdinalIgnoreCase))
                return false;

            try
            {
                var wb = ExcelUtil.OpenWorkbook(filePath);
                for (int i = 0; i < wb.NumberOfSheets; i++)
                {
                    if (string.Equals(wb.GetSheetName(i), SheetName, StringComparison.OrdinalIgnoreCase))
                        return true;
                }
            }
            catch { }
            return false;
        }

        public ParseResult Parse(string filePath)
        {
            IWorkbook wb;
            try { wb = ExcelUtil.OpenWorkbook(filePath); }
            catch (Exception ex)
            {
                return ParseResult.FromError("Не удалось открыть Excel-файл: " + ex.Message);
            }

            ISheet sheet = null;
            for (int i = 0; i < wb.NumberOfSheets; i++)
            {
                if (string.Equals(wb.GetSheetName(i), SheetName, StringComparison.OrdinalIgnoreCase))
                {
                    sheet = wb.GetSheetAt(i);
                    break;
                }
            }
            if (sheet == null)
                return ParseResult.FromError("Лист '" + SheetName + "' не найден");

            int headerRow = FindHeaderRow(sheet);
            if (headerRow < 0)
                return ParseResult.FromError("Не найдена строка заголовка (ожидались колонки '№', 'Дата', 'Дебет')");

            var payments = new List<Payment>();
            var errors = new List<ParseError>();
            var source = Path.GetFileName(filePath);

            for (int r = headerRow + 1; r <= sheet.LastRowNum; r++)
            {
                var row = sheet.GetRow(r);
                if (row == null) continue;

                var numRaw = ExcelUtil.Cell(sheet, r, 0);
                if (string.IsNullOrWhiteSpace(numRaw)) continue;
                if (!char.IsDigit(numRaw.Trim()[0])) continue;

                try
                {
                    var payment = new Payment
                    {
                        OperationDate = ExcelUtil.ReadDate(row.GetCell(1)),
                        DocumentNumber = ExcelUtil.Cell(sheet, r, 2),
                        Payer = ExcelUtil.ParseCounterpartyBlock(ExcelUtil.Cell(sheet, r, 3)),
                        Recipient = ExcelUtil.ParseCounterpartyBlock(ExcelUtil.Cell(sheet, r, 4)),
                        Debit = ExcelUtil.ReadAmount(row.GetCell(5)),
                        Credit = ExcelUtil.ReadAmount(row.GetCell(6)),
                        Purpose = ExcelUtil.Cell(sheet, r, 7)
                    };
                    payment.DocumentDate = payment.OperationDate;
                    payments.Add(payment);
                }
                catch (Exception ex)
                {
                    errors.Add(new ParseError(r + 1, 0,
                        "Не удалось разобрать строку: " + ex.Message, source));
                }
            }

            return new ParseResult
            {
                Payments = payments.ToArray(),
                Errors = errors.ToArray()
            };
        }

        private static int FindHeaderRow(ISheet sheet)
        {
            for (int r = sheet.FirstRowNum; r <= Math.Min(sheet.LastRowNum, sheet.FirstRowNum + 40); r++)
            {
                var a = ExcelUtil.Cell(sheet, r, 0);
                var f = ExcelUtil.Cell(sheet, r, 5);
                var g = ExcelUtil.Cell(sheet, r, 6);
                if (string.Equals((a ?? "").Trim(), "№", StringComparison.OrdinalIgnoreCase) &&
                    (f ?? "").IndexOf("Дебет", StringComparison.OrdinalIgnoreCase) >= 0 &&
                    (g ?? "").IndexOf("Кредит", StringComparison.OrdinalIgnoreCase) >= 0)
                    return r;
            }
            return -1;
        }
    }
}
