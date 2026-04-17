using System;
using System.Collections.Generic;
using System.IO;
using NPOI.SS.UserModel;
using Parser.Core.Models;

namespace Parser.Core.Parsers
{
    // NEWLIN_1.xls: sheet "Page 1", sparse columns, only the counterparty
    // side is reported. Column indexes:
    //   1 №   2 Дата   3 № док   4 БИН/ИИН   6 БИК   7 Банк корр.
    //   10 Счет корр.   13 Корреспондент   18 Дебет   19 Кредит   21 Назначение
    public class NewLineXlsParser : IParser
    {
        private const string SheetName = "Page 1";

        public string Name => "Excel (NewLine / Page 1)";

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
                    if (!string.Equals(wb.GetSheetName(i), SheetName, StringComparison.OrdinalIgnoreCase))
                        continue;
                    var sh = wb.GetSheetAt(i);
                    if (FindHeaderRow(sh) >= 0) return true;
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
                return ParseResult.FromError("Не найдена строка заголовка для NEWLIN-формата");

            var payments = new List<Payment>();
            var errors = new List<ParseError>();
            var source = Path.GetFileName(filePath);

            for (int r = headerRow + 1; r <= sheet.LastRowNum; r++)
            {
                var row = sheet.GetRow(r);
                if (row == null) continue;

                var idx = ExcelUtil.Cell(sheet, r, 1);
                if (string.IsNullOrWhiteSpace(idx)) continue;
                if (!char.IsDigit(idx.Trim()[0])) continue;

                try
                {
                    var debit = ExcelUtil.ReadAmount(row.GetCell(18));
                    var credit = ExcelUtil.ReadAmount(row.GetCell(19));

                    var cp = new Counterparty
                    {
                        Name = ExcelUtil.Cell(sheet, r, 13),
                        Bin = ExcelUtil.Cell(sheet, r, 4),
                        Bik = ExcelUtil.Cell(sheet, r, 6),
                        Iik = ExcelUtil.Cell(sheet, r, 10),
                        BankName = ExcelUtil.Cell(sheet, r, 7)
                    };

                    var payment = new Payment
                    {
                        OperationDate = ExcelUtil.ReadDate(row.GetCell(2)),
                        DocumentNumber = ExcelUtil.Cell(sheet, r, 3),
                        Debit = debit,
                        Credit = credit,
                        Purpose = ExcelUtil.Cell(sheet, r, 21)
                    };
                    payment.DocumentDate = payment.OperationDate;

                    // Counterparty sits on the receiver side when money goes out,
                    // otherwise on the payer side.
                    if (debit.HasValue && !credit.HasValue)
                        payment.Recipient = cp;
                    else
                        payment.Payer = cp;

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
                var c1 = (ExcelUtil.Cell(sheet, r, 1) ?? "").Trim();
                var c2 = (ExcelUtil.Cell(sheet, r, 2) ?? "").Trim();
                var c3 = (ExcelUtil.Cell(sheet, r, 3) ?? "").Trim();
                var c18 = (ExcelUtil.Cell(sheet, r, 18) ?? "").Trim();
                if (string.Equals(c1, "№", StringComparison.OrdinalIgnoreCase) &&
                    c2.IndexOf("Дата", StringComparison.OrdinalIgnoreCase) >= 0 &&
                    c3.IndexOf("док", StringComparison.OrdinalIgnoreCase) >= 0 &&
                    c18.IndexOf("Дебет", StringComparison.OrdinalIgnoreCase) >= 0)
                    return r;
            }
            return -1;
        }
    }
}
