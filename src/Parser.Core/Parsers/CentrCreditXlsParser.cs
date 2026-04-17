using System;
using System.Collections.Generic;
using System.IO;
using NPOI.SS.UserModel;
using Parser.Core.Models;

namespace Parser.Core.Parsers
{
    // Bank ЦентрКредит "Выписка" sheet (ВСС.xls, Б21*.xls, "Выписка с ...").
    // Columns:
    //   0 № п/п  1 Дата  2 БИК корр-та  3 ИИК корр-та  4 БИН отправителя
    //   5 Корреспондент  6 БИН получателя  7 Дебет  8 Кредит  9 КНП
    //   10 Банк корр.  11 Назначение
    // Direction is inferred from Debit/Credit and cross-checked against the
    // client BIN parsed out of the header section.
    public class CentrCreditXlsParser : IParser
    {
        private const string SheetName = "Выписка";

        public string Name => "Excel (Bank ЦентрКредит / Выписка)";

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
                return ParseResult.FromError("Не найдена строка заголовка формата Bank ЦентрКредит");

            var client = ReadClientInfo(sheet, headerRow);

            var payments = new List<Payment>();
            var errors = new List<ParseError>();
            var source = Path.GetFileName(filePath);

            for (int r = headerRow + 1; r <= sheet.LastRowNum; r++)
            {
                var row = sheet.GetRow(r);
                if (row == null) continue;

                var numRaw = ExcelUtil.Cell(sheet, r, 0);
                if (string.IsNullOrWhiteSpace(numRaw)) continue;

                try
                {
                    var date = ExcelUtil.ReadDate(row.GetCell(1));
                    var debit = ExcelUtil.ReadAmount(row.GetCell(7));
                    var credit = ExcelUtil.ReadAmount(row.GetCell(8));
                    if (!date.HasValue && !debit.HasValue && !credit.HasValue) continue;

                    var senderBin = (ExcelUtil.Cell(sheet, r, 4) ?? "").Trim();
                    var receiverBin = (ExcelUtil.Cell(sheet, r, 6) ?? "").Trim();

                    var counterparty = new Counterparty
                    {
                        Name = ExcelUtil.Cell(sheet, r, 5),
                        Bik = ExcelUtil.Cell(sheet, r, 2),
                        Iik = ExcelUtil.Cell(sheet, r, 3),
                        BankName = ExcelUtil.Cell(sheet, r, 10)
                    };

                    bool clientIsSender;
                    if (!string.IsNullOrEmpty(client.Bin) &&
                        string.Equals(client.Bin, senderBin, StringComparison.Ordinal))
                        clientIsSender = true;
                    else if (!string.IsNullOrEmpty(client.Bin) &&
                             string.Equals(client.Bin, receiverBin, StringComparison.Ordinal))
                        clientIsSender = false;
                    else
                        clientIsSender = debit.HasValue;

                    Counterparty payer, recipient;
                    if (clientIsSender)
                    {
                        counterparty.Bin = receiverBin;
                        payer = CloneClient(client);
                        recipient = counterparty;
                    }
                    else
                    {
                        counterparty.Bin = senderBin;
                        payer = counterparty;
                        recipient = CloneClient(client);
                    }

                    payments.Add(new Payment
                    {
                        OperationDate = date,
                        DocumentDate = date,
                        DocumentNumber = numRaw,
                        Debit = debit,
                        Credit = credit,
                        Purpose = ExcelUtil.Cell(sheet, r, 11),
                        PurposeCode = ExcelUtil.Cell(sheet, r, 9),
                        Payer = payer,
                        Recipient = recipient
                    });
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
            for (int r = sheet.FirstRowNum; r <= Math.Min(sheet.LastRowNum, sheet.FirstRowNum + 30); r++)
            {
                var c0 = (ExcelUtil.Cell(sheet, r, 0) ?? "").Trim();
                var c7 = (ExcelUtil.Cell(sheet, r, 7) ?? "").Trim();
                var c8 = (ExcelUtil.Cell(sheet, r, 8) ?? "").Trim();
                if (c0.IndexOf("№", StringComparison.OrdinalIgnoreCase) >= 0 &&
                    c7.IndexOf("Дебет", StringComparison.OrdinalIgnoreCase) >= 0 &&
                    c8.IndexOf("Кредит", StringComparison.OrdinalIgnoreCase) >= 0)
                    return r;
            }
            return -1;
        }

        private static Counterparty ReadClientInfo(ISheet sheet, int headerRow)
        {
            var client = new Counterparty();
            for (int r = sheet.FirstRowNum; r < headerRow; r++)
            {
                var c0 = ExcelUtil.Cell(sheet, r, 0);
                if (!string.IsNullOrEmpty(c0))
                {
                    TryFillFromLabel(c0, "Клиент", v => { if (string.IsNullOrEmpty(client.Name)) client.Name = v; });
                    TryFillFromLabel(c0, "ИИН / БИН", v => { if (string.IsNullOrEmpty(client.Bin)) client.Bin = v; });
                    TryFillFromLabel(c0, "БИН / ИИН", v => { if (string.IsNullOrEmpty(client.Bin)) client.Bin = v; });
                    TryFillFromLabel(c0, "Банк", v => { if (string.IsNullOrEmpty(client.BankName)) client.BankName = v; });
                    TryFillFromLabel(c0, "ИИК", v => { if (string.IsNullOrEmpty(client.Iik)) client.Iik = v; });
                    TryFillFromLabel(c0, "ЖСК", v => { if (string.IsNullOrEmpty(client.Iik)) client.Iik = v; });
                }
                var c5 = ExcelUtil.Cell(sheet, r, 5);
                if (!string.IsNullOrEmpty(c5))
                {
                    TryFillFromLabel(c5, "БИК", v => { if (string.IsNullOrEmpty(client.Bik)) client.Bik = v; });
                    TryFillFromLabel(c5, "БСК", v => { if (string.IsNullOrEmpty(client.Bik)) client.Bik = v; });
                }
            }
            return client;
        }

        private static Counterparty CloneClient(Counterparty c)
        {
            return new Counterparty
            {
                Name = c.Name,
                Bin = c.Bin,
                Iik = c.Iik,
                Bik = c.Bik,
                BankName = c.BankName
            };
        }

        private static void TryFillFromLabel(string text, string marker, Action<string> apply)
        {
            var idx = text.IndexOf(marker, StringComparison.OrdinalIgnoreCase);
            if (idx < 0) return;
            var tail = text.Substring(idx + marker.Length);
            var colon = tail.IndexOf(':');
            if (colon < 0) return;
            var value = tail.Substring(colon + 1).Trim();
            if (string.IsNullOrEmpty(value)) return;
            apply(value);
        }
    }
}
