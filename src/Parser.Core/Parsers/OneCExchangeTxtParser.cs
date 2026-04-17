using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using Parser.Core.Models;

namespace Parser.Core.Parsers
{
    public class OneCExchangeTxtParser : IParser
    {
        private const string FormatMarker = "1CClientBankExchange";

        public string Name => "1C Client-Bank TXT";

        public bool CanParse(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath)) return false;
            if (!string.Equals(Path.GetExtension(filePath), ".txt",
                    StringComparison.OrdinalIgnoreCase)) return false;

            try
            {
                var firstLine = ReadFirstLine(filePath);
                return firstLine != null &&
                       firstLine.IndexOf(FormatMarker, StringComparison.OrdinalIgnoreCase) >= 0;
            }
            catch
            {
                return false;
            }
        }

        public ParseResult Parse(string filePath)
        {
            var errors = new List<ParseError>();
            string[] lines;
            try
            {
                lines = ReadAllLinesDetectEncoding(filePath);
            }
            catch (Exception ex)
            {
                return ParseResult.FromError("Не удалось прочитать файл: " + ex.Message);
            }

            if (lines.Length == 0 ||
                lines[0].IndexOf(FormatMarker, StringComparison.OrdinalIgnoreCase) < 0)
            {
                errors.Add(new ParseError(1, 0,
                    "Файл не похож на формат 1CClientBankExchange", lines.Length > 0 ? lines[0] : null));
                return new ParseResult { Errors = errors.ToArray() };
            }

            var payments = new List<Payment>();
            Payment current = null;
            int sectionStartRow = 0;

            for (int i = 1; i < lines.Length; i++)
            {
                var raw = lines[i];
                var row = i + 1;
                var line = raw.Trim();
                if (line.Length == 0) continue;

                var keyUpper = line.ToUpperInvariant();

                if (keyUpper == "СЕКЦИЯРАСЧСЧЕТ" || keyUpper == "КОНЕЦРАСЧСЧЕТ" ||
                    keyUpper == "КОНЕЦФАЙЛА" || keyUpper == "1CCLIENTBANKEXCHANGE")
                    continue;

                // Colvir nests СекцияДокумент=ПлатежноеПоручение inside an outer
                // document section. Treat the inner one as part of the current payment.
                if (keyUpper.StartsWith("СЕКЦИЯДОКУМЕНТ", StringComparison.Ordinal))
                {
                    if (current == null)
                    {
                        current = new Payment();
                        sectionStartRow = row;
                    }
                    continue;
                }

                if (keyUpper.StartsWith("КОНЕЦДОКУМЕНТА", StringComparison.Ordinal))
                {
                    if (current != null)
                    {
                        ValidatePayment(current, sectionStartRow, errors);
                        payments.Add(current);
                    }
                    current = null;
                    continue;
                }

                if (current == null) continue; // header fields are ignored

                var eq = raw.IndexOf('=');
                if (eq <= 0)
                {
                    errors.Add(new ParseError(row, 0,
                        "Ожидалась пара ключ=значение", raw));
                    continue;
                }

                var key = raw.Substring(0, eq).Trim();
                var value = raw.Substring(eq + 1).Trim();
                if (value.Length >= 2 && value[0] == '"' && value[value.Length - 1] == '"')
                    value = value.Substring(1, value.Length - 2);

                ApplyField(current, key, value, row, errors);
            }

            if (current != null)
            {
                errors.Add(new ParseError(sectionStartRow, 0,
                    "Секция документа не закрыта (КонецДокумента отсутствует)"));
                ValidatePayment(current, sectionStartRow, errors);
                payments.Add(current);
            }

            return ParseResult.FromPayments(payments, errors);
        }

        private static void ApplyField(Payment p, string key, string value, int row, List<ParseError> errors)
        {
            var k = key.ToUpperInvariant();
            switch (k)
            {
                case "НОМЕРДОКУМЕНТА":
                    p.DocumentNumber = value;
                    break;
                case "ДАТАОПЕРАЦИИ":
                    p.OperationDate = ParseDate(value, row, "ДатаОперации", errors);
                    break;
                case "ДАТАДОКУМЕНТА":
                    p.DocumentDate = ParseDate(value, row, "ДатаДокумента", errors);
                    break;
                case "ДАТАВАЛЮТИРОВАНИЯ":
                    if (p.OperationDate == null)
                        p.OperationDate = ParseDate(value, row, "ДатаВалютирования", errors);
                    break;
                case "СУММАРАСХОД":
                    p.Debit = ParseAmount(value, row, "СуммаРасход", errors);
                    break;
                case "СУММАПРИХОД":
                    p.Credit = ParseAmount(value, row, "СуммаПриход", errors);
                    break;
                case "СУММА":
                    if (p.Debit == null && p.Credit == null)
                        p.Debit = ParseAmount(value, row, "Сумма", errors);
                    break;
                case "ВАЛЮТА":
                    p.Currency = value;
                    break;

                case "ПЛАТЕЛЬЩИКНАИМЕНОВАНИЕ":
                    p.Payer.Name = value; break;
                case "ПЛАТЕЛЬЩИКБИН_ИИН":
                case "ПЛАТЕЛЬЩИКРНН":
                    if (string.IsNullOrEmpty(p.Payer.Bin)) p.Payer.Bin = value; break;
                case "ПЛАТЕЛЬЩИКИИК":
                    p.Payer.Iik = value; break;
                case "ПЛАТЕЛЬЩИКБИК":
                case "ПЛАТЕЛЬЩИКБАНКБИК":
                    p.Payer.Bik = value; break;
                case "ПЛАТЕЛЬЩИКБАНКНАИМЕНОВАНИЕ":
                    p.Payer.BankName = value; break;

                case "ПОЛУЧАТЕЛЬНАИМЕНОВАНИЕ":
                    p.Recipient.Name = value; break;
                case "ПОЛУЧАТЕЛЬБИН_ИИН":
                case "ПОЛУЧАТЕЛЬРНН":
                    if (string.IsNullOrEmpty(p.Recipient.Bin)) p.Recipient.Bin = value; break;
                case "ПОЛУЧАТЕЛЬИИК":
                    p.Recipient.Iik = value; break;
                case "ПОЛУЧАТЕЛЬБИК":
                case "ПОЛУЧАТЕЛЬБАНКБИК":
                    p.Recipient.Bik = value; break;
                case "ПОЛУЧАТЕЛЬБАНКНАИМЕНОВАНИЕ":
                    p.Recipient.BankName = value; break;

                case "НАЗНАЧЕНИЕПЛАТЕЖА":
                    p.Purpose = value; break;
                case "КОДНАЗНАЧЕНИЯПЛАТЕЖА":
                case "КОДНАЗНАЧЕНИЕПЛАТЕЖА":
                    p.PurposeCode = value; break;
            }
        }

        private static DateTime? ParseDate(string value, int row, string field, List<ParseError> errors)
        {
            if (string.IsNullOrWhiteSpace(value))
            {
                errors.Add(new ParseError(row, 0, "Пустое значение поля " + field, value));
                return null;
            }
            var formats = new[] { "dd.MM.yyyy", "d.M.yyyy", "yyyy-MM-dd", "dd/MM/yyyy" };
            if (DateTime.TryParseExact(value, formats, CultureInfo.InvariantCulture,
                    DateTimeStyles.None, out var parsed)) return parsed;
            if (DateTime.TryParse(value, CultureInfo.InvariantCulture,
                    DateTimeStyles.None, out parsed)) return parsed;

            errors.Add(new ParseError(row, 0,
                "Некорректная дата в поле " + field, value));
            return null;
        }

        private static decimal? ParseAmount(string value, int row, string field, List<ParseError> errors)
        {
            if (string.IsNullOrWhiteSpace(value))
            {
                errors.Add(new ParseError(row, 0, "Пустое значение поля " + field, value));
                return null;
            }
            var normalized = value.Replace(" ", "").Replace("\u00A0", "").Replace(",", ".");
            if (decimal.TryParse(normalized, NumberStyles.Any, CultureInfo.InvariantCulture, out var d))
                return d;

            errors.Add(new ParseError(row, 0,
                "Некорректная сумма в поле " + field, value));
            return null;
        }

        private static void ValidatePayment(Payment p, int row, List<ParseError> errors)
        {
            if (p.OperationDate == null && p.DocumentDate == null)
                errors.Add(new ParseError(row, 0, "Документ без даты операции и даты документа"));
            if (p.Debit == null && p.Credit == null)
                errors.Add(new ParseError(row, 0, "Документ без суммы"));
            if (string.IsNullOrWhiteSpace(p.DocumentNumber))
                errors.Add(new ParseError(row, 0, "Документ без номера"));
        }

        private static string ReadFirstLine(string filePath)
        {
            var encoding = DetectEncoding(filePath);
            using (var reader = new StreamReader(filePath, encoding, detectEncodingFromByteOrderMarks: true))
                return reader.ReadLine();
        }

        private static string[] ReadAllLinesDetectEncoding(string filePath)
        {
            var encoding = DetectEncoding(filePath);
            using (var reader = new StreamReader(filePath, encoding, detectEncodingFromByteOrderMarks: true))
            {
                var lines = new List<string>();
                string line;
                while ((line = reader.ReadLine()) != null) lines.Add(line);
                return lines.ToArray();
            }
        }

        /// <summary>
        /// Heuristic: read raw bytes, try UTF-8 strict, fall back to Windows-1251.
        /// Bank exports come in either encoding depending on vendor.
        /// </summary>
        private static Encoding DetectEncoding(string filePath)
        {
            var bytes = File.ReadAllBytes(filePath);
            if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
                return new UTF8Encoding(true);

            try
            {
                var strictUtf8 = new UTF8Encoding(false, throwOnInvalidBytes: true);
                strictUtf8.GetString(bytes);
                return new UTF8Encoding(false);
            }
            catch (DecoderFallbackException)
            {
                // Requires the CodePages provider on .NET Core; on net472 CP1251 is built in.
                return Encoding.GetEncoding(1251);
            }
        }
    }
}
