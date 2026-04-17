using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using ClosedXML.Excel;
using Parser.Core.Models;

namespace Parser.Core.Parsers
{
    /// <summary>
    /// Parses Halyk Bank Excel statements (.xlsx) into Payments.
    /// Expected layout: a metadata header followed by a table with columns
    /// Дата валютирования | Номер документа | БИК | Банк контрагента |
    /// Контрагент | БИН контрагента | Счет контрагента | Дебет | Кредит | Назначение платежа
    /// </summary>
    public class HalykXlsxParser : IParser
    {
        private static readonly string[] RequiredHeaders =
        {
            "Дата валютирования", "Номер документа", "Дебет", "Кредит", "Назначение"
        };

        public string Name => "Halyk Bank XLSX";

        public bool CanParse(string filePath)
        {
            if (!IsXlsx(filePath)) return false;
            try
            {
                using (var wb = new XLWorkbook(filePath))
                {
                    var ws = wb.Worksheet(1);
                    var bankCell = FindCell(ws, "Банк");
                    if (bankCell == null) return false;

                    var bankName = ws.Cell(bankCell.Address.RowNumber, bankCell.Address.ColumnNumber + 1)
                        .GetString();
                    return bankName != null &&
                           bankName.IndexOf("Народный", StringComparison.OrdinalIgnoreCase) >= 0;
                }
            }
            catch
            {
                return false;
            }
        }

        public ParseResult Parse(string filePath)
        {
            var errors = new List<ParseError>();
            var payments = new List<Payment>();

            using (var wb = new XLWorkbook(filePath))
            {
                var ws = wb.Worksheet(1);
                var headerRow = FindHeaderRow(ws);
                if (headerRow <= 0)
                {
                    errors.Add(new ParseError(0, 0, "Не найдена строка заголовков таблицы операций"));
                    return new ParseResult { Errors = errors.ToArray() };
                }

                var cols = MapColumns(ws, headerRow);

                var lastRow = ws.LastRowUsed()?.RowNumber() ?? headerRow;
                for (int r = headerRow + 1; r <= lastRow; r++)
                {
                    if (IsRowEmpty(ws, r, cols)) continue;
                    if (IsFooterRow(ws, r)) break;

                    var p = new Payment();

                    p.OperationDate = ReadDate(ws, r, cols, "Дата валютирования", errors);
                    p.DocumentDate = p.OperationDate;
                    p.DocumentNumber = ReadString(ws, r, cols, "Номер документа");
                    p.Debit = ReadAmount(ws, r, cols, "Дебет", errors);
                    p.Credit = ReadAmount(ws, r, cols, "Кредит", errors);
                    p.Purpose = ReadString(ws, r, cols, "Назначение");
                    p.Currency = "KZT";

                    // Halyk puts counterparty into one set of columns regardless of
                    // direction; place it on the side opposite to the debit/credit.
                    var counterpartyName = ReadString(ws, r, cols, "Контрагент");
                    var counterpartyBin = ReadString(ws, r, cols, "БИН контрагента");
                    var counterpartyIik = ReadString(ws, r, cols, "Счет контрагента");
                    var counterpartyBik = ReadString(ws, r, cols, "БИК банка контрагента");
                    var counterpartyBank = ReadString(ws, r, cols, "Банк контрагента");

                    var cp = new Counterparty
                    {
                        Name = counterpartyName,
                        Bin = counterpartyBin,
                        Iik = counterpartyIik,
                        Bik = counterpartyBik,
                        BankName = counterpartyBank
                    };

                    if (p.Debit.HasValue && p.Debit.Value != 0)
                        p.Recipient = cp;
                    else
                        p.Payer = cp;

                    if (p.DocumentNumber == null && p.Debit == null && p.Credit == null)
                        continue;

                    payments.Add(p);
                }
            }

            return ParseResult.FromPayments(payments, errors);
        }

        private static bool IsXlsx(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath)) return false;
            return string.Equals(Path.GetExtension(filePath), ".xlsx",
                StringComparison.OrdinalIgnoreCase);
        }

        private static IXLCell FindCell(IXLWorksheet ws, string text)
        {
            foreach (var cell in ws.CellsUsed())
            {
                if (string.Equals(cell.GetString()?.Trim(), text, StringComparison.OrdinalIgnoreCase))
                    return cell;
            }
            return null;
        }

        private static int FindHeaderRow(IXLWorksheet ws)
        {
            foreach (var row in ws.RowsUsed())
            {
                int hits = 0;
                foreach (var cell in row.CellsUsed())
                {
                    var v = cell.GetString()?.Trim();
                    foreach (var header in RequiredHeaders)
                        if (!string.IsNullOrEmpty(v) &&
                            v.IndexOf(header, StringComparison.OrdinalIgnoreCase) >= 0)
                        { hits++; break; }
                }
                if (hits >= 3) return row.RowNumber();
            }
            return -1;
        }

        private static Dictionary<string, int> MapColumns(IXLWorksheet ws, int headerRow)
        {
            var map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var row = ws.Row(headerRow);
            foreach (var cell in row.CellsUsed())
            {
                var v = cell.GetString()?.Trim();
                if (string.IsNullOrEmpty(v)) continue;
                if (!map.ContainsKey(v)) map[v] = cell.Address.ColumnNumber;
            }
            return map;
        }

        private static bool IsRowEmpty(IXLWorksheet ws, int row, Dictionary<string, int> cols)
        {
            foreach (var col in cols.Values)
            {
                if (!string.IsNullOrWhiteSpace(ws.Cell(row, col).GetString())) return false;
            }
            return true;
        }

        private static bool IsFooterRow(IXLWorksheet ws, int row)
        {
            var first = ws.Cell(row, 1).GetString()?.Trim() ?? "";
            return first.StartsWith("Исходящий", StringComparison.OrdinalIgnoreCase) ||
                   first.StartsWith("Итого", StringComparison.OrdinalIgnoreCase);
        }

        private static string ReadString(IXLWorksheet ws, int row, Dictionary<string, int> cols, string keyFragment)
        {
            var col = ResolveColumn(cols, keyFragment);
            if (col < 0) return null;
            var s = ws.Cell(row, col).GetString()?.Trim();
            return string.IsNullOrEmpty(s) ? null : s;
        }

        private static DateTime? ReadDate(IXLWorksheet ws, int row, Dictionary<string, int> cols, string key, List<ParseError> errors)
        {
            var col = ResolveColumn(cols, key);
            if (col < 0) return null;
            var cell = ws.Cell(row, col);
            if (cell.DataType == XLDataType.DateTime)
                return cell.GetDateTime();
            var raw = cell.GetString()?.Trim();
            if (string.IsNullOrEmpty(raw)) return null;
            if (DateTime.TryParseExact(raw, new[] { "dd.MM.yyyy", "yyyy-MM-dd", "d.M.yyyy" },
                    CultureInfo.InvariantCulture, DateTimeStyles.None, out var dt)) return dt;
            if (DateTime.TryParse(raw, CultureInfo.InvariantCulture, DateTimeStyles.None, out dt))
                return dt;
            errors.Add(new ParseError(row, col, "Некорректная дата (" + key + ")", raw));
            return null;
        }

        private static decimal? ReadAmount(IXLWorksheet ws, int row, Dictionary<string, int> cols, string key, List<ParseError> errors)
        {
            var col = ResolveColumn(cols, key);
            if (col < 0) return null;
            var cell = ws.Cell(row, col);
            if (cell.IsEmpty()) return null;
            if (cell.DataType == XLDataType.Number)
            {
                var n = cell.GetDouble();
                if (n == 0) return null;
                return (decimal)n;
            }
            var raw = cell.GetString()?.Trim();
            if (string.IsNullOrEmpty(raw)) return null;
            var normalized = raw.Replace(" ", "").Replace("\u00A0", "").Replace(",", ".");
            if (decimal.TryParse(normalized, NumberStyles.Any, CultureInfo.InvariantCulture, out var d))
                return d == 0 ? (decimal?)null : d;
            errors.Add(new ParseError(row, col, "Некорректная сумма (" + key + ")", raw));
            return null;
        }

        private static int ResolveColumn(Dictionary<string, int> cols, string keyOrFragment)
        {
            // Exact match first: otherwise "Контрагент" matches
            // "БИК банка контрагента" via substring.
            foreach (var kv in cols)
                if (string.Equals(kv.Key, keyOrFragment, StringComparison.OrdinalIgnoreCase))
                    return kv.Value;
            foreach (var kv in cols)
                if (kv.Key.IndexOf(keyOrFragment, StringComparison.OrdinalIgnoreCase) >= 0)
                    return kv.Value;
            return -1;
        }
    }
}
