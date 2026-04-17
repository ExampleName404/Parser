using System;
using System.Collections.Generic;
using System.IO;
using Parser.Core.Models;
using Parser.Core.Parsers;

namespace Parser.Core
{
    public class ParserService
    {
        private readonly List<IParser> _parsers;

        public ParserService() : this(DefaultParsers()) { }

        public ParserService(IEnumerable<IParser> parsers)
        {
            _parsers = new List<IParser>(parsers);
        }

        public IReadOnlyList<IParser> Parsers => _parsers;

        public ParseResult Parse(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath))
                return ParseResult.FromError("Файл не указан");

            if (!File.Exists(filePath))
                return ParseResult.FromError("Файл не найден: " + filePath);

            foreach (var parser in _parsers)
            {
                bool canParse;
                try
                {
                    canParse = parser.CanParse(filePath);
                }
                catch (Exception ex)
                {
                    canParse = false;
                    // Non-fatal: we just try the next parser.
                    System.Diagnostics.Debug.WriteLine(parser.Name + " CanParse threw: " + ex.Message);
                }

                if (!canParse) continue;

                ParseResult result;
                try
                {
                    result = parser.Parse(filePath) ?? ParseResult.Empty(parser.Name, filePath);
                }
                catch (Exception ex)
                {
                    result = ParseResult.FromError(
                        parser.Name + ": непредвиденная ошибка: " + ex.Message);
                }

                result.ParserName = parser.Name;
                result.SourceFile = filePath;
                return result;
            }

            return new ParseResult
            {
                SourceFile = filePath,
                ParserName = "(none)",
                Errors = new[]
                {
                    new ParseError(0, 0,
                        "Неверный формат файла: ни один парсер не поддерживает его",
                        Path.GetFileName(filePath))
                }
            };
        }

        private static IEnumerable<IParser> DefaultParsers()
        {
            yield return new OneCExchangeTxtParser();
            yield return new HalykXlsxParser();
            yield return new ReportAccStatementParser();
            yield return new CentrCreditXlsParser();
            yield return new NewLineXlsParser();
            yield return new GenericExcelParser();
        }
    }
}
