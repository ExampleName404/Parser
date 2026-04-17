using System.Collections.Generic;
using System.Linq;

namespace Parser.Core.Models
{
    public class ParseResult
    {
        public Payment[] Payments { get; set; } = new Payment[0];
        public ParseError[] Errors { get; set; } = new ParseError[0];

        public string ParserName { get; set; }
        public string SourceFile { get; set; }

        public bool HasErrors => Errors != null && Errors.Length > 0;
        public bool HasPayments => Payments != null && Payments.Length > 0;

        public static ParseResult Empty(string parserName, string source) =>
            new ParseResult { ParserName = parserName, SourceFile = source };

        public static ParseResult FromPayments(IEnumerable<Payment> payments, IEnumerable<ParseError> errors = null) =>
            new ParseResult
            {
                Payments = (payments ?? Enumerable.Empty<Payment>()).ToArray(),
                Errors = (errors ?? Enumerable.Empty<ParseError>()).ToArray()
            };

        public static ParseResult FromError(string message, int row = 0, int column = 0, string raw = null) =>
            new ParseResult
            {
                Errors = new[] { new ParseError(row, column, message, raw) }
            };
    }
}
