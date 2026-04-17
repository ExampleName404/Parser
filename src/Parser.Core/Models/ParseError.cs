namespace Parser.Core.Models
{
    public class ParseError
    {
        public int Row { get; set; }
        public int Column { get; set; }
        public string Message { get; set; }
        public string RawValue { get; set; }

        public ParseError() { }

        public ParseError(int row, int column, string message, string rawValue = null)
        {
            Row = row;
            Column = column;
            Message = message;
            RawValue = rawValue;
        }

        public override string ToString()
        {
            return $"[row {Row}, col {Column}] {Message}" +
                   (string.IsNullOrEmpty(RawValue) ? "" : $" (raw: '{RawValue}')");
        }
    }
}
