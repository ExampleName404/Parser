using Parser.Core.Models;

namespace Parser.Core
{
    public interface IParser
    {
        string Name { get; }

        bool CanParse(string filePath);

        ParseResult Parse(string filePath);
    }
}
