using Converter.Model;
using System.Text;
using System.Text.RegularExpressions;

namespace Converter.Helpers
{
    public static class TxtParser
    {
        private static readonly Regex _regex = new(@"^\s*(\d+)\s+(.+?)\s+\(([^)]+)\)\s+([^\s]+)(?:\s+(\*F\*))?\s*$",
                                                   RegexOptions.Compiled);

        public sealed class ParseResult
        {
            public int Total { get; init; }
            public int Converted { get; init; }
            public int Skipped { get; init; }
            public IReadOnlyList<CardRecord> Records { get; init; } = Array.Empty<CardRecord>();
        }

        public static ParseResult ParseLines(IEnumerable<string> lines)
        {
            int total = 0, ok = 0, bad = 0;
            var list = new List<CardRecord>();

            foreach (var raw in lines.Where(l => !string.IsNullOrWhiteSpace(l)))
            {
                total++;
                var line = raw.Trim();
                if (line.StartsWith("#")) continue;

                var m = _regex.Match(line);
                if (!m.Success)
                {
                    var fallback = _regex.Match(CompressSpaces(line));
                    if (!fallback.Success) { bad++; continue; }
                    else m = fallback;
                }

                var cantidadTxt = m.Groups[1].Value.Trim();
                var nombre = m.Groups[2].Value.Trim();
                var expansion = m.Groups[3].Value.Trim();
                var codigoRaw = m.Groups[4].Value.Trim();
                var foil = (m.Groups[5].Success && m.Groups[5].Value.Contains("*F*")) ? "*F*" : "";

                var digits = new string(codigoRaw.Where(char.IsDigit).ToArray());
                var codigo = string.IsNullOrEmpty(digits) ? codigoRaw : digits;

                if (!int.TryParse(cantidadTxt, out var cantidad)) cantidad = 1;
                list.Add(new CardRecord(cantidad, nombre, expansion, codigo, foil));
                ok++;
            }

            return new ParseResult
            {
                Total = total,
                Converted = ok,
                Skipped = bad,
                Records = list
            };
        }

        private static string CompressSpaces(string s)
        {
            var sb = new StringBuilder(s.Length);
            bool prevSpace = false;
            foreach (var ch in s)
            {
                if (char.IsWhiteSpace(ch))
                {
                    if (!prevSpace) sb.Append(' ');
                    prevSpace = true;
                }
                else
                {
                    sb.Append(ch);
                    prevSpace = false;
                }
            }
            return sb.ToString().Trim();
        }
    }
}
