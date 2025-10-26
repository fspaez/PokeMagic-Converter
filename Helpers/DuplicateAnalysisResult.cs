namespace Converter.Helpers
{
    public sealed class DuplicateAnalysisResult
    {
        public Dictionary<string, (string Name, Dictionary<string, int> PerFile)> Repeated { get; } =
            new(StringComparer.OrdinalIgnoreCase);

        public int FilesProcessed { get; set; }
    }
}
