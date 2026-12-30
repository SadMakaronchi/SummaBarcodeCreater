namespace SummaBarcodeCreater
{
    // PageIndex starts at zero. Acrobat supplies a saved PDF snapshot.
    public sealed class PdfPageRequest
    {
        public string FilePath { get; set; }
        public string DocumentName { get; set; }
        public int PageIndex { get; set; }
        public bool CorelExport { get; set; }
        public string ResultPath { get; internal set; }
    }
}