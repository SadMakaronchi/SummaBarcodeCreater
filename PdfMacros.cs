using System;
using SummaAcrobat;

namespace SummaBarcodeCreater
{
    public sealed class PdfMacros
    {
        public void StartMacros(PdfPageRequest page)
        {
            if (page == null) throw new ArgumentNullException(nameof(page));
            var settings = new Settings_define().Get_settings();
            page.ResultPath = Job.Run(page.FilePath, page.PageIndex, settings, PlxExporter.Export, page.CorelExport, page.DocumentName);
        }
    }
}