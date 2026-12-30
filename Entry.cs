using System;

namespace SummaBarcodeCreater
{
    public sealed class Entry
    {
        public void Begin(object app)
        {
            if (app is PdfPageRequest page) { Begin(page); return; }
            CorelAdapter.Start(app);
        }

        public void Begin(PdfPageRequest page)
        {
            if (page == null) throw new ArgumentNullException(nameof(page));
            var progress = new Progress_bar();
            try
            {
                progress.Progress(null);
                new PdfMacros().StartMacros(page);
            }
            finally { progress.Progress_stop(); }
        }
    }
}