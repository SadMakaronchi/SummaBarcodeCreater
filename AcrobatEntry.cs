using System;
using System.Globalization;

namespace SummaBarcodeCreater
{
    // ExecuteInDefaultAppDomain requires a static int method with one string argument.
    public static class AcrobatEntry
    {
        public static int Invoke(string command)
        {
            try
            {
                if (command == "settings")
                {
                    new Settings_win().Start(null);
                    return 0;
                }
                var args = command.Split('|');
                if ((args.Length != 4 && args.Length != 5) || args[0] != "run" ||
                    !int.TryParse(args[2], NumberStyles.None, CultureInfo.InvariantCulture, out int page))
                    throw new ArgumentException("Некорректная команда Acrobat.");
                var request = new PdfPageRequest { FilePath = args[1], PageIndex = page, DocumentName = args.Length == 5 ? args[4] : null };
                new Entry().Begin(request);
                System.IO.File.WriteAllText(args[3], request.ResultPath, System.Text.Encoding.Unicode);
                return 0;
            }
            catch (Exception ex)
            {
                System.Windows.MessageBox.Show(ex.Message, "Summa", System.Windows.MessageBoxButton.OK,
                    System.Windows.MessageBoxImage.Warning);
                return 1;
            }
        }
    }
}