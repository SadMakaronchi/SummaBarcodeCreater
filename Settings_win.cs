using System;
using System.IO;
using System.Threading;
using System.Windows;
using System.Windows.Threading;
using Microsoft.WindowsAPICodePack.Dialogs;

namespace SummaBarcodeCreater
{
    public sealed class Settings_win
    {
        public void Start(object app)
        {
            var thread = new Thread(() =>
            {
                try
                {
                    var settings = new Settings_define().Get_settings();
                    var dialog = new CommonOpenFileDialog
                    {
                        IsFolderPicker = true,
                        Title = "Выберите папку для сохранения файла резки в формате plt"
                    };
                    if (Directory.Exists(settings.path_plt)) dialog.InitialDirectory = settings.path_plt;
                    var win = new MainWindow(app, dialog);
                    var events = CorelThemeEvents.Subscribe(app, win);
                    win.Closed += (s, e) =>
                    {
                        events?.Dispose();
                        dialog.Dispose();
                        Dispatcher.CurrentDispatcher.BeginInvokeShutdown(DispatcherPriority.Background);
                    };
                    win.Show();
                    Dispatcher.Run();
                }
                catch (Exception ex) 
                { 
                    MessageBox.Show(ex.ToString(), "Summa"); 
                }
            });
            thread.SetApartmentState(ApartmentState.STA);
            thread.IsBackground = true;
            thread.Start();
        }
    }
}