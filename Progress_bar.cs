using System;
using System.Threading;
using System.Windows.Threading;

namespace SummaBarcodeCreater
{
    public sealed class Progress_bar
    {
        public Progress win;
        Thread thread;
        public void Progress(object app)
        {
            using (var ready = new ManualResetEventSlim())
            {
                Exception error = null;
                thread = new Thread(() =>
                {
                    try
                    {
                        win = new Progress(app);
                        win.Closed += (s, e) => Dispatcher.CurrentDispatcher.BeginInvokeShutdown(DispatcherPriority.Background);
                        win.Show();
                        win.Dispatcher.Invoke(() => { }, DispatcherPriority.Render);
                        ready.Set();
                        Dispatcher.Run();
                    }
                    catch (Exception ex) { error = ex; ready.Set(); }
                });
                thread.SetApartmentState(ApartmentState.STA);
                thread.IsBackground = true;
                thread.Start();
                ready.Wait();
                if (error != null) throw new InvalidOperationException("Не удалось открыть окно прогресса.", error);
            }
        }
        public void ShowMessage(string text, string caption = "Добавление меток и экспорт plt")
        { Progress_stop(); System.Windows.MessageBox.Show(text, caption); }
        public void Progress_stop()
        {
            var window = win;
            if (window != null && !window.Dispatcher.HasShutdownStarted)
                window.Dispatcher.Invoke(() => { window.Close(); win = null; });
        }
    }
}