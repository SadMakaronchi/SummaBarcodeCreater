using System;
using Corel.Interop.VGCore;

namespace SummaBarcodeCreater
{
    internal static class CorelAdapter
    {
        internal static void Start(object app)
        {
            if (!(app is Application corel))
                throw new ArgumentException("Ожидается приложение CorelDRAW или PdfPageRequest.", nameof(app));
            new Macros().StartMacros(corel);
        }
    }

    internal sealed class CorelThemeEvents : IDisposable
    {
        readonly Application app;
        readonly MainWindow window;
        CorelThemeEvents(Application app, MainWindow window)
        {
            this.app = app;
            this.window = window;
            app.OnApplicationEvent += OnEvent;
        }
        internal static IDisposable Subscribe(object app, MainWindow window) =>
            app is Application corel ? new CorelThemeEvents(corel, window) : null;

        void OnEvent(string name, ref object[] parameters)
        {
            if ((name == "WorkspaceChanged" || name == "OnColorSchemeChanged") &&
                !window.Dispatcher.HasShutdownStarted)
                window.Dispatcher.BeginInvoke(new Action(() => window.stylesController.LoadThemeFromPreference()));
        }
        public void Dispose() => app.OnApplicationEvent -= OnEvent;
    }
}