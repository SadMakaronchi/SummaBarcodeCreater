using System.Windows;

namespace SummaBarcodeCreater
{
    public partial class Progress : Window
    {
        public StylesController stylesController;
        public Progress(object app)
        {
            InitializeComponent();
            stylesController = new StylesController(Resources, app);
        }
        public void Window_Loaded(object sender, RoutedEventArgs e) => stylesController.LoadThemeFromPreference();
    }
}