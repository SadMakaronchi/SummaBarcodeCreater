using System.Windows;

namespace SummaBarcodeCreater.MainWindowSet
{
    public class CheckBoxSet
    {
        public MainWindow win;
        public void SubscribeEventCheckbox(MainWindow mainwindow)
        {
            win = mainwindow;
            win.PdfContour.Click += CustomCheck;
        }

        public void CustomCheck(object sender, RoutedEventArgs e) //управление чекбоксами
        {
            

            if (win.PdfContour.IsChecked == true)
            {
                win.PlxCheck.IsEnabled = false;
                win.PlxCheck.IsChecked = false;
                win.PlxCheckText.Opacity = 0.5;
            }
            else
            {
                win.PlxCheck.IsEnabled = true;
                win.PlxCheckText.Opacity = 1;
            }

        }

    }
}
