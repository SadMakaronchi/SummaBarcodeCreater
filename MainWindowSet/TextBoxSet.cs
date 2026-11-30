using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;

namespace SummaBarcodeCreater.MainWindowSet
{
    public class TextBoxSet
    {
        public MainWindow win;
        public Settings settings;
        public Settings_define settings_define;
        public void SubscribingEventsTextBox(MainWindow mainwindow)
        {
            win = mainwindow;

            //подписка на события текстбокса
            win.UpBleed.GotFocus += BleedChanged;
            win.UpBleed.LostFocus += BleedChanged;
            win.UpBleed.PreviewTextInput += Bleed_TextChanged;
            win.DownBleed.GotFocus += BleedChanged;
            win.DownBleed.LostFocus += BleedChanged;
            win.DownBleed.PreviewTextInput += Bleed_TextChanged;
            win.LeftBleed.GotFocus += BleedChanged;
            win.LeftBleed.LostFocus += BleedChanged;
            win.LeftBleed.PreviewTextInput += Bleed_TextChanged;
            win.RightBleed.GotFocus += BleedChanged;
            win.RightBleed.LostFocus += BleedChanged;
            win.RightBleed.PreviewTextInput += Bleed_TextChanged;
        }

        private void Bleed_TextChanged(object sender, TextCompositionEventArgs e)
        {
            e.Handled = !e.Text.All(char.IsDigit);
        }


        private void BleedChanged(object sender, RoutedEventArgs e)
        {
            settings_define = new Settings_define();
            settings = settings_define.Get_settings();
            TextBox tb = (TextBox)sender;
            if (tb.IsFocused)
            {
                // Убираем единицы измерения, но сохраняем число.
                tb.Text = tb.Text.Replace(" мм", "").Trim();

                // Выделяем всё значение, чтобы его можно было
                // сразу заменить вводом нового числа.
                tb.SelectAll();
            }
            else
            {
                if (string.IsNullOrWhiteSpace(tb.Text))
                {
                    // Если поле действительно пустое, возвращаем
                    // соответствующее значение из настроек.
                    if (tb == win.UpBleed)
                        tb.Text = settings.up_bleed.ToString() + " мм";
                    else if (tb == win.DownBleed)
                        tb.Text = settings.down_bleed.ToString() + " мм";
                    else if (tb == win.LeftBleed)
                        tb.Text = settings.left_bleed.ToString() + " мм";
                    else if (tb == win.RightBleed)
                        tb.Text = settings.right_bleed.ToString() + " мм";
                }
                else
                {
                    // Сохраняем введённое пользователем число.
                    tb.Text = tb.Text.Replace(" мм", "").Trim() + " мм";
                }
            }


        }
    }
}
