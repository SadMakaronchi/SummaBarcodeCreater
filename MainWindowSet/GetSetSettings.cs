using System;
using System.IO;
using System.Linq;
using System.Windows;
using System.Xml.Serialization;
using System.Windows.Controls;
using System.Windows.Media;

namespace SummaBarcodeCreater.MainWindowSet
{
    public class GetSetSettings
    {
        public MainWindow win;
        public Settings settings;
        public Settings_define settings_define;
        public string folder = System.IO.Path.Combine(Environment.GetFolderPath
                                                     (Environment.SpecialFolder.
                                                      ApplicationData),
                                                      "SummaPanel");
        public string path_settings = System.IO.Path.Combine(Environment.GetFolderPath
                                                            (Environment.SpecialFolder.
                                                             ApplicationData),
                                                            "SummaPanel", "SettingsCutSumma.xml");
        public int bord_count = 0;

        private T FindByTag<T>(DependencyObject parent, string tag)
        where T : FrameworkElement
        {
            if (parent == null)
                return null;

            for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
            {
                DependencyObject child = VisualTreeHelper.GetChild(parent, i);

                if (child is T element && element.Tag?.ToString() == tag)
                    return element;

                T result = FindByTag<T>(child, tag);

                if (result != null)
                    return result;
            }

            return null;
        }

        public void GetSettings(MainWindow mainwindow)
        {
            win = mainwindow;
            settings_define = new Settings_define();
            settings = settings_define.Get_settings();

            //подставляем значения переменных из файла
            win.Velosity.SelectedItem = win.Velosity.Items.Cast<ComboItems>().First(x => x.Value == settings.velosity);
            win.Overcut.SelectedItem = win.Overcut.Items.Cast<ComboItems>().First(x => x.Value == settings.overcut);
            win.Smothing.IsChecked = settings.smothing;
            win.Barcode2.IsChecked = settings.barc2;
            win.Path.Text = settings.path_plt;
            win.PlxCheck.IsChecked = settings.plx;
            win.CustomPLt.IsChecked = settings.cust_plt;
            win.PdfContour.IsChecked = settings.pdf_contour;
            win.NameDoc.IsChecked = settings.doc_name;
            win.UpBleed.Text = settings.up_bleed.ToString() + " мм";
            win.DownBleed.Text = settings.down_bleed.ToString() + " мм";
            win.LeftBleed.Text = settings.left_bleed.ToString() + " мм";
            win.RightBleed.Text = settings.right_bleed.ToString() + " мм";
        }

        public void SetSettings(MainWindow mainwindow)
        {
            win = mainwindow;
            settings_define = new Settings_define();
            settings = settings_define.Get_settings();
            try
            {
                //обновляем переменнные
                settings.velosity = ((ComboItems)win.Velosity.SelectedItem).Value; ;
                settings.overcut = (int)((decimal)((ComboItems)win.Overcut.SelectedItem).Value);
                settings.smothing = win.Smothing.IsChecked == true;
                settings.barc2 = win.Barcode2.IsChecked == true;
                settings.path_plt = win.Path.Text;
                

                settings.CuttingLayers.Clear();

                foreach (var child in win.Layers_Stack.Children)
                {
                    if (child is Border border)
                    {
                        ComboBox toolBox = FindByTag<ComboBox>(border, "Tool");
                        TextBox colorBox = FindByTag<TextBox>(border, "Colors");

                        if (toolBox != null && colorBox != null)
                        {
                            settings.CuttingLayers.Add(new CuttingLayer
                            {
                                tool = Convert.ToInt32(((ComboItems)toolBox.SelectedItem).Value),
                                color_name = colorBox.Text.Split(',')
                                    .Select(x => x.Trim())
                                    .Where(x => !string.IsNullOrEmpty(x))
                                    .ToArray()
                            });

                            bord_count++;
                        }
                    }
                }
                settings.doc_name = win.NameDoc.IsChecked == true;
                settings.plx = win.PlxCheck.IsChecked == true;
                settings.cust_plt = win.CustomPLt.IsChecked == true;
                settings.pdf_contour = win.PdfContour.IsChecked == true;
                settings.up_bleed = ParseBleed(win.UpBleed.Text);
                settings.down_bleed = ParseBleed(win.DownBleed.Text);
                settings.left_bleed = ParseBleed(win.LeftBleed.Text);
                settings.right_bleed = ParseBleed(win.RightBleed.Text);

                double ParseBleed(string text)
                {
                    return double.Parse(text.Replace(" мм", "").Trim());
                }
                //пишем в файл
                using (FileStream fs = File.Create(path_settings))
                {
                    XmlSerializer xsz = new XmlSerializer(typeof(Settings));
                    xsz.Serialize(fs, settings);
                }
                MessageBox.Show("Настройки резки сохранены!", "Добавление меток и экспорт plt",
                                 MessageBoxButton.OK,
                                 MessageBoxImage.Information);
                win.Close();
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }


    }
}
