using Microsoft.WindowsAPICodePack.Dialogs;
using SummaBarcodeCreater.MainWindowSet;
using System;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Application = Corel.Interop.VGCore.Application;
using corel = Corel.Interop.VGCore;

namespace SummaBarcodeCreater
{

    public partial class MainWindow : Window
    {
        public corel.Application corelApp;
        public string fn;
        public Settings settings;
        public Settings_define settings_define;
        public CommonOpenFileDialog dialog;
        public StylesController stylesController;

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

        public MainWindow(Application app, CommonOpenFileDialog dialog)
        {
            corelApp = app;
            settings_define = new Settings_define();
            settings = settings_define.Get_settings();
            this.dialog = dialog;
            InitializeComponent();
            try
            {
                stylesController = new StylesController(Resources, corelApp);

            }
            catch
            {
                MessageBox.Show("VGCore Erro");
            }
            try
            {
                CheckBoxSet cds = new CheckBoxSet();
                cds.SubscribeEventCheckbox(this);
                ComboBoxSet cbs = new ComboBoxSet();
                cbs.SubscriptionOnEvents(this);
                for (int i = 1; i < settings.CuttingLayers.Count; i++)
                {
                    cbs.Method_Layer(this, settings, settings.CuttingLayers[i].color_name, settings.CuttingLayers[i].tool);
                }
                cbs.FillupComboBox(this);
                GetSetSettings gts = new GetSetSettings();
                gts.GetSettings(this);
                TextBoxSet tbs = new TextBoxSet();
                tbs.SubscribingEventsTextBox(this);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        public void Window_Loaded(object sender, RoutedEventArgs e)
        {
            stylesController.LoadThemeFromPreference();

        }

       
        public void Ok_click(object sender, RoutedEventArgs e) //кнопка сохранения
        {
            var colorsTools = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            for (int i = Layers_Stack.Children.Count - 1; i >= 0; i--)
            {
                if (Layers_Stack.Children[i] is Border br)
                {
                    ComboBox cb = FindByTag<ComboBox>(br, "Tool");
                    TextBox tb = FindByTag<TextBox>(br, "Colors");

                    if (cb == null || tb == null)
                        continue;

                    string tool = cb.Text.Trim();

                    // Разбиваем список цветов по запятой
                    string[] colors = tb.Text.Split(',');

                    foreach (string item in colors)
                    {
                        string color = item.Trim();

                        if (string.IsNullOrEmpty(color))
                            continue;

                        if (colorsTools.TryGetValue(color, out string existingTool))
                        {
                            if (existingTool != tool)
                            {
                                MessageBox.Show(
                                    $"Спотовый цвет \"{color}\" назначен одновременно для разных инструментов резки!\n\n" +
                                    $"Первый инструмент: {existingTool}\n" +
                                    $"Второй инструмент: {tool}",
                                    "Настройка файла резки",
                                    MessageBoxButton.OK,
                                    MessageBoxImage.Warning);

                                return;
                            }
                        }
                        else
                        {
                            colorsTools.Add(color, tool);
                        }
                    }
                }
            }

            GetSetSettings gts = new GetSetSettings();
            gts.SetSettings(this);
        }
        public void Addlayer_click(object sender, RoutedEventArgs e)//кнопка добавления слоя 
        {
            try
            {
                settings.CuttingLayers.Add(new CuttingLayer
                {
                    color_name = new[] { "CutContour" },
                    tool = 1
                });

                ComboBoxSet cbs = new ComboBoxSet();
                cbs.Method_Layer(this, settings, new[] { "CutContour" },1);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        public void Deletelayer_click(object sender, RoutedEventArgs e)//удаление слоя
        {
            try
            {
                for (int i = Layers_Stack.Children.Count - 1; i >= 0; i--)
                {
                    if (Layers_Stack.Children[i] is Border br)
                    {

                        Brush resourceBrush = (Brush)FindResource("Button.MouseOver.Background");
                        if (br.Background is SolidColorBrush current && resourceBrush is SolidColorBrush resource && current.Color == resource.Color)
                        {
                            Layers_Stack.Children.RemoveAt(i);
                            this.Height -= 65;
                        }
                    }
                }
            }
            catch(Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        public void LayerUp_click(object sender, RoutedEventArgs e)//Слой наверх
        {
            try
            {
                for (int i = Layers_Stack.Children.Count - 1; i >= 0; i--)
                {
                    if (Layers_Stack.Children[i] is Border br)
                    {

                        Brush resourceBrush = (Brush)FindResource("Button.MouseOver.Background");
                        if (br.Background is SolidColorBrush current && resourceBrush is SolidColorBrush resource && current.Color == resource.Color)
                        {
                            if (i - 1 > 1)
                            {
                                Layers_Stack.Children.RemoveAt(i);
                                Layers_Stack.Children.Insert(i - 1, br);
                                break;
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }


        }

        public void LayerDown_click(object sender, RoutedEventArgs e)//Слой вниз
        {
            try
            {
                for (int i = Layers_Stack.Children.Count - 1; i >= 0; i--)
                {
                    if (Layers_Stack.Children[i] is Border br)
                    {

                        Brush resourceBrush = (Brush)FindResource("Button.MouseOver.Background");
                        if (br.Background is SolidColorBrush current && resourceBrush is SolidColorBrush resource && current.Color == resource.Color)
                        {
                            if (Layers_Stack.Children.Count > i + 1)
                            {
                                Layers_Stack.Children.RemoveAt(i);
                                Layers_Stack.Children.Insert(i + 1, br);
                            }
                            break;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }

        }

            [STAThread]
        public void FolderClick(object sender, RoutedEventArgs e)//кнопка вызова проводника для выбора целевой папки
        {
           
            if (dialog.ShowDialog(this) == CommonFileDialogResult.Ok)
            {
                fn = dialog.FileName;
                Path.Text = fn;
            }


        }

        public void PlusVlm(object sender, RoutedEventArgs e)
        {
            Button btn = (Button)sender;
            StackPanel stk = (StackPanel)btn.Parent;
            StackPanel mnstk = (StackPanel)stk.Parent;
            for(int i = 1;i < mnstk.Children.Count;i++)
            {
                if (mnstk.Children[i] is TextBox tb)
                {   
                    string text = tb.Text;
                    tb.Text = (double.Parse(text.Replace(" мм", "").Trim()) + 1).ToString() + " мм"; 
                }
            }
        }

        public void MinusVlm(object sender, RoutedEventArgs e)
        {
            Button btn = (Button)sender;
            StackPanel stk = (StackPanel)btn.Parent;
            StackPanel mnstk = (StackPanel)stk.Parent;
            for (int i = 1; i < mnstk.Children.Count; i++)
            {
                if (mnstk.Children[i] is TextBox tb)
                {
                    string text = tb.Text;
                    tb.Text = (double.Parse(text.Replace(" мм", "").Trim()) - 1).ToString() + " мм";
                }
            }
        }

    }
    

}
