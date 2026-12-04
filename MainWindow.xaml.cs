using Microsoft.WindowsAPICodePack.Dialogs;
using SummaBarcodeCreater.MainWindowSet;
using System;
using System.Drawing;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Application = Corel.Interop.VGCore.Application;
using Color = System.Windows.Media.Color;
using ColorConverter = System.Windows.Media.ColorConverter;
using corel = Corel.Interop.VGCore;
using MessageBox = System.Windows.MessageBox;
using Window = System.Windows.Window;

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
                        
                        Color color = (Color)ColorConverter.ConvertFromString("#ff3399ff");
                        if (br.Background is SolidColorBrush brush && brush.Color == color)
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

                        Color color = (Color)ColorConverter.ConvertFromString("#ff3399ff");
                        if (br.Background is SolidColorBrush brush && brush.Color == color)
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

                        Color color = (Color)ColorConverter.ConvertFromString("#ff3399ff");
                        if (br.Background is SolidColorBrush brush && brush.Color == color)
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

    }
    

}
