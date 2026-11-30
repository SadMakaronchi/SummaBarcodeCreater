using Microsoft.WindowsAPICodePack.Dialogs;
using SummaBarcodeCreater.MainWindowSet;
using System;
using System.Windows;
using Application = Corel.Interop.VGCore.Application;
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

       
        public void Ok_click(object sender, RoutedEventArgs e)
        {
            GetSetSettings gts = new GetSetSettings();
            gts.SetSettings(this);
        }
        public void Addlayer_click(object sender, RoutedEventArgs e)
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



        [STAThread]
        public void FolderClick(object sender, RoutedEventArgs e)
        {
           
            if (dialog.ShowDialog(this) == CommonFileDialogResult.Ok)
            {
                fn = dialog.FileName;
                Path.Text = fn;
            }


        }

    }
    

}
