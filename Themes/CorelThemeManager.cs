using Microsoft.Win32;
using System;
using System.Resources;
using System.Windows;
using Application = Corel.Interop.VGCore.Application;

namespace SummaBarcodeCreater
{
    public class StylesController
    {
        string currentTheme = "";
        ResourceDictionary Resources;
        Application corelApp;
        public StylesController(ResourceDictionary resource, object app)
        {
            Resources = resource;
            if ((Application)app is Application)
                corelApp = (Application)app;
            else
                corelApp = null;
        }
        public readonly string[] StyleKeys = new string[]{
            "TabControl.Static.Border", 
            "TabItem.Static.Border", 
            "TabItem.Disabled.Background",
            "TabItem.Selected.Background", 
            "TabItem.Static.Background", 
            "TabItem.Selected.MouseOver.Background",
            "TabItem.Static.MouseOver.Background", 
            "Button.MouseOver.Background", 
            "Button.MouseOver.Border",
            "Button.Static.Border", 
            "Button.Static.Background", 
            "Button.Pressed.Background", 
            "Button.Pressed.Border",
            "Button.Disabled.Foreground", 
            "Button.Disabled.Background", 
            "Default.Static.Foreground",
            "Default.Static.Background", 
            "Container.Text.Static.Background", 
            "Container.Text.Static.Foreground",
            "Container.Static.Background", 
            "Default.Static.Inverted.Foreground", 
            "ComboBox.Border.Popup.Item.MouseOver",
            "Border.BorderBrush"
        };
      
        private void LoadStyle(string name)
        {
            string style = name.Substring(name.LastIndexOf("_") + 1);
            for (int i = 0; i < StyleKeys.Length; i++)
            {
                this.Resources[StyleKeys[i]] = this.Resources[string.Format("{0}.{1}", style, StyleKeys[i])];
            }
        }
        public void LoadThemeFromPreference()
        {
            if (corelApp != null)
            {
                try
                {
                    string result = string.Empty;

                    result = corelApp.GetApplicationPreferenceValue("WindowScheme", "Colors").ToString();


                    if (!result.Equals(currentTheme))
                    {
                        if (!result.Equals(string.Empty))
                        {
                            currentTheme = result;
                            LoadStyle(currentTheme);
                        }
                    }
                }
                catch
                {
                }
            }
            else
            {
                LoadStyle(GetWindowsThemeName());
            }
        }
        public static string GetWindowsThemeName()
        {
            const string keyPath = @"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize";

            RegistryKey key = Registry.CurrentUser.OpenSubKey(keyPath);
            if (key?.GetValue("AppsUseLightTheme") is int useLightTheme)
            {
                return useLightTheme == 0 ? "ModernUIDark" : "LightestGrey";
            }

            // Значение по умолчанию, если ключ не найден (например, в старых версиях Windows)
            return "LightestGrey";
        }
    }
}