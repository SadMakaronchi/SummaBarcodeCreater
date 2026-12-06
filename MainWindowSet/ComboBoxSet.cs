using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
namespace SummaBarcodeCreater
{
    public class ComboItems
    {
        public int Value { get; set; }
        public string pref { get; set; }
        public override string ToString() => pref;
    }

    public class ComboBoxSet
    {
        public MainWindow win;
        public Settings settings;
        public Settings_define settings_define;
        public int bord_count = 0;

        private IEnumerable<T> FindVisualChildren<T>(DependencyObject parent)
        where T : DependencyObject
        {
            if (parent == null)
                yield break;

            for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
            {
                DependencyObject child = VisualTreeHelper.GetChild(parent, i);

                if (child is T element)
                    yield return element;

                foreach (T descendant in FindVisualChildren<T>(child))
                    yield return descendant;
            }
        }
        public void SubscriptionOnEvents(MainWindow mainwindow)
        {
            win = mainwindow;
            win.Velosity.Loaded += CloseCmbBx;
            win.Overcut.Loaded += CloseCmbBx;
            win.Velosity.DropDownClosed += CloseCmbBx;
            win.Overcut.DropDownClosed += CloseCmbBx;
        }

        public void FillupComboBox(MainWindow mainwindow)
        {
            win = mainwindow;
            for (int vel = 100; vel < 1010; vel += 10)
            {
                win.Velosity.Items.Add(new ComboItems
                {
                    Value = vel,
                    pref = vel + " мм/сек"
                });
            }
            
            win.Velosity.Items.Add(new ComboItems
            {
                Value = -1,
                pref = "Использовать значение устройства"
            });

            for (int ovr = 1; ovr < 11; ovr++)
            {
                win.Overcut.Items.Add(new ComboItems
                {
                    Value = ovr,
                    pref = ovr / 10m + "мм"
                });
            }
            win.Overcut.Items.Add(new ComboItems
            {
                Value = -1,
                pref = "Использовать значение устройства"
            });
            
        }


        private void CloseCmbBx(object sender, EventArgs e)
        {
            ComboBox cb = (ComboBox)sender;

            if (cb.SelectedItem == null)
                return;

            double txt = DefineWidthText(cb);

            cb.Width = Math.Max(cb.MinWidth, txt + 40);

            // Обновляем размеры элементов
            win.UpdateLayout();

            // Ищем все ComboBox внутри окна
            var comboBoxes = FindComboBoxes(win).ToList();

            if (!comboBoxes.Any())
                return;

            // Находим самый широкий ComboBox
            ComboBox cbMax = comboBoxes.OrderByDescending(x => x.ActualWidth).First();

            // Определяем координату его правого края относительно окна
            Point rightPoint = cbMax.TranslatePoint(new Point(cbMax.ActualWidth, 0),win);
            double requiredWidth = rightPoint.X + 40;
            win.Width = Math.Max(win.MinWidth, requiredWidth);
        }

        public double DefineWidthText(ComboBox cb)
        {
            var text = new FormattedText(cb.SelectedItem.ToString(),
            System.Globalization.CultureInfo.CurrentCulture,
            System.Windows.FlowDirection.LeftToRight,
            new Typeface(cb.FontFamily, cb.FontStyle,
                         cb.FontWeight, cb.FontStretch),
            cb.FontSize,
            Brushes.Black,
            VisualTreeHelper.GetDpi(cb).PixelsPerDip);
            return text.Width;
        }

        private IEnumerable<ComboBox> FindComboBoxes(DependencyObject parent)
        {
            int count = VisualTreeHelper.GetChildrenCount(parent);

            for (int i = 0; i < count; i++)
            {
                DependencyObject child = VisualTreeHelper.GetChild(parent, i);

                if (child is ComboBox comboBox)
                    yield return comboBox;

                foreach (var nested in FindComboBoxes(child))
                    yield return nested;
            }
        }


        public void Method_Layer(MainWindow mainwindow, Settings currentSettings, string[] ColorName, int t)
        {
            bord_count = 0;
            win = mainwindow;
            settings = currentSettings;

            // Внешний Border
            var border = new Border
            {
                Margin = new Thickness(15, 0, 15, 5),
                Height = 60,
                VerticalAlignment = VerticalAlignment.Top,
                HorizontalAlignment = HorizontalAlignment.Stretch,
                Style = (Style)win.FindResource("LayerBorderStyle"),
                Tag = null
            };

            // Основной StackPanel
            var mainPanel = new StackPanel
            {
                Margin = new Thickness(5),
                Style = (Style)win.FindResource("LayerStackPanelStyle")
            };

            // Верхняя строка с заголовками
            var titlePanel = new StackPanel
            {
                Orientation = Orientation.Horizontal,
                Margin = new Thickness(0, 0, 0, 5),
                Style = (Style)win.FindResource("LayerStackPanelStyle")
            };

            var spotText = new TextBlock
            {
                Margin = new Thickness(5, 0, 0, 0),
                Text = "Имя спотового цвета:",
                HorizontalAlignment = HorizontalAlignment.Left,
                IsHitTestVisible = false,
                Style = (Style)win.FindResource(typeof(TextBlock))
            };

            var toolText = new TextBlock
            {
                Margin = new Thickness(70, 0, 0, 0),
                Text = "Инструмент:",
                HorizontalAlignment = HorizontalAlignment.Right,
                IsHitTestVisible = false,
                Style = (Style)win.FindResource(typeof(TextBlock))
            };

            titlePanel.Children.Add(spotText);
            titlePanel.Children.Add(toolText);

            // Нижняя строка с элементами управления
            var controlsPanel = new StackPanel
            {
                Orientation = Orientation.Horizontal,
                HorizontalAlignment = HorizontalAlignment.Stretch,
                Style = (Style)win.FindResource("LayerStackPanelStyle")
            };

            var spot = new TextBox
            {
                Margin = new Thickness(5, 0, 0, 0),
                HorizontalAlignment = HorizontalAlignment.Stretch,
                VerticalAlignment = VerticalAlignment.Top,
                MinWidth = 184,
                Height = 24,
                Style = (Style)win.FindResource(typeof(TextBox)),
                Text = string.Join(", ", ColorName),
                Tag = "Colors"
            };

            var tool = new ComboBox
            {
                Margin = new Thickness(6, 0, 5, 0),
                HorizontalAlignment = HorizontalAlignment.Left,
                VerticalAlignment = VerticalAlignment.Top,
                Height = 24,
                MinWidth = 87,
                Style = (Style)win.FindResource(typeof(ComboBox)),
                Tag = "Tool"
            };

            // Заполнение списка инструментов
            for (int tl = 1; tl < 7; tl++)
            {
                tool.Items.Add(new ComboItems
                {
                    Value = tl,
                    pref = Tool_name(tl)
                });
            }

            tool.Loaded += CloseCmbBx;
            tool.DropDownClosed += CloseCmbBx;

            string Tool_name(int i)
            {
                switch (i)
                {
                    case 1: return "Флюгерный нож/Тангенциальный нож";
                    case 2: return "Перо/Шариковая ручка";
                    case 3: return "Пробойник";
                    case 4: return "n/a";
                    case 5: return "Резка Flex(быстрый режим)";
                    case 6: return "Резка Flex(точный режим)";
                    case 7: return "Дополнительная ручка(только S-class с адаптером)";
                    default: return "";
                }
            }

            tool.SelectedItem = tool.Items
                .Cast<ComboItems>()
                .FirstOrDefault(x => x.Value == t);

            // Собираем разметку
            controlsPanel.Children.Add(spot);
            controlsPanel.Children.Add(tool);

            mainPanel.Children.Add(titlePanel);
            mainPanel.Children.Add(controlsPanel);

            border.Child = mainPanel;

            // Обработчик клика по любой области Border, включая дочерние элементы
            border.PreviewMouseLeftButtonDown += Border_PreviewMouseLeftButtonDown;

            win.Layers_Stack.Children.Add(border);

            win.Height += 65;
        }

        private void Border_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            try
            {
                foreach (var child in win.Layers_Stack.Children)
                {
                    if (child is Border b && b.Tag?.ToString() == "Selected")
                    b.Tag = null;
                }

                    if (e.OriginalSource is DependencyObject source)
                    {
                        DependencyObject parent = source;

                        while (parent != null)
                        {
                            if (parent is ComboBox)
                                return;

                            parent = VisualTreeHelper.GetParent(parent);
                        }
                    }

                    if (sender is Border border)
                    {
                        bool isSelected = border.Tag?.ToString() == "Selected";
                        border.Tag = isSelected ? null : "Selected";
                    }
                
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }


    }
}
