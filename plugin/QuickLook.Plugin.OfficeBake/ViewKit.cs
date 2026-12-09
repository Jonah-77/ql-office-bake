// Shared chrome for the viewers this plugin draws itself.
//
// QuickLook hands us a themed glass window, so the viewers stay transparent and
// only pick a foreground colour from the theme. Everything here is plain WPF
// built in code: no XAML, so there is nothing to merge into the plugin build.

using QuickLook.Common.Plugin;
using System;
using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace QuickLook.Plugin.OfficeBake
{
    internal static class ViewKit
    {
        public static readonly Color AccentColor = Color.FromRgb(0x4C, 0x8D, 0xFF);

        public static bool IsDark(ContextObject context)
        {
            return context != null && context.Theme == Themes.Dark;
        }

        public static Brush Foreground(bool dark)
        {
            return new SolidColorBrush(dark ? Color.FromRgb(0xF0, 0xF0, 0xF0) : Color.FromRgb(0x1B, 0x1B, 0x1B));
        }

        public static Brush Muted(bool dark)
        {
            return new SolidColorBrush(dark ? Color.FromRgb(0x9A, 0x9A, 0x9A) : Color.FromRgb(0x70, 0x70, 0x70));
        }

        public static Brush Accent()
        {
            return new SolidColorBrush(AccentColor);
        }

        public static Brush Hairline(bool dark)
        {
            return new SolidColorBrush(dark
                ? Color.FromArgb(0x33, 0xFF, 0xFF, 0xFF)
                : Color.FromArgb(0x22, 0x00, 0x00, 0x00));
        }

        public static TextBlock Label(string text, double size, Brush brush, bool bold = false)
        {
            return new TextBlock
            {
                Text = text,
                FontSize = size,
                Foreground = brush,
                FontWeight = bold ? FontWeights.SemiBold : FontWeights.Normal,
                TextTrimming = TextTrimming.CharacterEllipsis,
                VerticalAlignment = VerticalAlignment.Center,
            };
        }

        public static string Size(long bytes)
        {
            const double step = 1024d;
            double value = bytes;
            string[] units = { "B", "KB", "MB", "GB", "TB" };

            var unit = 0;
            while (value >= step && unit < units.Length - 1)
            {
                value /= step;
                unit++;
            }

            return unit == 0
                ? string.Format(CultureInfo.InvariantCulture, "{0} {1}", bytes, units[unit])
                : string.Format(CultureInfo.InvariantCulture, "{0:0.#} {1}", value, units[unit]);
        }

        public static string Count(long value)
        {
            return value.ToString("N0", CultureInfo.InvariantCulture);
        }

        /// <summary>Header strip: a bold title plus a muted subtitle.</summary>
        public static StackPanel Header(string title, string subtitle, bool dark)
        {
            var panel = new StackPanel { Margin = new Thickness(18, 14, 18, 10) };
            panel.Children.Add(Label(title, 15, Foreground(dark), true));
            if (!string.IsNullOrEmpty(subtitle))
            {
                var muted = Label(subtitle, 12, Muted(dark));
                muted.Margin = new Thickness(0, 4, 0, 0);
                muted.TextWrapping = TextWrapping.Wrap;
                muted.TextTrimming = TextTrimming.None;
                panel.Children.Add(muted);
            }

            return panel;
        }

        public static Border Divider(bool dark)
        {
            return new Border
            {
                Height = 1,
                Background = Hairline(dark),
                Margin = new Thickness(18, 0, 18, 0),
            };
        }

        /// <summary>
        /// A virtualising two-column list (name, size) with a plain header row.
        /// Used by the torrent and tar viewers, which differ only in wording.
        /// </summary>
        public static FrameworkElement Table(bool dark, string left, string right, ItemTemplateFactory template, System.Collections.IEnumerable items)
        {
            var root = new Grid();
            root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            root.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });

            var head = new Grid { Margin = new Thickness(18, 0, 18, 6) };
            head.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            head.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            var leftHead = Label(left, 11, Muted(dark));
            var rightHead = Label(right, 11, Muted(dark));
            rightHead.HorizontalAlignment = HorizontalAlignment.Right;
            Grid.SetColumn(rightHead, 1);
            head.Children.Add(leftHead);
            head.Children.Add(rightHead);
            Grid.SetRow(head, 0);
            root.Children.Add(head);

            var list = new ListBox
            {
                Background = Brushes.Transparent,
                BorderThickness = new Thickness(0),
                Foreground = Foreground(dark),
                Padding = new Thickness(12, 0, 12, 8),
            };
            list.SetValue(ScrollViewer.HorizontalScrollBarVisibilityProperty, ScrollBarVisibility.Disabled);
            list.ItemTemplate = template(dark);
            list.ItemContainerStyle = RowStyle();
            list.ItemsSource = items;
            VirtualizingPanel.SetIsVirtualizing(list, true);
            VirtualizingPanel.SetVirtualizationMode(list, VirtualizationMode.Recycling);
            Grid.SetRow(list, 1);
            root.Children.Add(list);

            return root;
        }

        public static DataTemplate ItemTemplate(FrameworkElementFactory content)
        {
            var template = new DataTemplate();
            template.VisualTree = content;
            return template;
        }

        /// <summary>One text line per item, used by the e-book chapter list.</summary>
        public static DataTemplate SingleLineTemplate(string binding, bool dark)
        {
            var text = new FrameworkElementFactory(typeof(TextBlock));
            text.SetBinding(TextBlock.TextProperty, new System.Windows.Data.Binding(binding));
            text.SetValue(TextBlock.FontSizeProperty, 12.5d);
            text.SetValue(TextBlock.ForegroundProperty, Foreground(dark));
            text.SetValue(TextBlock.TextWrappingProperty, TextWrapping.Wrap);
            return ItemTemplate(text);
        }

        public static Style RowStyle()
        {
            var style = new Style(typeof(ListBoxItem));
            style.Setters.Add(new Setter(Control.PaddingProperty, new Thickness(6, 4, 6, 4)));
            style.Setters.Add(new Setter(Control.HorizontalContentAlignmentProperty, HorizontalAlignment.Stretch));
            style.Setters.Add(new Setter(Control.BackgroundProperty, Brushes.Transparent));
            style.Setters.Add(new Setter(Control.BorderThicknessProperty, new Thickness(0)));
            return style;
        }

        public delegate DataTemplate ItemTemplateFactory(bool dark);

        /// <summary>
        /// Builds a two-column row (name on the left, size pinned right) with
        /// plain FrameworkElementFactory, the only way to express a template
        /// without XAML. A DockPanel is used on purpose: column definitions
        /// cannot be expressed inside a code-built template.
        /// </summary>
        public static FrameworkElementFactory Row(string textBinding, string sizeBinding, bool dark)
        {
            var panel = new FrameworkElementFactory(typeof(DockPanel));

            var size = new FrameworkElementFactory(typeof(TextBlock));
            size.SetBinding(TextBlock.TextProperty, new System.Windows.Data.Binding(sizeBinding));
            size.SetValue(TextBlock.FontSizeProperty, 12d);
            size.SetValue(TextBlock.ForegroundProperty, Muted(dark));
            size.SetValue(TextBlock.MarginProperty, new Thickness(12, 0, 0, 0));
            size.SetValue(TextBlock.VerticalAlignmentProperty, VerticalAlignment.Center);
            size.SetValue(DockPanel.DockProperty, Dock.Right);
            panel.AppendChild(size);

            var name = new FrameworkElementFactory(typeof(TextBlock));
            name.SetBinding(TextBlock.TextProperty, new System.Windows.Data.Binding(textBinding));
            name.SetValue(TextBlock.FontSizeProperty, 12.5d);
            name.SetValue(TextBlock.ForegroundProperty, Foreground(dark));
            name.SetValue(TextBlock.TextTrimmingProperty, TextTrimming.CharacterEllipsis);
            name.SetValue(TextBlock.VerticalAlignmentProperty, VerticalAlignment.Center);
            panel.AppendChild(name);

            return panel;
        }

        public static string ErrorText(string message)
        {
            return "预览失败：" + message;
        }

        /// <summary>Root with the header, a divider and the body.</summary>
        public static FrameworkElement Page(string title, string subtitle, FrameworkElement body, bool dark)
        {
            var root = new Grid();
            root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            root.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            root.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });

            var header = Header(title, subtitle, dark);
            Grid.SetRow(header, 0);
            root.Children.Add(header);

            var divider = Divider(dark);
            Grid.SetRow(divider, 1);
            root.Children.Add(divider);

            Grid.SetRow(body, 2);
            root.Children.Add(body);

            return root;
        }

        public static FrameworkElement Message(string text, bool dark)
        {
            var block = Label(text, 12.5, Muted(dark));
            block.TextWrapping = TextWrapping.Wrap;
            block.TextTrimming = TextTrimming.None;
            block.Margin = new Thickness(18, 14, 18, 18);
            return block;
        }
    }
}
