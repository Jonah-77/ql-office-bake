// .epub preview.
//
// The stock EpubViewer opens on a cover page even when the book has no cover
// image, which shows up as a white page with a red cross; pages are also a
// separate download-and-render step. This viewer reads the container directly
// and shows the first chapter, with a chapter list on the left.

using QuickLook.Common.Plugin;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Xml.Linq;

namespace QuickLook.Plugin.OfficeBake
{
    internal static class EpubView
    {
        private const int MaxChapters = 400;

        public static FrameworkElement Create(string path, ContextObject context)
        {
            var dark = ViewKit.IsDark(context);
            ZipArchive archive = null;

            try
            {
                archive = ZipFile.OpenRead(path);
                var book = Book.Open(archive);

                if (book.Chapters.Count == 0)
                {
                    return ViewKit.Page(Path.GetFileName(path), "电子书", ViewKit.Message("这本书里没有可显示的章节。", dark), dark);
                }

                var document = new FlowDocumentScrollViewer
                {
                    Background = Brushes.Transparent,
                    Foreground = ViewKit.Foreground(dark),
                    BorderThickness = new Thickness(0),
                    IsToolBarVisible = false,
                    VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                    Padding = new Thickness(18, 8, 26, 18),
                };

                var chapters = book.Chapters;
                var current = 0;

                Action show = null;
                Action fit = null;

                // A FlowDocument keeps the page width it was laid out with, so a
                // window that opens at one size and is then resized would leave the
                // text in a narrow column with the page edge cutting through the
                // middle of the viewer. Re-fit on every layout pass instead.
                fit = () =>
                {
                    var doc = document.Document;
                    if (doc == null) return;

                    var available = document.ActualWidth - document.Padding.Left - document.Padding.Right;
                    doc.PageWidth = available > 240 ? available : 240;
                };

                show = () =>
                {
                    var chapter = chapters[current];
                    document.Document = chapter.Build(dark, archive);
                    document.Document.FontFamily = new FontFamily("Microsoft YaHei UI, Microsoft YaHei, Segoe UI");

                    // one column as wide as the viewer, so the text follows the
                    // window instead of a fixed page size
                    document.Document.ColumnWidth = double.PositiveInfinity;
                    document.Document.PagePadding = new Thickness(0);
                    fit();

                    if (chapter.Links.Count > 0)
                    {
                        WireLinks(document.Document, chapters, index =>
                        {
                            current = index;
                            show();
                        });
                    }
                };

                document.SizeChanged += (sender, e) => fit();

                document.SetValue(ScrollViewer.HorizontalScrollBarVisibilityProperty, ScrollBarVisibility.Disabled);

                var list = new ListBox
                {
                    Background = Brushes.Transparent,
                    BorderThickness = new Thickness(0),
                    Foreground = ViewKit.Foreground(dark),
                    Width = 196,
                    Padding = new Thickness(8, 4, 8, 8),
                };
                list.ItemContainerStyle = ViewKit.RowStyle();
                list.ItemTemplate = ViewKit.SingleLineTemplate("Title", dark);
                list.SetValue(ScrollViewer.HorizontalScrollBarVisibilityProperty, ScrollBarVisibility.Disabled);

                var items = chapters.Select((chapter, index) => new TocItem
                {
                    Index = index,
                    Title = string.Format(CultureInfo.InvariantCulture, "{0}. {1}", index + 1, chapter.Title),
                }).ToList();

                list.ItemsSource = items;
                list.SelectedIndex = 0;
                list.SelectionChanged += (sender, e) =>
                {
                    if (list.SelectedIndex < 0 || list.SelectedIndex == current) return;
                    current = list.SelectedIndex;
                    show();
                };

                show();

                var split = new Grid();
                split.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
                split.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
                Grid.SetColumn(list, 0);
                split.Children.Add(list);

                // the hairline gets its own 1px column: a fixed-width border with the
                // default Stretch alignment would sit centred in the text column and
                // draw a line straight through the middle of the page
                var separator = new Border
                {
                    Width = 1,
                    HorizontalAlignment = HorizontalAlignment.Left,
                    Background = ViewKit.Hairline(dark),
                    Margin = new Thickness(0, 6, 0, 6),
                };
                var right = new Grid();
                right.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
                right.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
                Grid.SetColumn(separator, 0);
                right.Children.Add(separator);
                Grid.SetColumn(document, 1);
                right.Children.Add(document);
                Grid.SetColumn(right, 1);
                split.Children.Add(right);

                var subtitle = string.Format(
                    CultureInfo.InvariantCulture,
                    "{0} 章{1}{2}",
                    ViewKit.Count(chapters.Count),
                    string.IsNullOrEmpty(book.Author) ? string.Empty : " · " + book.Author,
                    book.Chapters.Count >= MaxChapters ? " · 仅载入前 " + MaxChapters + " 章" : string.Empty);

                return ViewKit.Page(string.IsNullOrEmpty(book.Title) ? Path.GetFileName(path) : book.Title, subtitle, split, dark);
            }
            catch (Exception e)
            {
                Plugin.Log("EpubView: " + e);
                if (archive != null) archive.Dispose();
                return ViewKit.Page(Path.GetFileName(path), "无法读取这本电子书", ViewKit.Message(ViewKit.ErrorText(e.Message), dark), dark);
            }
        }

        /// <summary>Internal chapter links jump inside the already loaded book.</summary>
        private static void WireLinks(FlowDocument document, List<Chapter> chapters, Action<int> navigate)
        {
            foreach (var block in document.Blocks)
            {
                WireBlock(block, chapters, navigate);
            }
        }

        private static void WireBlock(Block block, List<Chapter> chapters, Action<int> navigate)
        {
            if (block is Paragraph paragraph)
            {
                foreach (var inline in paragraph.Inlines.ToList())
                {
                    if (inline is Hyperlink link)
                    {
                        link.Click += (sender, e) =>
                        {
                            var index = chapters.FindIndex(chapter => chapter.Matches(link.NavigateUri));
                            if (index >= 0) navigate(index);
                        };
                    }
                    else if (inline is Span span)
                    {
                        foreach (var child in span.Inlines.ToList())
                        {
                            if (child is Hyperlink nested)
                            {
                                nested.Click += (sender, e) =>
                                {
                                    var index = chapters.FindIndex(chapter => chapter.Matches(nested.NavigateUri));
                                    if (index >= 0) navigate(index);
                                };
                            }
                        }
                    }
                }

                return;
            }

            if (block is Section section)
            {
                foreach (var child in section.Blocks) WireBlock(child, chapters, navigate);
                return;
            }

            if (block is List list)
            {
                foreach (var item in list.ListItems)
                {
                    foreach (var child in item.Blocks) WireBlock(child, chapters, navigate);
                }
            }
        }

        internal sealed class TocItem
        {
            public int Index { get; set; }
            public string Title { get; set; }
        }

        internal sealed class Book
        {
            public string Title = string.Empty;
            public string Author = string.Empty;
            public List<Chapter> Chapters = new List<Chapter>();

            public static Book Open(ZipArchive archive)
            {
                var book = new Book();
                var opfPath = FindOpf(archive);
                if (opfPath == null) return book;

                var opfEntry = archive.GetEntry(opfPath);
                if (opfEntry == null) return book;

                var opf = Load(opfEntry);
                if (opf == null) return book;

                var baseDirectory = Path.GetDirectoryName(opfPath)?.Replace('\\', '/') ?? string.Empty;

                book.Title = Value(opf, "title");
                book.Author = Value(opf, "creator");

                var manifest = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                var manifestElement = opf.Descendants().FirstOrDefault(element => element.Name.LocalName == "manifest");
                if (manifestElement != null)
                {
                    foreach (var item in manifestElement.Elements().Where(element => element.Name.LocalName == "item"))
                    {
                        var id = (string)item.Attribute("id");
                        var href = (string)item.Attribute("href");
                        if (id != null && href != null) manifest[id] = href;
                    }
                }

                var spine = opf.Descendants().FirstOrDefault(element => element.Name.LocalName == "spine");
                if (spine == null) return book;

                foreach (var itemref in spine.Elements().Where(element => element.Name.LocalName == "itemref"))
                {
                    if (book.Chapters.Count >= MaxChapters) break;

                    var idref = (string)itemref.Attribute("idref");
                    if (idref == null || !manifest.TryGetValue(idref, out var href)) continue;

                    var entryPath = Resolve(baseDirectory, href);
                    var entry = archive.GetEntry(entryPath);
                    if (entry == null) continue;

                    var chapter = Chapter.Load(entryPath, entry);
                    if (chapter != null) book.Chapters.Add(chapter);
                }

                return book;
            }

            private static string FindOpf(ZipArchive archive)
            {
                var container = archive.GetEntry("META-INF/container.xml");
                if (container == null) return null;

                var document = Load(container);
                if (document == null) return null;

                var rootfile = document.Descendants().FirstOrDefault(element => element.Name.LocalName == "rootfile");
                return (string)rootfile?.Attribute("full-path");
            }

            private static string Value(XDocument document, string name)
            {
                var element = document.Descendants().FirstOrDefault(candidate => candidate.Name.LocalName == name);
                return element?.Value?.Trim() ?? string.Empty;
            }

            internal static XDocument Load(ZipArchiveEntry entry)
            {
                try
                {
                    using (var stream = entry.Open())
                    {
                        return XDocument.Load(stream, LoadOptions.None);
                    }
                }
                catch
                {
                    return null;
                }
            }

            internal static string Resolve(string baseDirectory, string href)
            {
                var path = href.Split('#')[0];
                if (string.IsNullOrEmpty(path)) return null;

                var combined = string.IsNullOrEmpty(baseDirectory) ? path : baseDirectory + "/" + path;
                var parts = new List<string>();

                foreach (var part in combined.Replace('\\', '/').Split('/'))
                {
                    if (part == "." || part.Length == 0) continue;
                    if (part == "..")
                    {
                        if (parts.Count > 0) parts.RemoveAt(parts.Count - 1);
                        continue;
                    }

                    parts.Add(part);
                }

                return string.Join("/", parts);
            }
        }

        internal sealed class Chapter
        {
            public string Path = string.Empty;
            public string Title = string.Empty;
            public XElement Body;
            public List<string> Links = new List<string>();

            public static Chapter Load(string path, ZipArchiveEntry entry)
            {
                var document = Book.Load(entry);
                if (document == null) return null;

                var body = document.Descendants().FirstOrDefault(element => element.Name.LocalName == "body");
                if (body == null) return null;

                var chapter = new Chapter { Path = path, Body = body };

                var heading = body.Descendants().FirstOrDefault(element =>
                    element.Name.LocalName == "h1" || element.Name.LocalName == "h2" || element.Name.LocalName == "h3");
                var title = heading?.Value?.Trim();
                chapter.Title = string.IsNullOrEmpty(title) ? System.IO.Path.GetFileName(path) : Collapse(title);

                foreach (var anchor in document.Descendants().Where(element => element.Name.LocalName == "a"))
                {
                    var href = (string)anchor.Attribute("href");
                    if (!string.IsNullOrEmpty(href) && href.Contains(".xhtml")) chapter.Links.Add(href);
                }

                return chapter;
            }

            public bool Matches(Uri uri)
            {
                if (uri == null) return false;

                var target = Book.Resolve(System.IO.Path.GetDirectoryName(Path)?.Replace('\\', '/') ?? string.Empty, uri.OriginalString);
                return string.Equals(target, Path, StringComparison.OrdinalIgnoreCase);
            }

            public FlowDocument Build(bool dark, ZipArchive archive)
            {
                var document = new FlowDocument
                {
                    PagePadding = new Thickness(0),
                    ColumnWidth = double.PositiveInfinity,
                };

                if (Body != null)
                {
                    foreach (var child in Body.Elements())
                    {
                        AppendBlock(child, document.Blocks, dark, archive);
                    }
                }

                return document;
            }

            private void AppendBlock(XElement element, BlockCollection blocks, bool dark, ZipArchive archive)
            {
                var name = element.Name.LocalName;
                var foreground = ViewKit.Foreground(dark);

                switch (name)
                {
                    case "h1":
                    case "h2":
                    case "h3":
                    case "h4":
                        blocks.Add(Heading(element, name, foreground));
                        return;

                    case "p":
                        blocks.Add(ParagraphOf(element, archive, foreground, false));
                        return;

                    case "pre":
                        var pre = ParagraphOf(element, archive, foreground, true);
                        pre.FontFamily = new FontFamily("Consolas, Courier New");
                        pre.Background = dark ? new SolidColorBrush(Color.FromArgb(0x30, 0xFF, 0xFF, 0xFF)) : new SolidColorBrush(Color.FromArgb(0x18, 0x00, 0x00, 0x00));
                        pre.Padding = new Thickness(8);
                        blocks.Add(pre);
                        return;

                    case "blockquote":
                        foreach (var child in element.Elements()) AppendBlock(child, blocks, dark, archive);
                        return;

                    case "ul":
                    case "ol":
                        blocks.Add(ListOf(element, name == "ol", dark, archive));
                        return;

                    case "table":
                        AppendTable(element, blocks, archive, foreground);
                        return;

                    case "img":
                        AppendImage(element, blocks, archive);
                        return;

                    case "div":
                    case "section":
                    case "article":
                    case "body":
                    case "main":
                        foreach (var child in element.Elements()) AppendBlock(child, blocks, dark, archive);
                        return;

                    case "script":
                    case "style":
                    case "head":
                        return;

                    default:
                        if (element.Elements().Any(child => IsBlock(child.Name.LocalName)))
                        {
                            foreach (var child in element.Elements()) AppendBlock(child, blocks, dark, archive);
                        }
                        else if (!string.IsNullOrWhiteSpace(element.Value))
                        {
                            blocks.Add(ParagraphOf(element, archive, foreground, false));
                        }

                        return;
                }
            }

            private static bool IsBlock(string name)
            {
                switch (name)
                {
                    case "p":
                    case "div":
                    case "section":
                    case "ul":
                    case "ol":
                    case "table":
                    case "h1":
                    case "h2":
                    case "h3":
                    case "h4":
                    case "blockquote":
                    case "pre":
                        return true;
                    default:
                        return false;
                }
            }

            private static Paragraph Heading(XElement element, string name, Brush foreground)
            {
                var size = name == "h1" ? 21d : name == "h2" ? 18d : 15.5d;
                var paragraph = new Paragraph
                {
                    FontSize = size,
                    FontWeight = FontWeights.SemiBold,
                    Foreground = foreground,
                    Margin = new Thickness(0, name == "h1" ? 8 : 14, 0, 8),
                };
                paragraph.Inlines.Add(new Run(Collapse(element.Value)));
                return paragraph;
            }

            private Paragraph ParagraphOf(XElement element, ZipArchive archive, Brush foreground, bool monospace)
            {
                var paragraph = new Paragraph
                {
                    FontSize = 13.5,
                    Foreground = foreground,
                    LineHeight = 22,
                    Margin = new Thickness(0, 0, 0, 10),
                };

                AppendInlines(element, paragraph.Inlines, archive);
                if (paragraph.Inlines.Count == 0)
                {
                    var text = Collapse(element.Value);
                    if (!string.IsNullOrEmpty(text)) paragraph.Inlines.Add(new Run(text));
                }

                return paragraph;
            }

            private System.Windows.Documents.List ListOf(XElement element, bool ordered, bool dark, ZipArchive archive)
            {
                var list = new System.Windows.Documents.List
                {
                    MarkerStyle = ordered ? TextMarkerStyle.Decimal : TextMarkerStyle.Disc,
                    Foreground = ViewKit.Foreground(dark),
                    Margin = new Thickness(0, 2, 0, 10),
                    Padding = new Thickness(18, 0, 0, 0),
                    FontSize = 13.5,
                };

                foreach (var item in element.Elements().Where(child => child.Name.LocalName == "li"))
                {
                    var listItem = new ListItem();
                    var paragraph = ParagraphOf(item, archive, ViewKit.Foreground(dark), false);
                    paragraph.Margin = new Thickness(0, 0, 0, 4);
                    listItem.Blocks.Add(paragraph);
                    list.ListItems.Add(listItem);
                }

                return list;
            }

            private void AppendTable(XElement element, BlockCollection blocks, ZipArchive archive, Brush foreground)
            {
                var table = new Table { CellSpacing = 0, Margin = new Thickness(0, 4, 0, 12) };
                var rows = element.Descendants().Where(child => child.Name.LocalName == "tr").Take(400).ToList();
                var columns = rows.Select(row => row.Elements().Count(child => child.Name.LocalName == "td" || child.Name.LocalName == "th")).DefaultIfEmpty(1).Max();

                for (var index = 0; index < Math.Max(columns, 1); index++)
                {
                    table.Columns.Add(new TableColumn());
                }

                var group = new TableRowGroup();
                foreach (var row in rows)
                {
                    var tableRow = new TableRow();
                    foreach (var cell in row.Elements().Where(child => child.Name.LocalName == "td" || child.Name.LocalName == "th"))
                    {
                        var paragraph = new Paragraph
                        {
                            FontSize = 12.5,
                            Foreground = foreground,
                            Margin = new Thickness(0),
                            FontWeight = cell.Name.LocalName == "th" ? FontWeights.SemiBold : FontWeights.Normal,
                        };

                        var text = Collapse(cell.Value);
                        paragraph.Inlines.Add(new Run(text));
                        tableRow.Cells.Add(new TableCell(paragraph) { Padding = new Thickness(6, 3, 6, 3) });
                    }

                    group.Rows.Add(tableRow);
                }

                table.RowGroups.Add(group);
                blocks.Add(table);
            }

            private void AppendImage(XElement element, BlockCollection blocks, ZipArchive archive)
            {
                var source = (string)element.Attribute("src");
                if (string.IsNullOrEmpty(source)) return;

                var path = Book.Resolve(System.IO.Path.GetDirectoryName(Path)?.Replace('\\', '/') ?? string.Empty, source);
                var entry = path == null ? null : archive.GetEntry(path);
                if (entry == null) return;

                try
                {
                    using (var stream = entry.Open())
                    {
                        var bitmap = new BitmapImage();
                        bitmap.BeginInit();
                        bitmap.CacheOption = BitmapCacheOption.OnLoad;
                        bitmap.StreamSource = stream;
                        bitmap.EndInit();
                        bitmap.Freeze();

                        var image = new Image
                        {
                            Source = bitmap,
                            Stretch = Stretch.Uniform,
                            MaxWidth = 640,
                            MaxHeight = 640,
                            HorizontalAlignment = HorizontalAlignment.Left,
                            Margin = new Thickness(0, 6, 0, 10),
                        };

                        var paragraph = new Paragraph();
                        paragraph.Inlines.Add(new InlineUIContainer(image));
                        blocks.Add(paragraph);
                    }
                }
                catch
                {
                    // an unreadable image must not blank the whole chapter
                }
            }

            private void AppendInlines(XElement element, InlineCollection inlines, ZipArchive archive)
            {
                foreach (var node in element.Nodes())
                {
                    if (node is XText text)
                    {
                        var value = Collapse(text.Value);
                        if (value.Length > 0) inlines.Add(new Run(value));
                        continue;
                    }

                    if (!(node is XElement child)) continue;

                    var name = child.Name.LocalName;
                    switch (name)
                    {
                        case "br":
                            inlines.Add(new LineBreak());
                            return;

                        case "img":
                            AppendInlineImage(child, inlines, archive);
                            return;

                        case "b":
                        case "strong":
                            var bold = new Bold();
                            AppendInlines(child, bold.Inlines, archive);
                            inlines.Add(bold);
                            return;

                        case "i":
                        case "em":
                            var italic = new Italic();
                            AppendInlines(child, italic.Inlines, archive);
                            inlines.Add(italic);
                            return;

                        case "a":
                            var href = (string)child.Attribute("href");
                            if (!string.IsNullOrEmpty(href) && href.EndsWith(".xhtml", StringComparison.OrdinalIgnoreCase))
                            {
                                var link = new Hyperlink();
                                AppendInlines(child, link.Inlines, archive);
                                link.NavigateUri = SafeUri(href);
                                inlines.Add(link);
                            }
                            else
                            {
                                AppendInlines(child, inlines, archive);
                            }

                            return;

                        default:
                            AppendInlines(child, inlines, archive);
                            return;
                    }
                }
            }

            private void AppendInlineImage(XElement element, InlineCollection inlines, ZipArchive archive)
            {
                var source = (string)element.Attribute("src");
                if (string.IsNullOrEmpty(source)) return;

                var path = Book.Resolve(System.IO.Path.GetDirectoryName(Path)?.Replace('\\', '/') ?? string.Empty, source);
                var entry = path == null ? null : archive.GetEntry(path);
                if (entry == null) return;

                try
                {
                    using (var stream = entry.Open())
                    {
                        var bitmap = new BitmapImage();
                        bitmap.BeginInit();
                        bitmap.CacheOption = BitmapCacheOption.OnLoad;
                        bitmap.StreamSource = stream;
                        bitmap.EndInit();
                        bitmap.Freeze();

                        var image = new Image
                        {
                            Source = bitmap,
                            Stretch = Stretch.Uniform,
                            MaxWidth = 560,
                            MaxHeight = 560,
                            Margin = new Thickness(2, 2, 2, 2),
                        };

                        inlines.Add(new InlineUIContainer(image));
                    }
                }
                catch
                {
                    // ignored
                }
            }

            private static Uri SafeUri(string href)
            {
                return Uri.TryCreate(href, UriKind.RelativeOrAbsolute, out var uri) ? uri : null;
            }

            private static string Collapse(string text)
            {
                if (string.IsNullOrEmpty(text)) return string.Empty;

                var builder = new StringBuilder(text.Length);
                var space = false;
                foreach (var character in text)
                {
                    if (char.IsWhiteSpace(character))
                    {
                        space = true;
                        continue;
                    }

                    if (space && builder.Length > 0) builder.Append(' ');
                    space = false;
                    builder.Append(character);
                }

                return builder.ToString();
            }
        }
    }
}
