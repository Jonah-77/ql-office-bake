// .xmind preview.
//
// An XMind package keeps a rendered preview picture next to its document. The
// stock XMindThumbnailViewer (and the older XMindViewer, both written for
// QuickLook 3.x) dug that picture out themselves and threw on packages they only
// half understood - in the crash log they were the second most common source of
// "unobserved exception on the finalizer thread". Under QuickLook 4.x the generic
// binary viewer also claims the format first, so the picture never showed at all.
//
// Here the extraction lives in qlbake (src/xmind.rs), which only ever writes a
// file it has verified as PNG or JPEG, and this viewer just puts that file on
// screen at the size it actually is.

using QuickLook.Common.Plugin;
using System;
using System.Globalization;
using System.IO;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace QuickLook.Plugin.OfficeBake
{
    internal static class XMindView
    {
        // The header strip plus the page margins, subtracted when fitting the
        // window to the picture.
        private const double ChromeWidth = 36;
        private const double ChromeHeight = 86;

        private const double WindowMinWidth = 520;
        private const double WindowMaxWidth = 1100;
        private const double WindowMinHeight = 380;
        private const double WindowMaxHeight = 860;

        /// <summary>
        /// Result of one extraction: a temporary picture to show, or the reason
        /// there is none. Exit code 1 from qlbake is not a failure - plenty of
        /// mind maps are saved without a preview.
        /// </summary>
        internal sealed class Thumbnail
        {
            public string Path;
            public int Width;
            public int Height;
            public string Failure;

            public bool Ok
            {
                get { return Failure == null && !string.IsNullOrEmpty(Path) && Width > 0 && Height > 0; }
            }
        }

        public static FrameworkElement Create(string path, ContextObject context, Thumbnail thumbnail)
        {
            var dark = ViewKit.IsDark(context);
            var name = Path.GetFileName(path);

            if (thumbnail == null || !thumbnail.Ok)
            {
                var reason = thumbnail == null || string.IsNullOrEmpty(thumbnail.Failure)
                    ? "无法读取这个思维导图。"
                    : thumbnail.Failure;
                return ViewKit.Page(name, "XMind 思维导图", ViewKit.Message(reason, dark), dark);
            }

            BitmapSource picture;
            try
            {
                picture = Load(thumbnail.Path);
            }
            catch (Exception e)
            {
                Plugin.Log("XMindView: " + e);
                return ViewKit.Page(
                    name,
                    "XMind 思维导图",
                    ViewKit.Message(ViewKit.ErrorText(e.Message), dark),
                    dark);
            }

            var image = new Image
            {
                Source = picture,
                Stretch = Stretch.Uniform,
                HorizontalAlignment = HorizontalAlignment.Center,
                VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(18, 12, 18, 18),
            };

            // the embedded picture is usually a screenshot, so let WPF smooth it
            // instead of showing its 1:1 pixels when the window is a different size
            RenderOptions.SetBitmapScalingMode(image, BitmapScalingMode.HighQuality);

            var host = new Grid { Background = Brushes.Transparent };
            host.Children.Add(image);

            var subtitle = string.Format(
                CultureInfo.InvariantCulture,
                "内嵌缩略图 {0} × {1} · 原文件 {2}",
                thumbnail.Width,
                thumbnail.Height,
                ViewKit.Size(FileSize(path)));

            return ViewKit.Page(name, subtitle, host, dark);
        }

        /// <summary>
        /// Window size that shows the whole picture. Tiny previews are never
        /// stretched, so a small one gets a normal window with the picture centred.
        /// </summary>
        public static System.Windows.Size PreferredSize(int width, int height)
        {
            if (width <= 0 || height <= 0) return new System.Windows.Size(WindowMinWidth, WindowMinHeight);

            var scale = Math.Min(1d, (WindowMaxWidth - ChromeWidth) / width);
            var windowWidth = Math.Max(WindowMinWidth, width * scale + ChromeWidth);

            var vertical = Math.Min(1d, (WindowMaxHeight - ChromeHeight) / height);
            var windowHeight = Math.Max(WindowMinHeight, height * vertical + ChromeHeight);

            return new System.Windows.Size(Math.Min(windowWidth, WindowMaxWidth), Math.Min(windowHeight, WindowMaxHeight));
        }

        private static BitmapSource Load(string path)
        {
            var bytes = File.ReadAllBytes(path);

            var bitmap = new BitmapImage();
            bitmap.BeginInit();
            bitmap.CacheOption = BitmapCacheOption.OnLoad;
            bitmap.StreamSource = new MemoryStream(bytes);
            bitmap.EndInit();
            bitmap.Freeze();

            return bitmap;
        }

        private static long FileSize(string path)
        {
            try
            {
                return new FileInfo(path).Length;
            }
            catch
            {
                return 0;
            }
        }

        internal static Thumbnail Parse(string json)
        {
            if (string.IsNullOrEmpty(json)) return null;

            try
            {
                var serializer = new DataContractJsonSerializer(typeof(Payload));
                using (var stream = new MemoryStream(Encoding.UTF8.GetBytes(json)))
                {
                    var payload = serializer.ReadObject(stream) as Payload;
                    if (payload == null) return null;

                    return new Thumbnail
                    {
                        Width = payload.Width,
                        Height = payload.Height,
                        Failure = payload.Ok ? null : Reason(payload.Reason),
                    };
                }
            }
            catch (Exception e)
            {
                Plugin.Log("XMindView: unreadable helper output - " + e.Message);
                return null;
            }
        }

        private static string Reason(string reason)
        {
            switch (reason)
            {
                case "no-thumbnail":
                    return "这个思维导图没有内嵌缩略图，只有源文件结构。";
                default:
                    return string.IsNullOrEmpty(reason) ? "无法读取这个思维导图。" : "无法读取这个思维导图：" + reason;
            }
        }

        [DataContract]
        private sealed class Payload
        {
            [DataMember(Name = "ok")] public bool Ok;
            [DataMember(Name = "width")] public int Width;
            [DataMember(Name = "height")] public int Height;
            [DataMember(Name = "reason")] public string Reason;
        }
    }
}
