// Draws the pages that Word/WPS would print, at the exact pixel size the window
// shows them.
//
// QuickLook ships as a 32-bit process. When Office is 64-bit its preview handler
// cannot be loaded, and the stock docx viewer falls back to a rich-text layout
// that drops table cell borders and stretches pictures, so the preview stops
// matching the paper. Here the document is exported to PDF first and the pages
// are drawn as they are printed.
//
// Interaction is split in two on purpose: the wheel only moves the boxes that are
// already on screen (a GPU stretch, frame by frame), and the redraw at the new
// scale happens on a worker thread once the input settles, so pdfium never runs
// on the UI thread. Left-drag pans the page when it is larger than the window.

using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using PdfiumViewer;

namespace QuickLook.Plugin.OfficeBake
{
    internal static class PdfView
    {
        // Bitmap is rendered this many times larger than the box it is shown in;
        // beyond MaxBitmapWidth the extra pixels only cost time.
        private const double Supersample = 1.8;
        private const int MaxBitmapWidth = 3600;

        private const double ZoomStep = 1.15;
        private const double ZoomMin = 0.5;
        private const double ZoomMax = 6.0;

        private static readonly List<Image> Pages = new List<Image>();

        private static PdfDocument _document;
        private static string _pdfPath;
        private static double[] _ratios = new double[0];
        private static ScrollViewer _scroll;
        private static Dispatcher _dispatcher;
        private static DispatcherTimer _debounce;
        private static int _renderedWidth;
        private static int _generation;
        private static double _zoom = 1.0;

        private static bool _dragPending;
        private static bool _dragging;
        private static Point _dragStart;
        private static double _dragX;
        private static double _dragY;

        /// <summary>Window size that matches the first page's aspect ratio.</summary>
        public static System.Windows.Size PagePreferredSize(string pdf)
        {
            EnsureResolver();

            using (var document = PdfDocument.Load(pdf))
            {
                if (document.PageCount <= 0) return new System.Windows.Size(900, 1270);

                var page = document.PageSizes[0];
                const double width = 900;
                var height = page.Width > 0 ? width * page.Height / page.Width : 1270;
                if (height < 400) height = 400;
                if (height > 1600) height = 1600;

                return new System.Windows.Size(width, height);
            }
        }

        public static FrameworkElement Create(string pdf)
        {
            EnsureResolver();
            Close();

            _pdfPath = pdf;
            _dispatcher = Dispatcher.CurrentDispatcher;
            _document = PdfDocument.Load(pdf);

            var ratios = new List<double>();
            for (var index = 0; index < _document.PageCount; index++)
            {
                var page = _document.PageSizes[index];
                ratios.Add(page.Width > 0 ? page.Height / page.Width : 1.414);
            }

            _ratios = ratios.ToArray();

            var stack = new StackPanel
            {
                Background = Brushes.White,
                Margin = new Thickness(0),
                HorizontalAlignment = HorizontalAlignment.Center,
            };

            foreach (var unused in _ratios)
            {
                var picture = new Image
                {
                    Stretch = Stretch.Fill,
                    HorizontalAlignment = HorizontalAlignment.Center,
                    Margin = new Thickness(0, 0, 0, 10),
                    SnapsToDevicePixels = true,
                };

                RenderOptions.SetBitmapScalingMode(picture, BitmapScalingMode.HighQuality);
                stack.Children.Add(picture);
                Pages.Add(picture);
            }

            _scroll = new ScrollViewer
            {
                Content = stack,
                Background = new SolidColorBrush(Color.FromRgb(236, 236, 236)),
                VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled,
                Padding = new Thickness(0, 8, 0, 8),
            };

            _scroll.SizeChanged += (sender, args) => Schedule();
            _scroll.Loaded += (sender, args) =>
            {
                ApplyLayout();
                RenderNow();
            };

            _scroll.PreviewMouseWheel += OnWheel;
            _scroll.PreviewMouseLeftButtonDown += OnMouseDown;
            _scroll.PreviewMouseMove += OnMouseMove;
            _scroll.PreviewMouseLeftButtonUp += OnMouseUp;

            return _scroll;
        }

        /// <summary>
        /// Ctrl+wheel scales the page around the cursor; a plain wheel keeps
        /// scrolling. Without this the raster view could not be zoomed at all,
        /// which is why Ctrl+wheel did nothing.
        /// </summary>
        private static void OnWheel(object sender, MouseWheelEventArgs e)
        {
            if ((Keyboard.Modifiers & ModifierKeys.Control) != ModifierKeys.Control) return;

            e.Handled = true;

            var wanted = _zoom * (e.Delta > 0 ? ZoomStep : 1 / ZoomStep);
            if (wanted < ZoomMin) wanted = ZoomMin;
            if (wanted > ZoomMax) wanted = ZoomMax;
            if (Math.Abs(wanted - _zoom) < 0.001) return;

            var ratio = wanted / _zoom;
            var point = e.GetPosition(_scroll);
            var beforeX = _scroll.HorizontalOffset + point.X;
            var beforeY = _scroll.VerticalOffset + point.Y;

            _zoom = wanted;
            _scroll.HorizontalScrollBarVisibility =
                _zoom > 1.001 ? ScrollBarVisibility.Auto : ScrollBarVisibility.Disabled;

            // Scale what is already on screen first: that is a plain GPU stretch of
            // the existing bitmaps and follows the wheel frame by frame. Redrawing
            // here instead would stall on pdfium for every notch, which is what made
            // zooming feel sticky. The cheaper filter is used until the sharp redraw
            // lands, so the stretch itself stays fluid.
            foreach (var page in Pages) RenderOptions.SetBitmapScalingMode(page, BitmapScalingMode.Linear);

            ApplyLayout();
            Schedule();

            // The new offsets are only valid after the pages have been measured.
            _scroll.Dispatcher.BeginInvoke(new Action(() =>
            {
                _scroll.ScrollToHorizontalOffset(beforeX * ratio - point.X);
                _scroll.ScrollToVerticalOffset(beforeY * ratio - point.Y);
            }), DispatcherPriority.Loaded);
        }

        private static bool CanPan()
        {
            if (_scroll == null) return false;
            return _scroll.ExtentWidth > _scroll.ViewportWidth + 1
                   || _scroll.ExtentHeight > _scroll.ViewportHeight + 1;
        }

        private static void OnMouseDown(object sender, MouseButtonEventArgs e)
        {
            if (!CanPan()) return;

            _dragPending = true;
            _dragging = false;
            _dragStart = e.GetPosition(_scroll);
            _dragX = _scroll.HorizontalOffset;
            _dragY = _scroll.VerticalOffset;
            _scroll.CaptureMouse();
        }

        private static void OnMouseMove(object sender, MouseEventArgs e)
        {
            if (!_dragPending) return;

            var point = e.GetPosition(_scroll);

            if (!_dragging)
            {
                if (Math.Abs(point.X - _dragStart.X) < 4 && Math.Abs(point.Y - _dragStart.Y) < 4) return;

                _dragging = true;
                _scroll.Cursor = Cursors.Hand;
            }

            _scroll.ScrollToHorizontalOffset(_dragX - (point.X - _dragStart.X));
            _scroll.ScrollToVerticalOffset(_dragY - (point.Y - _dragStart.Y));
            e.Handled = true;
        }

        private static void OnMouseUp(object sender, MouseButtonEventArgs e)
        {
            if (!_dragPending) return;

            _dragPending = false;
            _dragging = false;
            _scroll.Cursor = null;
            _scroll.ReleaseMouseCapture();
        }

        /// <summary>
        /// Resizing and zooming fire continuously, so the redraw only starts once the
        /// input settles.
        /// </summary>
        private static void Schedule()
        {
            if (_debounce == null)
            {
                _debounce = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(220) };
                _debounce.Tick += (sender, args) =>
                {
                    _debounce.Stop();
                    RenderNow();
                };
            }

            _debounce.Stop();
            _debounce.Start();
        }

        /// <summary>Puts every page box where the current zoom wants it, no redraw.</summary>
        private static void ApplyLayout()
        {
            if (_scroll == null) return;

            var box = (_scroll.ViewportWidth - 24) * _zoom;
            if (box <= 0) return;

            for (var index = 0; index < Pages.Count && index < _ratios.Length; index++)
            {
                Pages[index].Width = box;
                Pages[index].Height = box * _ratios[index];
            }
        }

        private static void RenderNow(bool force = false)
        {
            try
            {
                if (_scroll == null || _pdfPath == null || _ratios.Length == 0) return;

                // The page box follows the viewport and the zoom; the bitmap behind it
                // is drawn larger than that box so the downscale keeps text sharp.
                var available = (_scroll.ViewportWidth - 24) * _zoom;
                if (available <= 0) return;

                var pixelWidth = (int)Math.Round(available * Supersample);
                if (pixelWidth < 640) pixelWidth = 640;
                if (pixelWidth > MaxBitmapWidth) pixelWidth = MaxBitmapWidth;
                if (!force && Math.Abs(pixelWidth - _renderedWidth) < 12) return;

                _renderedWidth = pixelWidth;

                var generation = ++_generation;
                var path = _pdfPath;
                var ratios = _ratios;

                // pdfium and the pixel copy stay off the UI thread; only the finished,
                // frozen bitmaps are handed back to it.
                Task.Run(() =>
                {
                    try
                    {
                        var frames = new BitmapSource[ratios.Length];

                        using (var document = PdfDocument.Load(path))
                        {
                            for (var index = 0; index < ratios.Length && index < document.PageCount; index++)
                            {
                                var page = document.PageSizes[index];
                                var width = pixelWidth;
                                var height = (int)Math.Round(pixelWidth * ratios[index]);

                                using (var image = document.Render(index, width, height, width * 72f / (float)page.Width, height * 72f / (float)page.Height, true))
                                {
                                    frames[index] = ToBitmapSource(image);
                                }
                            }
                        }

                        if (_dispatcher == null) return;

                        _dispatcher.BeginInvoke(new Action(() =>
                        {
                            if (generation != _generation) return;

                            for (var index = 0; index < frames.Length && index < Pages.Count; index++)
                            {
                                if (frames[index] == null) continue;

                                Pages[index].Source = frames[index];
                                RenderOptions.SetBitmapScalingMode(Pages[index], BitmapScalingMode.HighQuality);
                            }

                            ApplyLayout();
                        }), DispatcherPriority.Background);
                    }
                    catch (Exception e)
                    {
                        Plugin.Log("PdfView: render failed - " + e.Message);
                    }
                });
            }
            catch (Exception e)
            {
                Plugin.Log("PdfView: render failed - " + e.Message);
            }
        }

        public static void Close()
        {
            Pages.Clear();
            _generation++;

            try
            {
                _document?.Dispose();
            }
            catch
            {
                // ignored
            }

            _document = null;
            _pdfPath = null;
            _ratios = new double[0];
            _scroll = null;
            _renderedWidth = 0;
            _zoom = 1.0;
            _dragPending = false;
            _dragging = false;
        }

        /// <summary>
        /// Copies the rendered bitmap into a frozen WPF source. Going through PNG
        /// first would cost an encode and a decode for every page on every redraw.
        /// </summary>
        private static BitmapSource ToBitmapSource(System.Drawing.Image image)
        {
            const System.Drawing.Imaging.PixelFormat format = System.Drawing.Imaging.PixelFormat.Format32bppArgb;

            using (var bitmap = new System.Drawing.Bitmap(image.Width, image.Height, format))
            {
                using (var graphics = System.Drawing.Graphics.FromImage(bitmap))
                {
                    graphics.DrawImage(image, 0, 0, image.Width, image.Height);
                }

                var bounds = new System.Drawing.Rectangle(0, 0, bitmap.Width, bitmap.Height);
                var data = bitmap.LockBits(bounds, System.Drawing.Imaging.ImageLockMode.ReadOnly, format);

                try
                {
                    var stride = data.Stride;
                    var buffer = new byte[stride * bitmap.Height];
                    Marshal.Copy(data.Scan0, buffer, 0, buffer.Length);

                    var source = BitmapSource.Create(
                        bitmap.Width, bitmap.Height, 96, 96, PixelFormats.Bgra32, null, buffer, stride);
                    source.Freeze();
                    return source;
                }
                finally
                {
                    bitmap.UnlockBits(data);
                }
            }
        }

        private static void EnsureResolver()
        {
            if (_resolverReady) return;
            _resolverReady = true;

            PdfiumResolver.Resolve += (sender, args) =>
            {
                var candidate = NativeLibraryPath();
                if (!string.IsNullOrEmpty(candidate)) args.PdfiumFileName = candidate;
            };
        }

        private static bool _resolverReady;

        /// <summary>
        /// The native library ships in the stock PDF viewer's x86/x64 folders and
        /// has to match the host process, not the machine.
        /// </summary>
        private static string NativeLibraryPath()
        {
            var architecture = Environment.Is64BitProcess ? "x64" : "x86";

            var roots = new[]
            {
                AppDomain.CurrentDomain.BaseDirectory,
                Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                    "pooi.moe", "QuickLook"),
            };

            foreach (var root in roots)
            {
                if (string.IsNullOrEmpty(root)) continue;

                var candidate = Path.Combine(root, "QuickLook.Plugin", "QuickLook.Plugin.PDFViewer", architecture, "pdfium.dll");
                if (File.Exists(candidate)) return candidate;
            }

            return null;
        }
    }
}
