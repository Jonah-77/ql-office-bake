// 一次只处理一个文件：加载 QuickLook 的插件、按优先级挑一个能处理它的、渲染成 PNG，
// 并把耗时/内容类型/异常写成 JSON。一个进程只做一个文件，方便外面用超时把它杀掉。
//
//   ql-probe.exe <file> <out.png> <report.json> [waitMs]
//   ql-probe.exe --selftest <out.png> <report.json>

using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Forms.Integration;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using QuickLook.Common.Plugin;

namespace QlProbe
{
    internal static class Program
    {
        private static readonly List<string> Roots = new List<string>();
        private static readonly StringBuilder Log = new StringBuilder();
        private static readonly List<IViewer> Plugins = new List<IViewer>();
        private static readonly Dictionary<IViewer, string> PluginNames = new Dictionary<IViewer, string>();

        [STAThread]
        private static int Main(string[] args)
        {
            if (args.Length < 3)
            {
                Console.Error.WriteLine("usage: ql-probe <file> <out.png> <report.json> [waitMs]");
                return 2;
            }

            var pngPath = Path.GetFullPath(args[1]);
            var reportPath = Path.GetFullPath(args[2]);
            var waitMs = args.Length > 3 ? int.Parse(args[3]) : 3000;

            Roots.Add(@"D:\Program Files (x86)\QuickLook\QuickLook.Plugin");
            Roots.Add(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                @"pooi.moe\QuickLook\QuickLook.Plugin"));

            AppDomain.CurrentDomain.AssemblyResolve += ResolveAssembly;

            var report = new Dictionary<string, object>();
            if (args[0] == "--selftest") return SelfTest(pngPath, reportPath);

            var file = Path.GetFullPath(args[0]);
            report["file"] = Path.GetFileName(file);
            report["extension"] = Path.GetExtension(file).ToLowerInvariant();

            try
            {
                LoadPlugins(report);
                Run(file, pngPath, waitMs, report);
            }
            catch (Exception e)
            {
                report["error"] = Describe(e);
            }

            report["log"] = Log.ToString().Trim();
            File.WriteAllText(reportPath, Serialize(report), new UTF8Encoding(false));
            return report.ContainsKey("error") ? 1 : 0;
        }

        private static int SelfTest(string pngPath, string reportPath)
        {
            var report = new Dictionary<string, object>();

            Application app;
            try
            {
                app = CreateHostApplication();
                report["host"] = app.GetType().FullName;
            }
            catch (Exception e)
            {
                app = new Application { ShutdownMode = ShutdownMode.OnExplicitShutdown };
                report["host"] = "plain (" + e.Message + ")";
            }

            var frame = new DispatcherFrame();
            app.Dispatcher.BeginInvoke(new Action(() =>
            {
                var window = new Window
                {
                    Width = 400,
                    Height = 300,
                    WindowStyle = WindowStyle.None,
                    ShowInTaskbar = false,
                    Left = -6000,
                    Top = -6000,
                    Background = System.Windows.Media.Brushes.White,
                    Content = new System.Windows.Controls.Border
                    {
                        Background = System.Windows.Media.Brushes.Red,
                        Width = 200,
                        Height = 150,
                    },
                };

                try { window.Show(); window.UpdateLayout(); }
                catch (Exception e) { report["showError"] = Describe(e); }

                report["visible"] = window.IsVisible;
                report["window"] = Math.Round(window.ActualWidth) + "x" + Math.Round(window.ActualHeight);

                var target = new RenderTargetBitmap(400, 300, 96, 96, PixelFormats.Pbgra32);
                target.Render(window);
                var encoder = new PngBitmapEncoder();
                encoder.Frames.Add(BitmapFrame.Create(target));
                using (var stream = File.Create(pngPath)) encoder.Save(stream);

                frame.Continue = false;
            }));

            Dispatcher.PushFrame(frame);
            File.WriteAllText(reportPath, Serialize(report), new UTF8Encoding(false));
            return 0;
        }

        private static void Run(string file, string pngPath, int waitMs, Dictionary<string, object> report)
        {
            IViewer chosen = null;
            var canHandleSw = System.Diagnostics.Stopwatch.StartNew();

            foreach (var plugin in Plugins)
            {
                bool handled;
                try { handled = plugin.CanHandle(file); }
                catch (Exception e)
                {
                    Log.AppendLine(PluginNames[plugin] + " CanHandle threw: " + e.Message);
                    continue;
                }

                if (handled) { chosen = plugin; break; }
            }

            report["canHandleMs"] = canHandleSw.ElapsedMilliseconds;
            if (chosen == null)
            {
                report["error"] = "no plugin claims this file";
                return;
            }

            report["plugin"] = PluginNames[chosen];

            // 插件的 XAML 大量引用 QuickLook 应用级资源（主题画刷、Wpf.Ui 样式），
            // 所以拿 QuickLook 自己的 Application 当宿主：只加载资源，不执行它的启动逻辑。
            Application app;
            try
            {
                app = CreateHostApplication();
                report["host"] = app.GetType().FullName;
            }
            catch (Exception e)
            {
                report["host"] = "plain (" + e.Message + ")";
                app = new Application();
            }

            app.ShutdownMode = ShutdownMode.OnExplicitShutdown;

            var total = System.Diagnostics.Stopwatch.StartNew();
            var loop = new DispatcherFrame();

            // 关键：走真正的消息循环（app.Run），窗口才会被真正创建、布局、渲染。
            // 之前用 DispatcherFrame 手动泵消息时 Show() 之后 IsVisible 仍是 false。
            app.Dispatcher.BeginInvoke(new Action(() =>
            {
                try
                {
                    var context = new ContextObject();

                    var sw = System.Diagnostics.Stopwatch.StartNew();
                    report["stage"] = "init";
                    chosen.Init();
                    report["initMs"] = sw.ElapsedMilliseconds;

                    sw.Restart();
                    report["stage"] = "prepare";
                    chosen.Prepare(file, context);
                    report["prepareMs"] = sw.ElapsedMilliseconds;


                    report["stage"] = "done";
                    var content = context.ViewerContent;
                    report["contentType"] = content == null ? "null" : content.GetType().FullName;

                    // 不用 WPF Window：在这个进程里 Show() 之后窗口根本没有被创建
                    // （IsVisible=false、0x0，且不抛异常）。直接用 HwndSource 造一个真实的
                    // 宿主窗口，控件才拿得到 PresentationSource，Loaded 才会触发。
                    var host = new System.Windows.Interop.HwndSource(new System.Windows.Interop.HwndSourceParameters("ql-probe")
                    {
                        WindowStyle = unchecked((int)0x80000000) | 0x10000000,
                        ExtendedWindowStyle = 0x00000080,
                        PositionX = -6000,
                        PositionY = -6000,
                        Width = 1200,
                        Height = 900,
                        UsesPerPixelOpacity = false,
                    });

                    var root = new Grid { Background = System.Windows.Media.Brushes.White };
                    host.RootVisual = root;

                    var shown = Attach(root, content, report);


                    report["visible"] = true;
                    root.Measure(new System.Windows.Size(1200, 900));
                    root.Arrange(new Rect(0, 0, 1200, 900));
                    root.UpdateLayout();
                    report["window"] = Math.Round(root.ActualWidth) + "x" + Math.Round(root.ActualHeight);

                    // QuickLook 的真实顺序是：窗口先显示、内容先挂上去，然后才调用 View()。
                    // 不少插件（PDF/压缩包/视频）在 View 里就要求控件已经有 HWND，顺序反了必炸。
                    sw.Restart();
                    report["stage"] = "view";
                    chosen.View(file, context);
                    report["viewMs"] = sw.ElapsedMilliseconds;
                    report["totalMs"] = total.ElapsedMilliseconds;
                    report["stage"] = "done";

                    // 有的插件是在 View() 里才把 Content 交出来的（PDF/压缩包/视频/演示文稿都是），
                    // 所以 View 之后再认一次。
                    var afterView = context.ViewerContent;
                    if (!ReferenceEquals(afterView, content))
                    {
                        report["contentType"] = afterView == null ? "null" : afterView.GetType().FullName;
                        if (!ReferenceEquals(shown, null)) shown.Visibility = Visibility.Collapsed;
                        Attach(root, afterView, report);
                    }

                    root.Measure(new System.Windows.Size(1200, 900));
                    root.Arrange(new Rect(0, 0, 1200, 900));
                    root.UpdateLayout();
                    var timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(waitMs) };
                    timer.Tick += (_, __) =>
                    {
                        timer.Stop();
                        try { Capture(host, root, pngPath, report); }
                        catch (Exception e) { report["renderError"] = Describe(e); }

                        try { chosen.Cleanup(); } catch { }
                        loop.Continue = false;
                        app.Shutdown();
                    };
                    timer.Start();
                }
                catch (Exception e)
                {
                    report["error"] = Describe(e);
                    loop.Continue = false;
                    app.Shutdown();
                }
            }));

            // 兜底：卡死也要退出
            var guard = new DispatcherTimer { Interval = TimeSpan.FromSeconds(25) };
            guard.Tick += (_, __) => { guard.Stop(); loop.Continue = false; app.Shutdown(); };
            guard.Start();

            System.Windows.Threading.Dispatcher.PushFrame(loop);
            report["wallMs"] = total.ElapsedMilliseconds;
        }

        private static FrameworkElement Attach(Grid root, object content, Dictionary<string, object> report)
        {
            if (content == null) return null;

            if (content is System.Windows.Forms.Control control)
            {
                report["hosted"] = "winforms";
                control.Dock = System.Windows.Forms.DockStyle.Fill;
                var wrapper = new WindowsFormsHost { Child = control };
                root.Children.Add(wrapper);
                return wrapper;
            }

            if (content is FrameworkElement element)
            {
                root.Children.Add(element);
                return element;
            }

            return null;
        }

        private static void Capture(System.Windows.Interop.HwndSource host, Grid root, string pngPath, Dictionary<string, object> report)
        {
            root.Measure(new System.Windows.Size(1200, 900));
            root.Arrange(new Rect(0, 0, 1200, 900));
            root.UpdateLayout();

            var target = new RenderTargetBitmap(1200, 900, 96, 96, PixelFormats.Pbgra32);
            target.Render(root);
            Save(target, pngPath);

            using (var check = new Bitmap(pngPath))
            {
                report["width"] = check.Width;
                report["height"] = check.Height;
                report["ink"] = InkRatio(check);
                report["colors"] = DistinctColors(check);
            }

            if ((double)report["ink"] > 0.001) return;

            // 纯白多半说明是 HWND 合成的内容（WinForms 控件 / MediaElement / WebView），
            // RenderTargetBitmap 截不到，改用 Win32 PrintWindow 直接抓窗口像素。
            report["printWindow"] = PrintWindowCapture(host.Handle, pngPath, report);
        }

        private static void Save(BitmapSource source, string path)
        {
            var encoder = new PngBitmapEncoder();
            encoder.Frames.Add(BitmapFrame.Create(source));
            using (var stream = File.Create(path)) encoder.Save(stream);
        }

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern bool PrintWindow(IntPtr hwnd, IntPtr hdc, uint flags);

        private static bool PrintWindowCapture(IntPtr handle, string pngPath, Dictionary<string, object> report)
        {
            try
            {
                if (handle == IntPtr.Zero) return false;

                const int width = 1200;
                const int height = 900;

                using (var bitmap = new Bitmap(width, height, System.Drawing.Imaging.PixelFormat.Format32bppArgb))
                {
                    using (var graphics = Graphics.FromImage(bitmap))
                    {
                        var hdc = graphics.GetHdc();
                        PrintWindow(handle, hdc, 2);
                        graphics.ReleaseHdc(hdc);
                    }

                    bitmap.Save(pngPath, ImageFormat.Png);
                    report["width"] = width;
                    report["height"] = height;
                    report["ink"] = InkRatio(bitmap);
                    report["colors"] = DistinctColors(bitmap);
                }

                return true;
            }
            catch (Exception e)
            {
                report["printWindowError"] = e.Message;
                return false;
            }
        }
        // 非白像素占比：接近 0 基本就是空窗口
        private static double InkRatio(Bitmap bitmap)
        {
            var samples = 0;
            var ink = 0;
            var stepX = Math.Max(1, bitmap.Width / 200);
            var stepY = Math.Max(1, bitmap.Height / 200);

            for (var y = 0; y < bitmap.Height; y += stepY)
            {
                for (var x = 0; x < bitmap.Width; x += stepX)
                {
                    var pixel = bitmap.GetPixel(x, y);
                    samples++;
                    if (pixel.R < 245 || pixel.G < 245 || pixel.B < 245) ink++;
                }
            }

            return samples == 0 ? 0 : Math.Round((double)ink / samples, 4);
        }

        private static int DistinctColors(Bitmap bitmap)
        {
            var seen = new HashSet<int>();
            var stepX = Math.Max(1, bitmap.Width / 120);
            var stepY = Math.Max(1, bitmap.Height / 120);

            for (var y = 0; y < bitmap.Height; y += stepY)
            {
                for (var x = 0; x < bitmap.Width; x += stepX)
                {
                    var pixel = bitmap.GetPixel(x, y);
                    seen.Add((pixel.R >> 3 << 10) | (pixel.G >> 3 << 5) | (pixel.B >> 3));
                }
            }

            return seen.Count;
        }

        private static Application CreateHostApplication()
        {
            var assembly = Assembly.LoadFrom(@"D:\Program Files (x86)\QuickLook\QuickLook.exe");
            var type = assembly.GetType("QuickLook.App")
                       ?? throw new InvalidOperationException("QuickLook.App not found");

            var application = (Application)Activator.CreateInstance(type);
            type.GetMethod("InitializeComponent", BindingFlags.Public | BindingFlags.Instance)?.Invoke(application, null);
            return application;
        }

        private static void LoadPlugins(Dictionary<string, object> report)
        {
            var loaded = new List<string>();
            var failed = new List<string>();

            foreach (var root in Roots)
            {
                if (!Directory.Exists(root)) continue;

                foreach (var directory in Directory.GetDirectories(root))
                {
                    var dll = Directory.GetFiles(directory, "QuickLook.Plugin.*.dll", SearchOption.TopDirectoryOnly)
                        .OrderByDescending(p => new FileInfo(p).Length)
                        .FirstOrDefault();
                    if (dll == null) continue;

                    try
                    {
                        var assembly = Assembly.LoadFrom(dll);
                        var types = assembly.GetTypes()
                            .Where(t => typeof(IViewer).IsAssignableFrom(t) && !t.IsAbstract && !t.IsInterface);

                        foreach (var type in types)
                        {
                            IViewer instance;
                            try { instance = (IViewer)Activator.CreateInstance(type); }
                            catch (Exception e)
                            {
                                failed.Add(Path.GetFileNameWithoutExtension(dll) + ": " + (e.InnerException?.Message ?? e.Message));
                                continue;
                            }

                            Plugins.Add(instance);
                            PluginNames[instance] = Path.GetFileNameWithoutExtension(dll);
                            loaded.Add(Path.GetFileNameWithoutExtension(dll));
                        }
                    }
                    catch (Exception e)
                    {
                        failed.Add(Path.GetFileName(dll) + ": " + e.Message);
                    }
                }
            }

            Plugins.Sort((a, b) => b.Priority.CompareTo(a.Priority));
            report["plugins"] = loaded.Count;
            report["loadFailures"] = string.Join(" | ", failed);
        }

        private static Assembly ResolveAssembly(object sender, ResolveEventArgs args)
        {
            var name = new AssemblyName(args.Name).Name + ".dll";

            foreach (var root in Roots)
            {
                if (!Directory.Exists(root)) continue;

                var direct = Path.Combine(root, name);
                if (File.Exists(direct)) return Assembly.LoadFrom(direct);

                foreach (var directory in Directory.GetDirectories(root))
                {
                    var candidate = Path.Combine(directory, name);
                    if (File.Exists(candidate)) return Assembly.LoadFrom(candidate);
                }
            }

            var install = Path.Combine(@"D:\Program Files (x86)\QuickLook", name);
            return File.Exists(install) ? Assembly.LoadFrom(install) : null;
        }

        private static string Describe(Exception exception)
        {
            var builder = new StringBuilder(exception.GetType().Name + ": " + exception.Message);
            var inner = exception.InnerException;
            var depth = 0;

            while (inner != null && depth < 3)
            {
                builder.Append(" <- ").Append(inner.GetType().Name).Append(": ").Append(inner.Message);
                inner = inner.InnerException;
                depth++;
            }

            return builder.ToString();
        }

        private static string Serialize(Dictionary<string, object> report)
        {
            var builder = new StringBuilder("{\n");
            var first = true;

            foreach (var pair in report)
            {
                if (!first) builder.Append(",\n");
                first = false;
                builder.Append("  \"").Append(pair.Key).Append("\": ");
                builder.Append(Json(pair.Value));
            }

            builder.Append("\n}\n");
            return builder.ToString();
        }

        private static string Json(object value)
        {
            if (value == null) return "null";
            if (value is bool b) return b ? "true" : "false";
            if (value is int || value is long || value is double)
                return Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture);

            var text = value.ToString().Replace("\\", "\\\\").Replace("\"", "\\\"").Replace("\r", "\\r").Replace("\n", "\\n");
            return "\"" + text + "\"";
        }
    }
}













