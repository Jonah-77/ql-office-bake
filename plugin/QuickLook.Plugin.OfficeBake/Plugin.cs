// QuickLook front-end for qlbake.
//
// QuickLook only loads .NET Framework assemblies, so a Rust rewrite cannot own
// the plugin slot itself. This class is the whole .NET surface: it answers
// CanHandle, asks qlbake.exe to bake a temporary copy, and then hands that copy
// to the stock OfficeViewer plugin through reflection.

using QuickLook.Common.Plugin;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;

namespace QuickLook.Plugin.OfficeBake
{
    public class Plugin : IViewer
    {
        private const string InnerTypeName = "QuickLook.Plugin.OfficeViewer.Plugin";

        private static readonly string[] WordFormats = { ".docx", ".docm" };
        private static readonly string[] SpreadsheetFormats = { ".xlsx", ".xlsm" };
        private static readonly string[] SlideFormats = { ".pptx", ".pptm" };

        // Formats whose stock viewer is broken enough that this plugin draws its
        // own list/scene instead of delegating (see TorrentView, TarView,
        // MeshView and EpubView).
        private static readonly string[] TorrentFormats = { ".torrent" };
        private static readonly string[] MeshFormats = { ".stl", ".obj" };
        private static readonly string[] BookFormats = { ".epub" };

        // The .xmind preview picture also comes from the helper; the stock viewer
        // for it is gone and the binary viewer claims the extension otherwise.
        private static readonly string[] MapFormats = { ".xmind" };

        private static Type _innerType;
        private static bool _innerTypeSearched;
        private static bool _resolverHooked;
        private static bool? _wordPdfEnabled;

        private object _inner;
        private MethodInfo _innerPrepare;
        private MethodInfo _innerView;
        private MethodInfo _innerCleanup;

        private string _bakedPath;
        private XMindView.Thumbnail _thumbnail;
        private string _pdfPath;

        // Runs after the stock OfficeViewer (priority 0) and after any other
        // third-party viewer that claims the same formats.
        public int Priority => 10;

        public void Init()
        {
            EnsureDependencyResolver();
            Log("Init (helper: " + BakeRunner.ExecutablePath + ")");
            EnsureInner();
            PruneTempFiles(TimeSpan.FromHours(1));
        }

        public bool CanHandle(string path)
        {
            if (string.IsNullOrEmpty(path) || Directory.Exists(path)) return false;

            EnsureDependencyResolver();

            var extension = Path.GetExtension(path);
            if (extension == null) return false;

            var normalized = extension.ToLowerInvariant();

            // formats this plugin renders itself need neither OfficeViewer nor
            // the helper's baking commands, but every one of them calls qlbake -
            // without it, leave the file to whatever else is installed
            if (TakeoverKind(path, normalized) != Takeover.None) return BakeRunner.IsAvailable();

            if (EnsureInner() == null) return false;
            if (!BakeRunner.IsAvailable()) return false;

            if (WordFormats.Contains(normalized)) return true;

            // spreadsheets: only take over when the stock preview would show zeros
            if (SpreadsheetFormats.Contains(normalized)) return BakeRunner.HasStaleFormulaCells(path);

            // decks: only take over when the theme has no East Asian font, in which
            // case the converted PDF loses every Chinese character
            if (SlideFormats.Contains(normalized)) return BakeRunner.HasEmptyThemeFont(path);

            return false;
        }

        public void Prepare(string path, ContextObject context)
        {
            var kind = TakeoverKind(path, Path.GetExtension(path)?.ToLowerInvariant());
            if (kind == Takeover.Map)
            {
                context.Title = Path.GetFileName(path);
                context.IsBusy = true;

                // The window has to be sized for the picture and the picture has to
                // exist before the window does, so this takeover does its work here
                // rather than in View.
                var thumbnail = ExtractThumbnail(path);
                context.PreferredSize = thumbnail.Ok
                    ? XMindView.PreferredSize(thumbnail.Width, thumbnail.Height)
                    : XMindView.PreferredSize(0, 0);
                context.CanResize = true;
                return;
            }

            if (kind != Takeover.None)
            {
                context.Title = Path.GetFileName(path);
                context.IsBusy = true;

                // QuickLook sizes the window from PreferredSize while it is being
                // created, which happens after Prepare and before View - setting it
                // in View is too late and leaves every takeover preview at the
                // 400x200 fallback.
                context.PreferredSize = PreferredSizeFor(kind);
                context.CanResize = true;
                return;
            }

            var inner = EnsureInner();

            // QuickLook ships as a 32-bit process, so a 64-bit Office preview
            // handler cannot load and OfficeViewer silently falls back to its own
            // Syncfusion rich-text layout: no print layout, dashed cell borders
            // gone, images stretched to the text column. Exporting the document the
            // way Word/WPS would print it and drawing those pages keeps the preview
            // identical to the paper copy.
            if (WordFormats.Contains(Path.GetExtension(path)?.ToLowerInvariant() ?? string.Empty) &&
                WordPdfEnabled() &&
                PrepareWordPdf(path, context))
            {
                return;
            }

            if (inner == null) Bypass(path, context);
            else _innerPrepare?.Invoke(inner, new object[] { path, context });
        }

        /// <summary>
        /// A list of rows wants a wide, moderately tall window; a book wants a
        /// page-shaped one; a mesh wants room in both directions.
        /// </summary>
        private static System.Windows.Size PreferredSizeFor(Takeover kind)
        {
            switch (kind)
            {
                case Takeover.Torrent: return new System.Windows.Size(780, 460);
                case Takeover.Archive: return new System.Windows.Size(880, 580);
                case Takeover.Mesh: return new System.Windows.Size(900, 660);
                case Takeover.Book: return new System.Windows.Size(820, 900);
                case Takeover.Map: return new System.Windows.Size(520, 380);
                default: return new System.Windows.Size(900, 640);
            }
        }

        public void View(string path, ContextObject context)
        {
            var kind = TakeoverKind(path, Path.GetExtension(path)?.ToLowerInvariant());
            if (kind != Takeover.None)
            {
                ViewTakeover(path, context, kind);
                return;
            }

            var inner = EnsureInner();
            if (inner == null)
            {
                Bypass(path, context);
                return;
            }

            if (WordFormats.Contains(Path.GetExtension(path)?.ToLowerInvariant() ?? string.Empty) && TryViewWordPdf(path, context))
                return;

            var openPath = path;
            try
            {
                PruneTempFiles(TimeSpan.FromMinutes(10));
                openPath = Bake(path) ?? path;
            }
            catch (Exception e)
            {
                Log("View: bake failed - " + e);
                openPath = path;
            }

            try
            {
                _innerView.Invoke(inner, new object[] { openPath, context });
            }
            catch (Exception e)
            {
                Log("View: inner renderer failed - " + e);
                if (openPath == path) throw;

                DeleteFile(openPath);
                _bakedPath = null;
                _innerView.Invoke(inner, new object[] { path, context });
            }

            context.Title = Path.GetFileName(path);
        }

        /// <summary>
        /// Word previews go through the print layout instead of OfficeViewer's own
        /// renderer, unless the switch was turned off for troubleshooting.
        /// </summary>
        private static bool WordPdfEnabled()
        {
            if (_wordPdfEnabled.HasValue) return _wordPdfEnabled.Value;

            var flag = Environment.GetEnvironmentVariable("QL_OFFICEBAKE_WORD_PDF");
            _wordPdfEnabled = !(flag == "0" || string.Equals(flag, "false", StringComparison.OrdinalIgnoreCase));
            return _wordPdfEnabled.Value;
        }

        private bool PrepareWordPdf(string path, ContextObject context)
        {
            if (!WordPdfEnabled()) return false;

            context.Title = Path.GetFileName(path);
            context.IsBusy = true;
            context.CanResize = true;

            var pdf = ConvertWordToPdf(path);
            if (string.IsNullOrEmpty(pdf)) return false;

            _pdfPath = pdf;
            try
            {
                // A page-shaped window is taller than a laptop screen once the sheet
                // is A4, so it is scaled down to fit the desktop; otherwise the
                // preview opens with its frame off screen and resizing fights it.
                var page = PdfView.PagePreferredSize(pdf);
                var work = System.Windows.SystemParameters.WorkArea;
                var maxWidth = Math.Max(560, work.Width * 0.85);
                var maxHeight = Math.Max(480, work.Height * 0.88);

                var fit = Math.Min(1.0, Math.Min(maxWidth / page.Width, maxHeight / page.Height));
                context.PreferredSize = new System.Windows.Size(
                    Math.Round(page.Width * fit), Math.Round(page.Height * fit));
            }
            catch (Exception e)
            {
                Log("Prepare: page size unavailable - " + e.Message);
            }

            Log("Prepare: word as pdf " + Path.GetFileName(path));
            return true;
        }

        private bool TryViewWordPdf(string path, ContextObject context)
        {
            if (!WordPdfEnabled()) return false;

            if (string.IsNullOrEmpty(_pdfPath) || !File.Exists(_pdfPath))
            {
                var export = ConvertWordToPdf(path);
                if (string.IsNullOrEmpty(export)) return false;
                _pdfPath = export;
            }

            try
            {
                // The page is rasterised at exactly the size it occupies on screen,
                // so it is never magnified from a smaller bitmap.
                context.ViewerContent = PdfView.Create(_pdfPath);
                context.Title = Path.GetFileName(path);
                context.IsBusy = false;
                Log("View: word as pdf " + Path.GetFileName(path));
                return true;
            }
            catch (Exception e)
            {
                Log("View: pdf rendering failed - " + e);
                return false;
            }
        }

        /// <summary>
        /// Exports the document with WPS first and Word second, caching the result
        /// next to the temporary copies so paging through a folder stays instant.
        /// </summary>
        private static string ConvertWordToPdf(string source)
        {
            string stamp;
            try
            {
                stamp = File.GetLastWriteTimeUtc(source).Ticks + "-" + new FileInfo(source).Length;
            }
            catch
            {
                stamp = "0";
            }

            var directory = TempDirectory();
            var target = Path.Combine(directory, "docx-" + ShortHash(source.ToLowerInvariant() + "|" + stamp) + ".pdf");
            if (File.Exists(target)) return target;

            try
            {
                Directory.CreateDirectory(directory);
            }
            catch (Exception e)
            {
                Log("Pdf: temp directory unavailable - " + e.Message);
                return null;
            }

            foreach (var progId in new[] { "KWPS.Application", "Word.Application" })
            {
                var staging = target + "." + Guid.NewGuid().ToString("N") + ".part";
                try
                {
                    if (!ExportWith(progId, source, staging)) continue;

                    if (File.Exists(target)) DeleteFile(target);
                    File.Move(staging, target);
                    Log("Pdf: exported with " + progId + " " + Path.GetFileName(source));
                    return target;
                }
                catch (Exception e)
                {
                    Log("Pdf: " + progId + " failed - " + e.Message);
                }
                finally
                {
                    DeleteFile(staging);
                }
            }

            return null;
        }

        private static bool ExportWith(string progId, string source, string target)
        {
            object app = null;
            try
            {
                var type = Type.GetTypeFromProgID(progId, false);
                if (type == null) return false;

                app = Activator.CreateInstance(type);
                TrySet(app, "Visible", false);
                TrySet(app, "DisplayAlerts", 0);

                var documents = type.InvokeMember("Documents", BindingFlags.GetProperty, null, app, null);
                object document = null;
                try
                {
                    document = documents.GetType().InvokeMember("Open", BindingFlags.InvokeMethod, null, documents, new object[] { source });

                    var documentType = document.GetType();
                    try
                    {
                        var fields = documentType.InvokeMember("Fields", BindingFlags.GetProperty, null, document, null);
                        fields.GetType().InvokeMember("Update", BindingFlags.InvokeMethod, null, fields, null);
                    }
                    catch
                    {
                        // ignored: page fields only
                    }

                    try
                    {
                        documentType.InvokeMember("ExportAsFixedFormat", BindingFlags.InvokeMethod, null, document, new object[] { target, 17 });
                    }
                    catch
                    {
                        documentType.InvokeMember("SaveAs", BindingFlags.InvokeMethod, null, document, new object[] { target, 17 });
                    }

                    try
                    {
                        documentType.InvokeMember("Saved", BindingFlags.SetProperty, null, document, new object[] { true });
                    }
                    catch
                    {
                        // ignored
                    }
                }
                finally
                {
                    if (document != null)
                    {
                        try
                        {
                            document.GetType().InvokeMember("Close", BindingFlags.InvokeMethod, null, document, new object[] { 0 });
                        }
                        catch
                        {
                            // ignored
                        }
                    }
                }

                return File.Exists(target) && new FileInfo(target).Length > 1024;
            }
            catch (Exception e)
            {
                Log("Pdf: " + progId + " - " + e.Message);
                return false;
            }
            finally
            {
                if (app != null)
                {
                    try
                    {
                        app.GetType().InvokeMember("Quit", BindingFlags.InvokeMethod, null, app, null);
                    }
                    catch
                    {
                        // ignored
                    }
                }
            }
        }

        private static void TrySet(object target, string name, object value)
        {
            try
            {
                target.GetType().InvokeMember(name, BindingFlags.SetProperty, null, target, new[] { value });
            }
            catch
            {
                // ignored: not every host exposes Visible / DisplayAlerts
            }
        }

        private static string ShortHash(string text)
        {
            using (var sha = System.Security.Cryptography.SHA1.Create())
            {
                var bytes = sha.ComputeHash(System.Text.Encoding.UTF8.GetBytes(text));
                var builder = new System.Text.StringBuilder(20);
                for (var i = 0; i < 10; i++) builder.Append(bytes[i].ToString("x2"));
                return builder.ToString();
            }
        }


        private enum Takeover
        {
            None,
            Torrent,
            Archive,
            Mesh,
            Book,
            Map,
        }

        private static Takeover TakeoverKind(string path, string extension)
        {
            if (string.IsNullOrEmpty(extension)) return Takeover.None;

            if (TorrentFormats.Contains(extension)) return Takeover.Torrent;
            if (MeshFormats.Contains(extension)) return Takeover.Mesh;
            if (BookFormats.Contains(extension)) return Takeover.Book;
            if (MapFormats.Contains(extension)) return Takeover.Map;

            // gzip alone is a text preview in QuickLook; only .tar.gz / .tgz are
            // archive listings
            if (extension == ".tar") return Takeover.Archive;
            if (extension == ".gz" || extension == ".tgz")
            {
                var name = Path.GetFileName(path).ToLowerInvariant();
                if (name.EndsWith(".tar.gz") || name.EndsWith(".tgz")) return Takeover.Archive;
            }

            return Takeover.None;
        }

        private void ViewTakeover(string path, ContextObject context, Takeover kind)
        {
            System.Windows.FrameworkElement element;
            try
            {
                switch (kind)
                {
                    case Takeover.Torrent:
                        element = TorrentView.Create(path, context);
                        break;
                    case Takeover.Archive:
                        element = TarView.Create(path, context);
                        break;
                    case Takeover.Mesh:
                        element = MeshView.Create(path, context);
                        break;
                    case Takeover.Book:
                        element = EpubView.Create(path, context);
                        break;
                    case Takeover.Map:
                        element = XMindView.Create(path, context, _thumbnail);
                        break;
                    default:
                        element = null;
                        break;
                }
            }
            catch (Exception e)
            {
                Log("View: takeover viewer failed - " + e);
                element = ViewKit.Message("这个文件暂时无法预览。", ViewKit.IsDark(context));
            }

            context.ViewerContent = element;
            context.Title = Path.GetFileName(path);
            context.PreferredSize = kind == Takeover.Map && _thumbnail != null && _thumbnail.Ok
                ? XMindView.PreferredSize(_thumbnail.Width, _thumbnail.Height)
                : PreferredSizeFor(kind);
            context.CanResize = true;
            context.IsBusy = false;
            Log("View: takeover " + kind + " " + Path.GetFileName(path));
        }

        public void Cleanup()
        {
            try
            {
                _innerCleanup?.Invoke(_inner, null);
            }
            catch
            {
                // ignored
            }

            try
            {
                PdfView.Close();
            }
            catch
            {
                // ignored
            }

            if (!string.IsNullOrEmpty(_bakedPath) && !DeleteFile(_bakedPath))
                Log("Cleanup: temp copy still locked, will be pruned later - " + _bakedPath);

            _bakedPath = null;

            DeleteThumbnail();
        }

        /// <summary>Returns the temporary copy to preview, or null when untouched.</summary>
        private string Bake(string path)
        {
            var extension = Path.GetExtension(path)?.ToLowerInvariant() ?? string.Empty;
            var temporary = NewTempPath(extension);

            var baked = false;
            if (WordFormats.Contains(extension))
            {
                // cheap pre-scan so a document without rotation is not even copied
                if (BakeRunner.HasRotation(path)) baked = BakeRunner.BakeRotation(path, temporary);
            }
            else if (SpreadsheetFormats.Contains(extension))
            {
                baked = BakeSheet(path, temporary);
            }
            else if (SlideFormats.Contains(extension))
            {
                if (BakeRunner.HasEmptyThemeFont(path)) baked = BakeRunner.BakeSlides(path, temporary);
            }

            if (!baked)
            {
                DeleteFile(temporary);
                Log("View: nothing to bake, pass-through " + Path.GetFileName(path));
                return null;
            }

            _bakedPath = temporary;
            Log("View: baked " + Path.GetFileName(path));
            return temporary;
        }

        private bool BakeSheet(string path, string temporary)
        {
            if (!BakeRunner.HasStaleFormulaCells(path)) return false;

            var valuesPath = temporary + ".values.json";
            try
            {
                var values = SheetValues.Compute(path);
                if (values == null)
                {
                    Log("View: nothing computed for " + Path.GetFileName(path));
                    return false;
                }

                File.WriteAllText(valuesPath, values, new System.Text.UTF8Encoding(false));
                return BakeRunner.BakeFormula(path, temporary, valuesPath);
            }
            finally
            {
                DeleteFile(valuesPath);
            }
        }

        /// <summary>
        /// Asks the helper for the preview picture inside an .xmind package. Never
        /// throws: a map saved without a picture, or one the helper cannot read,
        /// still gets a window that says so instead of a silent no-preview.
        /// </summary>
        private XMindView.Thumbnail ExtractThumbnail(string path)
        {
            DeleteThumbnail();

            var thumbnail = new XMindView.Thumbnail();
            _thumbnail = thumbnail;

            try
            {
                thumbnail.Path = NewTempPath(".png");

                string stdout;
                var exitCode = BakeRunner.TryRun(
                    "xmind " + BakeRunner.QuotePath(path) + " " + BakeRunner.QuotePath(thumbnail.Path),
                    out stdout);

                var payload = XMindView.Parse(stdout);

                // 0 = picture written, 1 = package has none, anything else = the
                // helper could not read the file at all (it prints why)
                if (exitCode == 0 && payload != null && payload.Width > 0 && payload.Height > 0)
                {
                    thumbnail.Width = payload.Width;
                    thumbnail.Height = payload.Height;
                }
                else if (exitCode == 1)
                {
                    thumbnail.Failure = payload != null && !string.IsNullOrEmpty(payload.Failure)
                        ? payload.Failure
                        : "这个思维导图没有内嵌缩略图，只有源文件结构。";
                }
                else
                {
                    thumbnail.Failure = string.IsNullOrEmpty(stdout)
                        ? "无法读取这个思维导图：qlbake 返回 " + exitCode
                        : ViewKit.ErrorText(stdout);
                }
            }
            catch (Exception e)
            {
                Log("Prepare: xmind extraction failed - " + e);
                thumbnail.Failure = ViewKit.ErrorText(e.Message);
            }

            if (!thumbnail.Ok)
            {
                DeleteFile(thumbnail.Path);
                thumbnail.Path = null;
                Log("Prepare: xmind " + thumbnail.Failure + " " + Path.GetFileName(path));
            }
            else
            {
                Log("Prepare: xmind " + thumbnail.Width + "x" + thumbnail.Height + " " + Path.GetFileName(path));
            }

            return thumbnail;
        }

        private void DeleteThumbnail()
        {
            if (_thumbnail != null && !DeleteFile(_thumbnail.Path))
                Log("Cleanup: thumbnail still locked, will be pruned later - " + _thumbnail.Path);

            _thumbnail = null;
        }

        private static void Bypass(string path, ContextObject context)
        {
            context.Title = Path.GetFileName(path);
            context.IsBusy = false;
        }

        /// <summary>
        /// The Syncfusion assemblies live in the OfficeViewer folder, which is not a
        /// probing path for this assembly. Without this hook the first spreadsheet
        /// preview fails with FileNotFoundException and the sheet is shown with its
        /// stale (zero) cached values; the second attempt only works because loading
        /// the renderer happens to pull XlsIO into the AppDomain.
        /// </summary>
        private static void EnsureDependencyResolver()
        {
            if (_resolverHooked) return;
            _resolverHooked = true;

            AppDomain.CurrentDomain.AssemblyResolve += (sender, args) =>
            {
                string simpleName;
                try
                {
                    simpleName = new AssemblyName(args.Name).Name;
                }
                catch
                {
                    return null;
                }

                if (string.IsNullOrEmpty(simpleName)) return null;

                foreach (var directory in DependencyDirectories())
                {
                    var candidate = Path.Combine(directory, simpleName + ".dll");
                    if (!File.Exists(candidate)) continue;

                    try
                    {
                        return Assembly.LoadFrom(candidate);
                    }
                    catch (Exception e)
                    {
                        Log("AssemblyResolve: " + candidate + " - " + e.Message);
                    }
                }

                return null;
            };
        }

        private static IEnumerable<string> DependencyDirectories()
        {
            var own = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
            if (!string.IsNullOrEmpty(own)) yield return own;

            var baseDirectory = AppDomain.CurrentDomain.BaseDirectory;
            yield return baseDirectory;
            yield return Path.Combine(baseDirectory, "QuickLook.Plugin", "QuickLook.Plugin.PDFViewer");
            yield return Path.Combine(baseDirectory, "QuickLook.Plugin", "QuickLook.Plugin.HtmlViewer");
            yield return Path.Combine(baseDirectory, "QuickLook.Plugin", "QuickLook.Plugin.OfficeViewer");

            var plugins = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "pooi.moe", "QuickLook", "QuickLook.Plugin");

            yield return Path.Combine(plugins, "QuickLook.Plugin.PDFViewer");
            yield return Path.Combine(plugins, "QuickLook.Plugin.HtmlViewer");
            yield return Path.Combine(plugins, "QuickLook.Plugin.OfficeViewer");
        }

        private object EnsureInner()
        {
            if (_inner != null) return _inner;

            var type = FindInnerType();
            if (type == null) return null;

            try
            {
                var instance = Activator.CreateInstance(type);
                _innerPrepare = type.GetMethod("Prepare");
                _innerView = type.GetMethod("View");
                _innerCleanup = type.GetMethod("Cleanup");

                if (_innerView == null) return null;

                try
                {
                    type.GetMethod("Init")?.Invoke(instance, null);
                }
                catch (Exception e)
                {
                    Log("EnsureInner: inner Init failed - " + e);
                }

                _inner = instance;
                return _inner;
            }
            catch (Exception e)
            {
                Log("EnsureInner: failed to create inner plugin - " + e);
                return null;
            }
        }

        private static Type FindInnerType()
        {
            if (_innerTypeSearched) return _innerType;
            _innerTypeSearched = true;

            foreach (var assembly in AppDomain.CurrentDomain.GetAssemblies())
            {
                try
                {
                    var type = assembly.GetType(InnerTypeName, false);
                    if (type != null)
                    {
                        _innerType = type;
                        return type;
                    }
                }
                catch
                {
                    // ignored
                }
            }

            var candidates = new[]
            {
                Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "QuickLook.Plugin", "QuickLook.Plugin.OfficeViewer", "QuickLook.Plugin.OfficeViewer.dll"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "pooi.moe", "QuickLook", "QuickLook.Plugin", "QuickLook.Plugin.OfficeViewer", "QuickLook.Plugin.OfficeViewer.dll"),
            };

            foreach (var candidate in candidates.Where(File.Exists))
            {
                try
                {
                    var type = Assembly.LoadFrom(candidate).GetType(InnerTypeName, false);
                    if (type != null)
                    {
                        _innerType = type;
                        return type;
                    }
                }
                catch (Exception e)
                {
                    Log("FindInnerType: failed to load " + candidate + " - " + e.Message);
                }
            }

            Log("FindInnerType: OfficeViewer plugin not found");
            return null;
        }

        private static string NewTempPath(string extension)
        {
            var directory = TempDirectory();
            Directory.CreateDirectory(directory);
            return Path.Combine(directory, Guid.NewGuid().ToString("N") + extension);
        }

        private static void PruneTempFiles(TimeSpan maxAge)
        {
            try
            {
                var directory = TempDirectory();
                if (!Directory.Exists(directory)) return;

                foreach (var file in Directory.GetFiles(directory))
                {
                    if (DateTime.UtcNow - File.GetLastWriteTimeUtc(file) < maxAge) continue;
                    DeleteFile(file);
                }
            }
            catch
            {
                // ignored
            }
        }

        private static string TempDirectory()
        {
            return Path.Combine(Path.GetTempPath(), "QuickLook", "OfficeBake");
        }

        private static bool DeleteFile(string path)
        {
            try
            {
                if (string.IsNullOrEmpty(path) || !File.Exists(path)) return true;
                File.Delete(path);
                return !File.Exists(path);
            }
            catch
            {
                return false;
            }
        }

        internal static void Log(string message)
        {
            try
            {
                var file = Path.Combine(Path.GetTempPath(), "QL-OfficeBake.log");
                File.AppendAllText(file, DateTime.Now.ToString("s") + "  " + message + Environment.NewLine);
            }
            catch
            {
                // ignored
            }
        }
    }
}
