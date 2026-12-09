// QuickLook front-end for qlbake.
//
// QuickLook only loads .NET Framework assemblies, so a Rust rewrite cannot own
// the plugin slot itself. This class is the whole .NET surface: it answers
// CanHandle, asks qlbake.exe to bake a temporary copy, and then hands that copy
// to the stock OfficeViewer plugin through reflection.

using QuickLook.Common.Plugin;
using System;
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

        private static Type _innerType;
        private static bool _innerTypeSearched;

        private object _inner;
        private MethodInfo _innerPrepare;
        private MethodInfo _innerView;
        private MethodInfo _innerCleanup;

        private string _bakedPath;

        // Runs after the stock OfficeViewer (priority 0) and after any other
        // third-party viewer that claims the same formats.
        public int Priority => 10;

        public void Init()
        {
            Log("Init (helper: " + BakeRunner.ExecutablePath + ")");
            EnsureInner();
            PruneTempFiles(TimeSpan.FromHours(1));
        }

        public bool CanHandle(string path)
        {
            if (string.IsNullOrEmpty(path) || Directory.Exists(path)) return false;

            var extension = Path.GetExtension(path);
            if (extension == null) return false;

            var normalized = extension.ToLowerInvariant();
            if (EnsureInner() == null) return false;
            if (!BakeRunner.IsAvailable()) return false;

            if (WordFormats.Contains(normalized)) return true;

            // spreadsheets: only take over when the stock preview would show zeros
            if (SpreadsheetFormats.Contains(normalized)) return BakeRunner.HasStaleFormulaCells(path);

            return false;
        }

        public void Prepare(string path, ContextObject context)
        {
            var inner = EnsureInner();
            if (inner == null) Bypass(path, context);
            else _innerPrepare?.Invoke(inner, new object[] { path, context });
        }

        public void View(string path, ContextObject context)
        {
            var inner = EnsureInner();
            if (inner == null)
            {
                Bypass(path, context);
                return;
            }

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

            if (!string.IsNullOrEmpty(_bakedPath) && !DeleteFile(_bakedPath))
                Log("Cleanup: temp copy still locked, will be pruned later - " + _bakedPath);

            _bakedPath = null;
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

        private static void Bypass(string path, ContextObject context)
        {
            context.Title = Path.GetFileName(path);
            context.IsBusy = false;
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
