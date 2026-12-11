// Runs the Rust helper (qlbake.exe) that ships next to this assembly.
//
// The helper owns all package surgery; this class only turns its exit codes into
// booleans and keeps a tiny cache so CanHandle does not re-scan the same file.

using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Text;

namespace QuickLook.Plugin.OfficeBake
{
    internal static class BakeRunner
    {
        private const int TimeoutMilliseconds = 30000;

        private static readonly object CacheLock = new object();
        private static string _cachedPath;
        private static long _cachedTicks;
        private static bool _cachedResult;

        public static string ExecutablePath
        {
            get
            {
                var directory = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
                return Path.Combine(directory ?? string.Empty, "qlbake.exe");
            }
        }

        public static bool IsAvailable()
        {
            return File.Exists(ExecutablePath);
        }

        public static bool HasRotation(string path)
        {
            return Run("has-rotation " + Quote(path), out _) == 0;
        }

        /// <summary>
        /// True when the workbook has at least one formula cell without a cached
        /// result. Cached per file so a quick selection sweep does not spawn a
        /// process for every key press.
        /// </summary>
        public static bool HasStaleFormulaCells(string path)
        {
            long ticks;
            try
            {
                ticks = File.GetLastWriteTimeUtc(path).Ticks;
            }
            catch
            {
                return false;
            }

            lock (CacheLock)
            {
                if (_cachedPath == path && _cachedTicks == ticks) return _cachedResult;
            }

            string stdout;
            var exitCode = Run("scan " + Quote(path), out stdout);
            var result = exitCode == 0 && !string.IsNullOrEmpty(stdout) && !stdout.Contains("\"sheets\":[]");

            lock (CacheLock)
            {
                _cachedPath = path;
                _cachedTicks = ticks;
                _cachedResult = result;
            }

            return result;
        }

        public static bool BakeRotation(string source, string destination)
        {
            return Run("rotation " + Quote(source) + " " + Quote(destination), out _) == 0
                   && File.Exists(destination);
        }

        /// <summary>
        /// True when the deck's theme leaves the East Asian font slot empty, which
        /// makes Syncfusion drop every CJK run from the converted PDF.
        /// </summary>
        public static bool HasEmptyThemeFont(string path)
        {
            return Run("needs-ea-font " + Quote(path), out _) == 0;
        }

        public static bool BakeSlides(string source, string destination)
        {
            return Run("pptx " + Quote(source) + " " + Quote(destination), out _) == 0
                   && File.Exists(destination);
        }

        public static bool BakeFormula(string source, string destination, string valuesPath)
        {
            var arguments = "formula " + Quote(source) + " " + Quote(destination) + " " + Quote(valuesPath);
            return Run(arguments, out _) == 0 && File.Exists(destination);
        }

        /// <summary>
        /// Runs a command whose whole purpose is the JSON it prints (torrent,
        /// tar). Throws with the helper's message when the exit code is non-zero.
        /// </summary>
        public static string Capture(string arguments)
        {
            string stdout;
            var exitCode = Run(arguments, out stdout);
            if (exitCode != 0)
            {
                throw new InvalidOperationException(string.IsNullOrEmpty(stdout)
                    ? "helper exited with " + exitCode
                    : stdout);
            }

            return stdout;
        }

        /// <summary>
        /// Runs a command that reports its own outcome through the exit code and a
        /// line of JSON (xmind). Here exit code 1 means "there is nothing to show",
        /// which the caller decides about, so it is not turned into an exception.
        /// </summary>
        public static int TryRun(string arguments, out string standardOutput)
        {
            return Run(arguments, out standardOutput);
        }

        public static string QuotePath(string path)
        {
            return Quote(path);
        }

        private static int Run(string arguments, out string standardOutput)
        {
            standardOutput = string.Empty;

            if (!File.Exists(ExecutablePath))
            {
                Log("helper missing: " + ExecutablePath);
                return -1;
            }

            try
            {
                var startInfo = new ProcessStartInfo(ExecutablePath, arguments)
                {
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    StandardOutputEncoding = Encoding.UTF8,
                    StandardErrorEncoding = Encoding.UTF8,
                    WorkingDirectory = Path.GetDirectoryName(ExecutablePath) ?? string.Empty,
                };

                using (var process = Process.Start(startInfo))
                {
                    if (process == null) return -1;

                    var output = new StringBuilder();
                    var error = new StringBuilder();
                    process.OutputDataReceived += (_, e) => { if (e.Data != null) output.AppendLine(e.Data); };
                    process.ErrorDataReceived += (_, e) => { if (e.Data != null) error.AppendLine(e.Data); };
                    process.BeginOutputReadLine();
                    process.BeginErrorReadLine();

                    if (!process.WaitForExit(TimeoutMilliseconds))
                    {
                        try
                        {
                            process.Kill();
                        }
                        catch
                        {
                            // ignored
                        }

                        Log("helper timed out: " + arguments);
                        return -1;
                    }

                    process.WaitForExit();
                    standardOutput = output.ToString().Trim();

                    if (error.Length > 0) Log("helper stderr: " + error.ToString().Trim());

                    return process.ExitCode;
                }
            }
            catch (Exception e)
            {
                Log("helper failed: " + e.Message);
                return -1;
            }
        }

        private static string Quote(string path)
        {
            return "\"" + path + "\"";
        }

        internal static void Log(string message)
        {
            Plugin.Log("BakeRunner: " + message);
        }
    }
}
