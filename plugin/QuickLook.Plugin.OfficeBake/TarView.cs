// .tar preview.
//
// The stock ArchiveViewer folds PAX/GNU metadata records into its totals, so a
// three-file archive reports more folders and files than it contains. This
// listing drops those records and shows the real tree.

using QuickLook.Common.Plugin;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text;
using System.Windows;

namespace QuickLook.Plugin.OfficeBake
{
    internal static class TarView
    {
        public static FrameworkElement Create(string path, ContextObject context)
        {
            var dark = ViewKit.IsDark(context);
            string temporary = null;

            try
            {
                var source = path;
                if (IsCompressed(path))
                {
                    temporary = Decompress(path);
                    if (temporary == null)
                    {
                        return ViewKit.Page(
                            Path.GetFileName(path),
                            "gzip 压缩包",
                            ViewKit.Message("这个 gzip 文件里不是 tar 归档，无法按压缩包列出内容。", dark),
                            dark);
                    }

                    source = temporary;
                }

                var json = BakeRunner.Capture("tar " + BakeRunner.QuotePath(source));
                var listing = Parse(json);

                var rows = new List<Row>();
                if (listing.Entries != null)
                {
                    foreach (var entry in listing.Entries)
                    {
                        var isDirectory = entry.Kind == "dir";
                        rows.Add(new Row
                        {
                            Name = isDirectory ? entry.Path + "/" : entry.Path,
                            Size = isDirectory ? "—" : (entry.Kind == "link" ? "链接" : ViewKit.Size(entry.Size)),
                        });

                        if (rows.Count >= 20000) break;
                    }
                }

                var subtitle = string.Format(
                    CultureInfo.InvariantCulture,
                    "{0} 个文件夹 · {1} 个文件 · {2}",
                    ViewKit.Count(listing.Folders),
                    ViewKit.Count(listing.Files),
                    ViewKit.Size(listing.Bytes));

                if (listing.Skipped > 0)
                {
                    subtitle += string.Format(
                        CultureInfo.InvariantCulture,
                        " · 已忽略 {0} 条 PAX/GNU 元数据记录",
                        ViewKit.Count(listing.Skipped));
                }

                if (listing.Entries != null && listing.Entries.Length > rows.Count)
                {
                    subtitle += " · 仅显示前 " + ViewKit.Count(rows.Count) + " 条";
                }

                var body = ViewKit.Table(
                    dark,
                    "路径",
                    "大小",
                    theme => ViewKit.ItemTemplate(ViewKit.Row("Name", "Size", theme)),
                    rows);

                return ViewKit.Page(Path.GetFileName(path), subtitle, body, dark);
            }
            catch (Exception e)
            {
                Plugin.Log("TarView: " + e);
                return ViewKit.Page(Path.GetFileName(path), "无法读取这个 tar", ViewKit.Message(ViewKit.ErrorText(e.Message), dark), dark);
            }
            finally
            {
                if (temporary != null)
                {
                    try
                    {
                        File.Delete(temporary);
                    }
                    catch
                    {
                        // ignored
                    }
                }
            }
        }

        private static bool IsCompressed(string path)
        {
            var name = Path.GetFileName(path).ToLowerInvariant();
            return name.EndsWith(".tar.gz") || name.EndsWith(".tgz");
        }

        /// <summary>Unpacks .tar.gz to a temp file; null when the stream is not a tar.</summary>
        private static string Decompress(string path)
        {
            var target = Path.Combine(Path.GetTempPath(), "QuickLook", "OfficeBake", Guid.NewGuid().ToString("N") + ".tar");
            Directory.CreateDirectory(Path.GetDirectoryName(target));

            using (var input = File.OpenRead(path))
            using (var gzip = new GZipStream(input, CompressionMode.Decompress))
            using (var output = File.Create(target))
            {
                var buffer = new byte[64 * 1024];
                var total = 0L;
                int read;
                while ((read = gzip.Read(buffer, 0, buffer.Length)) > 0)
                {
                    total += read;
                    if (total > 512L * 1024 * 1024)
                    {
                        output.Close();
                        File.Delete(target);
                        return null;
                    }

                    output.Write(buffer, 0, read);
                }
            }

            if (new FileInfo(target).Length < 512)
            {
                File.Delete(target);
                return null;
            }

            return target;
        }

        internal sealed class Row
        {
            public string Name { get; set; }
            public string Size { get; set; }
        }

        [DataContract]
        internal sealed class Listing
        {
            [DataMember(Name = "entries")] public Entry[] Entries;
            [DataMember(Name = "folders")] public int Folders;
            [DataMember(Name = "files")] public int Files;
            [DataMember(Name = "bytes")] public long Bytes;
            [DataMember(Name = "skipped")] public int Skipped;
        }

        [DataContract]
        internal sealed class Entry
        {
            [DataMember(Name = "path")] public string Path = string.Empty;
            [DataMember(Name = "kind")] public string Kind = string.Empty;
            [DataMember(Name = "size")] public long Size;
        }

        private static Listing Parse(string json)
        {
            using (var stream = new MemoryStream(Encoding.UTF8.GetBytes(json)))
            {
                var serializer = new DataContractJsonSerializer(typeof(Listing));
                return (Listing)serializer.ReadObject(stream);
            }
        }
    }
}
