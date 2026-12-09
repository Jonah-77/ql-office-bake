// .torrent preview.
//
// The stock TorrentViewer plugin (v1.0.4, built against QuickLook 3.x) throws a
// NullReferenceException inside View() for every file under QuickLook 4.5, so
// the preview falls back to the generic file card. This viewer parses the seed
// with qlbake and lists what is actually inside it.

using QuickLook.Common.Plugin;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text;
using System.Windows;

namespace QuickLook.Plugin.OfficeBake
{
    internal static class TorrentView
    {
        public static FrameworkElement Create(string path, ContextObject context)
        {
            var dark = ViewKit.IsDark(context);

            TorrentInfo info;
            try
            {
                var json = BakeRunner.Capture("torrent " + BakeRunner.QuotePath(path));
                info = Parse(json);
            }
            catch (System.Exception e)
            {
                Plugin.Log("TorrentView: " + e);
                return ViewKit.Page("种子文件", "无法解析这个 .torrent", ViewKit.Message(ViewKit.ErrorText(e.Message), dark), dark);
            }

            var files = new List<Row>();
            if (info.Files != null)
            {
                foreach (var file in info.Files)
                {
                    files.Add(new Row
                    {
                        Name = string.IsNullOrEmpty(file.Path) ? "(未命名)" : file.Path,
                        Size = ViewKit.Size(file.Size.GetValueOrDefault()),
                    });
                }
            }

            var pieceLength = info.PieceLength.GetValueOrDefault();
            var pieceCount = info.PieceCount.GetValueOrDefault();
            var pieces = pieceLength > 0
                ? string.Format(
                    CultureInfo.InvariantCulture,
                    "分块 {0} · {1} 个分块",
                    ViewKit.Size(pieceLength),
                    ViewKit.Count(pieceCount))
                : ViewKit.Count(pieceCount) + " 个分块";

            var subtitle = string.Format(
                CultureInfo.InvariantCulture,
                "总大小 {0} · {1} 个文件 · {2}",
                ViewKit.Size(info.TotalSize.GetValueOrDefault()),
                ViewKit.Count(files.Count),
                pieces);

            if (info.Trackers != null && info.Trackers.Length > 0)
            {
                subtitle += "\nTracker：" + string.Join("  ·  ", info.Trackers);
            }

            if (!string.IsNullOrEmpty(info.Comment))
            {
                subtitle += "\n备注：" + info.Comment;
            }

            var body = ViewKit.Table(
                dark,
                "文件",
                "大小",
                theme => ViewKit.ItemTemplate(ViewKit.Row("Name", "Size", theme)),
                files);

            return ViewKit.Page(string.IsNullOrEmpty(info.Name) ? "种子文件" : info.Name, subtitle, body, dark);
        }

        internal sealed class Row
        {
            public string Name { get; set; }
            public string Size { get; set; }
        }

        [DataContract]
        internal sealed class TorrentInfo
        {
            [DataMember(Name = "name")] public string Name = string.Empty;
            [DataMember(Name = "trackers")] public string[] Trackers;
            [DataMember(Name = "comment")] public string Comment;
            [DataMember(Name = "createdBy")] public string CreatedBy;
            [DataMember(Name = "creationDate")] public long? CreationDate;
            [DataMember(Name = "pieceLength")] public long? PieceLength;
            [DataMember(Name = "pieceCount")] public int? PieceCount;
            [DataMember(Name = "totalSize")] public long? TotalSize;
            [DataMember(Name = "files")] public TorrentFile[] Files;
        }

        [DataContract]
        internal sealed class TorrentFile
        {
            [DataMember(Name = "path")] public string Path = string.Empty;
            [DataMember(Name = "size")] public long? Size;
        }

        private static TorrentInfo Parse(string json)
        {
            using (var stream = new System.IO.MemoryStream(Encoding.UTF8.GetBytes(json)))
            {
                var serializer = new DataContractJsonSerializer(typeof(TorrentInfo));
                return (TorrentInfo)serializer.ReadObject(stream);
            }
        }
    }
}
