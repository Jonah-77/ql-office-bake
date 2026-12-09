// .stl / .obj preview.
//
// QuickLook's stock HelixViewer starts with the camera inside the model, so the
// first frame is a grey wall until the user drags to rotate. This viewer fits
// the camera to the bounding sphere on load and keeps drag/scroll controls.

using QuickLook.Common.Plugin;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Media3D;

namespace QuickLook.Plugin.OfficeBake
{
    internal static class MeshView
    {
        private const int MaxTriangles = 200000;

        public static FrameworkElement Create(string path, ContextObject context)
        {
            var dark = ViewKit.IsDark(context);

            Mesh mesh;
            try
            {
                mesh = MeshReader.Load(path);
            }
            catch (Exception e)
            {
                Plugin.Log("MeshView: " + e);
                return ViewKit.Page(Path.GetFileName(path), "无法读取这个模型", ViewKit.Message(ViewKit.ErrorText(e.Message), dark), dark);
            }

            if (mesh == null || mesh.Indices.Count == 0)
            {
                return ViewKit.Page(Path.GetFileName(path), "模型里没有可显示的三角形", ViewKit.Message("文件解析成功，但没有找到任何面。", dark), dark);
            }

            var subtitle = string.Format(
                CultureInfo.InvariantCulture,
                "{0} 个三角形 · {1} 个顶点 · 拖动旋转 / 滚轮缩放 / 双击复位{2}",
                ViewKit.Count(mesh.Triangles),
                ViewKit.Count(mesh.VertexCount),
                mesh.Truncated ? " · 模型过大，已抽样显示" : string.Empty);

            var viewport = new Viewport3D { ClipToBounds = true };
            var scene = new Model3DGroup();

            var geometry = Build(mesh);
            var material = new MaterialGroup();
            material.Children.Add(new DiffuseMaterial(new SolidColorBrush(dark
                ? Color.FromRgb(0xC8, 0xD2, 0xDE)
                : Color.FromRgb(0x8F, 0xA6, 0xC0))));
            material.Children.Add(new SpecularMaterial(new SolidColorBrush(Color.FromRgb(0xFF, 0xFF, 0xFF)), 32));

            var model = new GeometryModel3D { Geometry = geometry, Material = material, BackMaterial = material };
            scene.Children.Add(model);
            scene.Children.Add(new AmbientLight(Color.FromRgb(0x60, 0x60, 0x60)));
            scene.Children.Add(new DirectionalLight(Colors.White, new Vector3D(-0.4, -0.7, -0.6)));
            scene.Children.Add(new DirectionalLight(Color.FromRgb(0x50, 0x50, 0x50), new Vector3D(0.6, 0.5, 0.4)));

            var body = new ModelVisual3D { Content = scene };
            viewport.Children.Add(body);

            var camera = new OrthographicCamera();
            viewport.Camera = camera;

            var yaw = new AxisAngleRotation3D(new Vector3D(0, 1, 0), -30);
            var pitch = new AxisAngleRotation3D(new Vector3D(1, 0, 0), 12);

            // Rotating about the world origin moves a model that was not modelled
            // around its own centre right off the camera axis, which is why a cube
            // built from (0,0,0) to (1,1,1) used to sit in the left half of the
            // window. Pivot the rotations on the bounding-sphere centre instead.
            var centre = mesh.Bounds.Center;
            var transforms = new Transform3DGroup();
            transforms.Children.Add(new TranslateTransform3D(-centre.X, -centre.Y, -centre.Z));
            transforms.Children.Add(new RotateTransform3D(pitch));
            transforms.Children.Add(new RotateTransform3D(yaw));
            transforms.Children.Add(new TranslateTransform3D(centre.X, centre.Y, centre.Z));
            model.Transform = transforms;

            var bounds = mesh.Bounds;
            var radius = Math.Max(bounds.Radius, 0.0001);
            var direction = new Vector3D(0.9, 0.75, 1.0);
            direction.Normalize();
            var zoom = 1d;

            // An orthographic camera keeps the model the same size whatever the
            // preview window looks like; the width is refitted on every resize so
            // the model never fills the frame the way HelixViewer's first frame does.
            Action fit = () =>
            {
                var width = Math.Max(viewport.ActualWidth, 1);
                var height = Math.Max(viewport.ActualHeight, 1);
                var aspect = width / height;
                var extent = 2.35 * radius * Math.Max(1, aspect) * zoom;
                var distance = radius * 4;

                camera.Position = bounds.Center + direction * distance;
                camera.LookDirection = -direction * distance;
                camera.UpDirection = new Vector3D(0, 1, 0);
                camera.Width = extent;
                camera.NearPlaneDistance = 0.01;
                camera.FarPlaneDistance = distance * 4;
            };

            Action reset = () =>
            {
                yaw.Angle = -30;
                pitch.Angle = 12;
                zoom = 1;
                fit();
            };
            reset();

            viewport.SizeChanged += (sender, e) => fit();

            var dragging = false;
            var origin = new Point();

            viewport.MouseLeftButtonDown += (sender, e) =>
            {
                if (e.ClickCount == 2)
                {
                    reset();
                    e.Handled = true;
                    return;
                }

                dragging = true;
                origin = e.GetPosition(viewport);
                viewport.CaptureMouse();
                e.Handled = true;
            };
            viewport.MouseLeftButtonUp += (sender, e) =>
            {
                dragging = false;
                viewport.ReleaseMouseCapture();
            };
            viewport.MouseMove += (sender, e) =>
            {
                if (!dragging) return;

                var position = e.GetPosition(viewport);
                yaw.Angle += (position.X - origin.X) * 0.6;
                pitch.Angle = Clamp(pitch.Angle + (position.Y - origin.Y) * 0.6, -89, 89);
                origin = position;
            };
            viewport.MouseWheel += (sender, e) =>
            {
                zoom = Clamp(zoom * (e.Delta > 0 ? 0.88 : 1.0 / 0.88), 0.3, 6);
                fit();
            };
            var hint = ViewKit.Label("拖动旋转 · 滚轮缩放 · 双击复位", 11, ViewKit.Muted(dark));
            hint.Margin = new Thickness(18, 0, 18, 10);
            hint.HorizontalAlignment = HorizontalAlignment.Left;

            var grid = new Grid();
            grid.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
            grid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            Grid.SetRow(viewport, 0);
            grid.Children.Add(viewport);
            Grid.SetRow(hint, 1);
            grid.Children.Add(hint);

            return ViewKit.Page(Path.GetFileName(path), subtitle, grid, dark);
        }

        private static double Clamp(double value, double minimum, double maximum)
        {
            return value < minimum ? minimum : (value > maximum ? maximum : value);
        }

        private static MeshGeometry3D Build(Mesh mesh)
        {
            var geometry = new MeshGeometry3D();
            var positions = new Point3DCollection(mesh.Positions.Count);
            foreach (var point in mesh.Positions) positions.Add(point);

            var normals = new Vector3DCollection(mesh.Positions.Count);
            var indices = new Int32Collection(mesh.Indices.Count);

            for (var index = 0; index + 2 < mesh.Indices.Count; index += 3)
            {
                var a = mesh.Positions[mesh.Indices[index]];
                var b = mesh.Positions[mesh.Indices[index + 1]];
                var c = mesh.Positions[mesh.Indices[index + 2]];

                var normal = Vector3D.CrossProduct(b - a, c - a);
                if (normal.LengthSquared > 0) normal.Normalize();

                normals.Add(normal);
                normals.Add(normal);
                normals.Add(normal);
                indices.Add(index);
                indices.Add(index + 1);
                indices.Add(index + 2);
            }

            geometry.Positions = positions;
            geometry.Normals = normals;
            geometry.TriangleIndices = indices;
            geometry.Freeze();
            return geometry;
        }

        internal sealed class Bounds
        {
            public Point3D Center;
            public double Radius;

            public static Bounds Of(IList<Point3D> points)
            {
                if (points.Count == 0) return new Bounds { Center = new Point3D(0, 0, 0), Radius = 1 };

                double minX = double.MaxValue, minY = double.MaxValue, minZ = double.MaxValue;
                double maxX = double.MinValue, maxY = double.MinValue, maxZ = double.MinValue;

                foreach (var point in points)
                {
                    if (point.X < minX) minX = point.X;
                    if (point.Y < minY) minY = point.Y;
                    if (point.Z < minZ) minZ = point.Z;
                    if (point.X > maxX) maxX = point.X;
                    if (point.Y > maxY) maxY = point.Y;
                    if (point.Z > maxZ) maxZ = point.Z;
                }

                var center = new Point3D((minX + maxX) / 2, (minY + maxY) / 2, (minZ + maxZ) / 2);
                var radius = 0d;
                foreach (var point in points)
                {
                    var distance = (point - center).Length;
                    if (distance > radius) radius = distance;
                }

                return new Bounds { Center = center, Radius = radius };
            }
        }

        internal sealed class Mesh
        {
            public List<Point3D> Positions = new List<Point3D>();
            public List<int> Indices = new List<int>();
            public bool Truncated;
            public int Triangles;
            public int VertexCount;
            public Bounds Bounds;
        }

        internal static class MeshReader
        {
            public static Mesh Load(string path)
            {
                var extension = Path.GetExtension(path)?.ToLowerInvariant();
                var bytes = File.ReadAllBytes(path);

                var mesh = extension == ".obj" ? ReadObj(bytes) : ReadStl(bytes);
                if (mesh == null) return null;

                mesh.VertexCount = mesh.Positions.Count;
                mesh.Triangles = mesh.Indices.Count / 3;
                mesh.Bounds = Bounds.Of(mesh.Positions);
                return mesh;
            }

            /// <summary>Binary STL is the common case; ASCII starts with "solid".</summary>
            private static Mesh ReadStl(byte[] bytes)
            {
                if (bytes.Length >= 84)
                {
                    var count = BitConverter.ToUInt32(bytes, 80);
                    var expected = 84L + (long)count * 50;
                    if (count > 0 && expected == bytes.Length) return ReadBinaryStl(bytes, (int)count);
                }

                var text = Encoding.ASCII.GetString(bytes);
                if (text.TrimStart().StartsWith("solid", StringComparison.OrdinalIgnoreCase))
                {
                    return ReadAsciiStl(text);
                }

                return null;
            }

            private static Mesh ReadBinaryStl(byte[] bytes, int count)
            {
                var mesh = new Mesh();
                var stride = count > MaxTriangles ? count / MaxTriangles + 1 : 1;
                mesh.Truncated = stride > 1;

                for (var index = 0; index < count; index += stride)
                {
                    var offset = 84 + index * 50 + 12;
                    var start = mesh.Positions.Count;

                    for (var vertex = 0; vertex < 3; vertex++)
                    {
                        var x = BitConverter.ToSingle(bytes, offset + vertex * 12);
                        var y = BitConverter.ToSingle(bytes, offset + vertex * 12 + 4);
                        var z = BitConverter.ToSingle(bytes, offset + vertex * 12 + 8);
                        mesh.Positions.Add(new Point3D(x, y, z));
                    }

                    mesh.Indices.Add(start);
                    mesh.Indices.Add(start + 1);
                    mesh.Indices.Add(start + 2);
                }

                return mesh;
            }

            private static Mesh ReadAsciiStl(string text)
            {
                var mesh = new Mesh();
                var triangle = new List<Point3D>(3);

                foreach (var raw in text.Split('\n'))
                {
                    var line = raw.Trim();
                    if (!line.StartsWith("vertex ", StringComparison.OrdinalIgnoreCase)) continue;

                    var parts = line.Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
                    if (parts.Length < 4) continue;

                    var point = new Point3D(Number(parts[1]), Number(parts[2]), Number(parts[3]));
                    triangle.Add(point);

                    if (triangle.Count < 3) continue;

                    var start = mesh.Positions.Count;
                    mesh.Positions.AddRange(triangle);
                    mesh.Indices.Add(start);
                    mesh.Indices.Add(start + 1);
                    mesh.Indices.Add(start + 2);
                    triangle.Clear();

                    if (mesh.Indices.Count / 3 >= MaxTriangles)
                    {
                        mesh.Truncated = true;
                        break;
                    }
                }

                return mesh;
            }

            private static Mesh ReadObj(byte[] bytes)
            {
                var mesh = new Mesh();
                var vertices = new List<Point3D>();

                using (var reader = new StreamReader(new MemoryStream(bytes), Encoding.UTF8))
                {
                    string line;
                    while ((line = reader.ReadLine()) != null)
                    {
                        var trimmed = line.Trim();
                        if (trimmed.Length < 2) continue;

                        var parts = trimmed.Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
                        if (parts[0] == "v" && parts.Length >= 4)
                        {
                            vertices.Add(new Point3D(Number(parts[1]), Number(parts[2]), Number(parts[3])));
                            continue;
                        }

                        if (parts[0] != "f" || parts.Length < 4) continue;

                        var face = new List<int>();
                        for (var index = 1; index < parts.Length; index++)
                        {
                            var token = parts[index].Split('/')[0];
                            if (!int.TryParse(token, NumberStyles.Integer, CultureInfo.InvariantCulture, out var reference)) continue;

                            var resolved = reference < 0 ? vertices.Count + reference : reference - 1;
                            if (resolved >= 0 && resolved < vertices.Count) face.Add(resolved);
                        }

                        // triangles or fans for quads and larger polygons
                        for (var index = 2; index < face.Count; index++)
                        {
                            var start = mesh.Positions.Count;
                            mesh.Positions.Add(vertices[face[0]]);
                            mesh.Positions.Add(vertices[face[index - 1]]);
                            mesh.Positions.Add(vertices[face[index]]);
                            mesh.Indices.Add(start);
                            mesh.Indices.Add(start + 1);
                            mesh.Indices.Add(start + 2);
                        }

                        if (mesh.Indices.Count / 3 >= MaxTriangles)
                        {
                            mesh.Truncated = true;
                            break;
                        }
                    }
                }

                return mesh;
            }

            private static double Number(string text)
            {
                return double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ? value : 0;
            }
        }
    }
}
