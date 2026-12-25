using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using System.Xml;
using System.Xml.Linq;
using E = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace OfficePictureZoom
{
    // Excel's native double-click event is for cells. Observe only the current
    // Excel UI thread, never another process, and always forward the message.
    internal sealed class ExcelListener : NativeWindow, IDisposable
    {
        private const int WH_GETMESSAGE = 3, WM_LBUTTONDBLCLK = 0x203, Request = 0x8000 + 89;
        private delegate IntPtr HookProc(int code, IntPtr action, IntPtr data);
        private readonly HookProc callback;
        private IntPtr hook;
        private E.Application app;
        private bool pending;
        private int px, py;

        [DllImport("kernel32.dll")] private static extern uint GetCurrentThreadId();
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern IntPtr SetWindowsHookEx(
            int type, HookProc proc, IntPtr module, uint thread);
        [DllImport("user32.dll")] private static extern bool UnhookWindowsHookEx(IntPtr hook);
        [DllImport("user32.dll")] private static extern IntPtr CallNextHookEx(
            IntPtr hook, int code, IntPtr action, IntPtr data);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassName(
            IntPtr window, StringBuilder name, int count);
        [DllImport("user32.dll")] private static extern bool PostMessage(
            IntPtr window, int message, IntPtr w, IntPtr l);
        [DllImport("user32.dll")] private static extern bool ClientToScreen(IntPtr window, ref Point p);
        [StructLayout(LayoutKind.Sequential)] private struct Point { public int X, Y; }
        [StructLayout(LayoutKind.Sequential)] private struct MessageHeader
        {
            public IntPtr Window;
            public uint Message;
            public IntPtr Keys, Coordinates;
        }

        internal ExcelListener(E.Application application)
        {
            app = application;
            callback = OnMessage;
            CreateHandle(new CreateParams { Parent = new IntPtr(-3) }); // HWND_MESSAGE
            hook = SetWindowsHookEx(WH_GETMESSAGE, callback, IntPtr.Zero, GetCurrentThreadId());
            if (hook == IntPtr.Zero) Dispose();
        }

        private IntPtr OnMessage(int code, IntPtr action, IntPtr data)
        {
            try
            {
                if (code == 0 && action == (IntPtr)1 && !pending && app != null &&
                    Marshal.ReadInt32(data, IntPtr.Size) == WM_LBUTTONDBLCLK && !Connect.Modified())
                {
                    var m = (MessageHeader)Marshal.PtrToStructure(data, typeof(MessageHeader));
                    var name = new StringBuilder(64);
                    GetClassName(m.Window, name, 64);
                    if (name.ToString() == "EXCEL7" && (m.Keys.ToInt64() & 12) == 0)
                    {
                        long c = m.Coordinates.ToInt64();
                        var pt = new Point { X = (short)c, Y = (short)(c >> 16) };
                        if (ClientToScreen(m.Window, ref pt))
                        {
                            px = pt.X; py = pt.Y;
                            pending = PostMessage(Handle, Request, IntPtr.Zero, IntPtr.Zero);
                        }
                    }
                }
            }
            catch (Exception) { }
            return CallNextHookEx(hook, code, action, data);
        }

        protected override void WndProc(ref Message message)
        {
            if (message.Msg != Request) { base.WndProc(ref message); return; }
            if (!pending || app == null) return;
            try
            {
                var image = ReadAt(app, px, py);
                if (image != null) Preview.Open(image);
            }
            catch (Exception) { }
            finally { pending = false; }
        }

        public void Dispose()
        {
            app = null;
            if (hook != IntPtr.Zero)
            {
                if (!UnhookWindowsHookEx(hook)) GCHandle.Alloc(callback);
                hook = IntPtr.Zero;
            }
            if (Handle != IntPtr.Zero) DestroyHandle();
        }

        internal static Picture ReadAt(E.Application application, int x, int y)
        {
            if (application.ActiveProtectedViewWindow != null) return null;
            var selected = application.Selection as E.Picture;
            if (selected == null) return null;
            var shapes = selected.ShapeRange;
            if (shapes.Count != 1) return null;
            var shape = shapes.Item(1);
            if (shape.Type != Office.MsoShapeType.msoPicture || !string.IsNullOrEmpty(shape.OnAction))
                return null;
            // RangeFromPoint can return the legacy Excel.Picture interface.
            var target = application.ActiveWindow.RangeFromPoint(x, y);
            var hit = target as E.Shape;
            var picture = target as E.Picture;
            if (hit == null && picture != null)
            {
                var range = picture.ShapeRange;
                if (range.Count != 1) return null;
                hit = range.Item(1);
            }
            if (hit == null || hit.ID != shape.ID || hit.Name != shape.Name) return null;
            var sheet = shape.Parent as E.Worksheet;
            if (sheet == null) return null;
            var book = sheet.Parent as E.Workbook;
            if (book == null || book.Permission.Enabled) return null;
            if (book.Saved && !string.IsNullOrEmpty(book.Path))
            {
                var file = book.FullName;
                var ext = Path.GetExtension(file).ToLowerInvariant();
                if ((ext == ".xlsx" || ext == ".xlsm") && file.Length > 3 &&
                    file[1] == ':' && file[2] == '\\' &&
                    new DriveInfo(file.Substring(0, 1)).DriveType == DriveType.Fixed)
                    return ExcelPackage.Read(file, sheet.Name, shape.ID, shape.Name);
            }
            var fmt = shape.PictureFormat;
            if (shape.Rotation != 0 || shape.HorizontalFlip != Office.MsoTriState.msoFalse ||
                shape.VerticalFlip != Office.MsoTriState.msoFalse || fmt.CropLeft != 0 ||
                fmt.CropTop != 0 || fmt.CropRight != 0 || fmt.CropBottom != 0) return null;
            var bytes = ExcelMemory.TryRead(book, sheet, shape);
            return bytes == null ? null : new Picture(bytes);
        }
    }

    internal static class ExcelPackage
    {
        private static readonly XNamespace S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private static readonly XNamespace D = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";

        private static XElement Xml(ZipArchive zip, string name)
        {
            var entry = zip.GetEntry(name);
            const int limit = 8 * 1024 * 1024;
            if (entry == null || entry.Length > limit) throw new InvalidDataException();
            using (var stream = entry.Open())
            using (var reader = XmlReader.Create(stream, OfficeXml.Settings(limit)))
                return XElement.Load(reader);
        }

        private static string Resolve(ZipArchive zip, string part, string id, string type, string root)
        {
            string dir = part.Substring(0, part.LastIndexOf('/') + 1);
            var rels = Xml(zip, dir + "_rels/" + part.Substring(dir.Length) + ".rels");
            if (id == null)
                id = (string)rels.Elements(OfficeXml.Rel + "Relationship")
                    .Single(e => (string)e.Attribute("Type") == OfficeXml.R.NamespaceName + "/" + type).Attribute("Id");
            string target = OfficeXml.Target(rels, id, type);
            var path = new Uri(new Uri("https://package.invalid/" + part), target).AbsolutePath.TrimStart('/');
            if (!path.StartsWith(root, StringComparison.Ordinal)) throw new InvalidDataException();
            return path;
        }

        internal static Picture Read(string path, string sheet, int id, string name)
        {
            using (var file = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (var zip = new ZipArchive(file, ZipArchiveMode.Read))
            {
                const string workbook = "xl/workbook.xml";
                var page = Xml(zip, workbook).Element(S + "sheets").Elements(S + "sheet")
                    .Single(e => (string)e.Attribute("name") == sheet);
                var source = Resolve(zip, workbook, (string)page.Attribute(OfficeXml.R + "id"), "worksheet", "xl/worksheets/");
                var drawing = Resolve(zip, source, null, "drawing", "xl/drawings/");
                var pic = Xml(zip, drawing).Elements().Elements(D + "pic").Single(e =>
                    (long?)e.Element(D + "nvPicPr").Element(D + "cNvPr").Attribute("id") == unchecked((uint)id));
                // Chinese Excel localizes default names in the file ("图片 2")
                // even when the live COM shape is called "Picture 2".
                string stored = (string)pic.Element(D + "nvPicPr").Element(D + "cNvPr").Attribute("name");
                if (stored != name)
                {
                    const string prefix = "Picture ";
                    int index;
                    if (!name.StartsWith(prefix, StringComparison.Ordinal) ||
                        !int.TryParse(name.Substring(prefix.Length), out index) || index <= 0 ||
                        stored != "图片 " + name.Substring(prefix.Length)) return null;
                }
                if (pic.Descendants(OfficeXml.A + "hlinkClick").Any()) return null;
                var fill = pic.Element(D + "blipFill");
                var blip = fill.Element(OfficeXml.A + "blip");
                string link = (string)blip.Attribute(OfficeXml.R + "embed");
                if (string.IsNullOrEmpty(link) || blip.Attribute(OfficeXml.R + "link") != null) return null;
                var target = Resolve(zip, drawing, link, "image", "xl/media/");
                var part = zip.GetEntry(target);
                if (part == null || part.Length > Picture.MaxBytes) return null;
                var bytes = new byte[(int)part.Length];
                using (var input = part.Open())
                {
                    int offset = 0;
                    while (offset < bytes.Length)
                    {
                        int read = input.Read(bytes, offset, bytes.Length - offset);
                        if (read == 0) throw new EndOfStreamException();
                        offset += read;
                    }
                    if (input.ReadByte() >= 0) throw new InvalidDataException();
                }
                return new Picture(bytes, fill, pic.Element(D + "spPr"));
            }
        }
    }
}
