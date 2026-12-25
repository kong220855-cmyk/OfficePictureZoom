using System;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using System.IO.Compression;
using System.Runtime.InteropServices;
using W = Microsoft.Office.Interop.Word;
using M = Microsoft.Office.Core;

namespace OfficePictureZoom.Tests
{
    internal static class WordChecks
    {
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr hwnd, out int pid);
        [DllImport("user32.dll")] private static extern uint GetClipboardSequenceNumber();

        private static void Check(bool value, string test)
        {
            Console.WriteLine("{0} {1}", value ? "PASS" : "FAIL", test);
            if (!value) Environment.ExitCode = 1;
        }

        private static Picture Read(W.Application app)
        {
            var sel = app.Selection;
            int a = sel.Start, b = sel.End;
            var t = sel.Type;
            bool saved = sel.Document.Saved;
            uint before = GetClipboardSequenceNumber();
            var pic = Connect.ReadWordSelection(sel);
            if (pic != null)
            {
                // Drain the stream before the test closes or edits its temporary DOCX.
                Check(pic.Bytes.Length == pic.Length, "Received complete image");
            }
            Check(before == GetClipboardSequenceNumber(), "Clipboard unchanged");
            Check(sel.Type == t && sel.Start == a && sel.End == b && saved == sel.Document.Saved,
                  "Selection and document save state unchanged");
            return pic;
        }

        private static void Compare(W.Application app, string input, string transform)
        {
            var value = Read(app);
            Check(value != null && value.Bytes.SequenceEqual(File.ReadAllBytes(input)), "Correct source pixels");
            Console.WriteLine(value == null ? "(none)" : value.Arguments);
            Check(value != null && (transform == null ? value.Arguments == "--preview" :
                  value.Arguments.Contains(transform)), "Display transform");
        }

        [STAThread]
        private static int Main()
        {
            var existing = Process.GetProcessesByName("WINWORD").Select(p => p.Id).ToArray();
            var app = new W.Application();
            var ids = Process.GetProcessesByName("WINWORD").Select(p => p.Id).Except(existing).ToArray();
            if (ids.Length != 1 || app.Visible || app.Documents.Count != 0 || app.Windows.Count != 0) return 2;
            W.Document doc = null;
            bool owned = false;
            string folder = Path.Combine(Path.GetTempPath(), "PictureZoomTest-" + Guid.NewGuid().ToString("N"));
            var png = new string[4];
            try
            {
                doc = app.Documents.Add();
                int id;
                GetWindowThreadProcessId((IntPtr)doc.Windows[1].Hwnd, out id);
                if (id != ids[0]) return 2;
                owned = true;
                Directory.CreateDirectory(folder);
                for (int i = 0; i < png.Length; ++i)
                {
                    png[i] = Path.Combine(folder, i + ".png");
                    using (var b = new Bitmap(600+i, 300+i))
                    {
                        using(var g = Graphics.FromImage(b)) g.Clear(Color.FromArgb(i*50, 70, 180));
                        if (i == 0) {
                            // Incompressible enough to cross multiple pipe and XML blocks.
                            var rnd = new Random(12345);
                            for (int y=0; y<180; y++) for (int x=0; x<400; x++)
                                b.SetPixel(x,y,Color.FromArgb(rnd.Next(0x1000000) | unchecked((int)0xff000000)));
                        }
                        b.Save(png[i], ImageFormat.Png);
                        if (i == 0) Check(new FileInfo(png[i]).Length > 131072, "Large source picture");
                    }
                }
                // Verify a complete static GIF frame is delivered even when metadata and
                // image sub-blocks straddle short reads. Never consume the animation tail.
                byte[] frame;
                using (var ms = new MemoryStream())
                using (var gif = new Bitmap(64, 48))
                {
                    gif.Save(ms, ImageFormat.Gif);
                    frame = ms.ToArray();
                }
                using (var input = new MemoryStream(frame.Concat(new byte[100000]).ToArray()))
                {
                    var result = WordImages.ReadMedia((buf, start, count) => input.Read(buf, start, Math.Min(3, count)));
                    Check(result.SequenceEqual(frame) && input.Position <= frame.Length+2, "GIF first frame only");
                }
                doc.Content.Text = "Two images here.\rSecond row.\r";
                var a = doc.InlineShapes.AddPicture(png[0], false, true, doc.Range(0,0));
                var b2 = doc.InlineShapes.AddPicture(png[1], false, true, doc.Range(4,4));
                a.Width = b2.Width = 90;
                var c = doc.Shapes.AddPicture(png[2], false, true, 35, 120, 100, 50, doc.Range(0,0));
                var d = doc.Shapes.AddPicture(png[3], false, true, 250, 120, 100, 50, doc.Range(0,0));
                b2.PictureFormat.CropLeft = 8;
                c.PictureFormat.CropTop = 8;
                c.AlternativeText = "Test floating photo";
                a.Select(); Compare(app, png[0], null);
                b2.Select(); Compare(app, png[1], "--preview ");
                c.Select(); Compare(app, png[2], "--preview 0 ");
                d.Select(); Compare(app, png[3], null);
                doc.Paragraphs[2].Range.Words[1].Select(); Check(Read(app) == null, "Ordinary text");
                var rect = doc.Shapes.AddShape((int)M.MsoAutoShapeType.msoShapeRectangle, 20, 360, 50, 50);
                rect.Select(); Check(Read(app) == null, "Drawing shape");
                var eq = doc.OMaths.Add(doc.Range(12,13));
                eq.Select(); Check(Read(app) == null, "Native equation");
                doc.Hyperlinks.Add(a.Range, "https://example.invalid/");
                a.Select(); Check(Read(app) == null, "Hyperlinked inline picture");
                doc.Hyperlinks.Add(d, "https://example.invalid/");
                d.Select(); Check(Read(app) == null, "Hyperlinked floating picture");
                var link = doc.InlineShapes.AddPicture(png[0], true, false, doc.Range(0,0));
                link.Select(); Check(Read(app) == null, "Linked file");
                var at = doc.Content.End - 1;
                doc.Range(at, at).InsertAfter("\r\r\r");
                var solo = doc.InlineShapes.AddPicture(png[0], false, true, doc.Range(at+1, at+1));
                var neighbor = doc.InlineShapes.AddPicture(png[1], false, true, doc.Range(at+3, at+3));
                solo.Select(); Compare(app, png[0], null);
                neighbor.Select(); Compare(app, png[1], null);
                var saved = Path.Combine(folder, "test.docx");
                doc.SaveAs2(FileName:saved, FileFormat:W.WdSaveFormat.wdFormatXMLDocument, AddToRecentFiles:false);
                c.Select(); Check(Read(app) != null && doc.Saved, "Floating picture leaves saved document clean");
                rect.Select(); Check(Read(app) == null && doc.Saved, "Saved drawing shape skipped without editing");
                d.Select(); Check(Read(app) == null && doc.Saved, "Saved hyperlinked floating picture skipped");
                b2.Select(); Check(Read(app) != null && doc.Saved, "Saved document remains saved");
                neighbor.Select(); Check(Read(app) != null && doc.Saved, "Second standalone picture after save");
                Check(WordImages.FromRange(neighbor.Range) != null, "Live range of standalone picture");
                ((W._Document)doc).Close(0);
                doc = null;
                // Put a known 90 degree rotation into our disposable test document.
                using (var stream = File.Open(saved, FileMode.Open, FileAccess.ReadWrite))
                using (var zip = new ZipArchive(stream, ZipArchiveMode.Update))
                {
                    var entry = zip.GetEntry("word/document.xml");
                    XDocument xml;
                    using (var input = entry.Open()) xml = XDocument.Load(input);
                    var desc = xml.Descendants().Single(e => e.Name.LocalName == "docPr" &&
                        (string)e.Attribute("descr") == "Test floating photo");
                    desc.Parent.Descendants(OfficeXml.A + "xfrm").Single().SetAttributeValue("rot", "5400000");
                    entry.Delete();
                    using (var output = zip.CreateEntry("word/document.xml").Open())
                        xml.Save(output, SaveOptions.DisableFormatting);
                }
                doc = app.Documents.Open(FileName:saved, ReadOnly:true, AddToRecentFiles:false);
                int plain = 0;
                foreach (W.Shape floating in doc.Shapes)
                {
                    if (floating.Type != M.MsoShapeType.msoPicture || floating.AlternativeText != "Test floating photo") continue;
                    floating.Select();
                    var result = Read(app);
                    Check(result != null && doc.ReadOnly, "Reopened read-only floating picture");
                    Check(result != null && result.Arguments.Contains(" 5400000 "), "Rotation from saved Word drawing");
                    plain++;
                }
                Check(plain == 1, "Exactly one plain floating picture tested");
            }
            catch (Exception e) { Console.WriteLine(e); Environment.ExitCode = 1; }
            finally
            {
                if (owned && doc != null) ((W._Document)doc).Close(0);
                if (owned && app.Documents.Count == 0 && !app.Visible) ((W._Application)app).Quit(0);
                if (owned && Directory.Exists(folder))
                {
                    foreach (string name in png) if (name != null) File.Delete(name);
                    File.Delete(Path.Combine(folder, "test.docx"));
                    if (!Directory.EnumerateFileSystemEntries(folder).Any()) Directory.Delete(folder);
                }
            }
            return Environment.ExitCode;
        }
    }
}




