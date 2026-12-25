using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using Extensibility;
using Office = Microsoft.Office.Core;
using W = Microsoft.Office.Interop.Word;
using P = Microsoft.Office.Interop.PowerPoint;
using E = Microsoft.Office.Interop.Excel;

[assembly: AssemblyTitle("Office Picture Zoom")]
[assembly: AssemblyVersion("1.2.1.0")]
[assembly: ComVisible(false)]

namespace OfficePictureZoom
{
    [ComVisible(true), Guid("D841FA9B-8718-4241-8F66-0C096CE1B7B1")]
    [ProgId("Local.OfficePictureZoom.121"), ClassInterface(ClassInterfaceType.None)]
    public sealed class Connect : IDTExtensibility2
    {
        private W.ApplicationEvents4_Event word;
        private P.EApplication_Event slides;
        private ExcelListener excel;
        private bool busy;

        public void OnConnection(object application, ext_ConnectMode mode, object instance, ref Array custom)
        {
            try
            {
                Detach();
                if (application is W.Application)
                {
                    word = (W.ApplicationEvents4_Event)application;
                    word.WindowBeforeDoubleClick += WordDoubleClick;
                }
                else if (application is P.Application)
                {
                    slides = (P.EApplication_Event)application;
                    slides.WindowBeforeDoubleClick += SlideDoubleClick;
                }
                else if (application is E.Application)
                    excel = new ExcelListener((E.Application)application);
            }
            catch (Exception) { Detach(); }
        }

        public void OnDisconnection(ext_DisconnectMode mode, ref Array custom) { Detach(); }
        public void OnBeginShutdown(ref Array custom) { Detach(); }
        public void OnStartupComplete(ref Array custom) { }
        public void OnAddInsUpdate(ref Array custom) { }

        private void Detach()
        {
            // The RCWs supplied by Office can be shared by other COM components.
            // Only unsubscribe this instance. Never FinalRelease a host object.
            try { if (word != null) word.WindowBeforeDoubleClick -= WordDoubleClick; } catch (Exception) { }
            try { if (slides != null) slides.WindowBeforeDoubleClick -= SlideDoubleClick; } catch (Exception) { }
            try { if (excel != null) excel.Dispose(); } catch (Exception) { }
            excel = null;
            word = null;
            slides = null;
        }

        [DllImport("user32.dll")]
        private static extern short GetKeyState(int key);
        internal static bool Modified()
        {
            return GetKeyState(0x10) < 0 || GetKeyState(0x11) < 0 || GetKeyState(0x12) < 0;
        }

        private void WordDoubleClick(W.Selection selection, ref bool cancel)
        {
            if (cancel || busy) return;
            busy = true;
            try
            {
                if (Modified()) return;
                Picture preview = ReadWordSelection(selection);
                if (preview != null && Preview.Open(preview)) cancel = true;
            }
            catch (Exception) { } // Always leave unhandled actions to the host.
            finally { busy = false; }
        }

        internal static Picture ReadWordSelection(W.Selection selection)
        {
            var kind = selection.Type;
            if (kind != W.WdSelectionType.wdSelectionInlineShape &&
                kind != W.WdSelectionType.wdSelectionShape) return null;
            if (selection.Application.ActiveProtectedViewWindow != null ||
                selection.Document.Permission.Enabled) return null;
            if (kind == W.WdSelectionType.wdSelectionInlineShape)
            {
                var list = selection.InlineShapes;
                if (list.Count != 1) return null;
                return WordImages.ReadInline(list[1]);
            }
            var shapes = selection.ShapeRange;
            if (shapes.Count != 1) return null;
            return WordImages.ReadFloating(shapes[1]);
        }

        private void SlideDoubleClick(P.Selection selection, ref bool cancel)
        {
            if (cancel || busy) return;
            busy = true;
            try
            {
                if (Modified()) return;
                var preview = ReadSlideSelection(selection);
                if (preview != null && Preview.Open(preview)) cancel = true;
            }
            catch (Exception) { }
            finally { busy = false; }
        }

        internal static Picture ReadSlideSelection(P.Selection selection)
        {
            if (selection.Type != P.PpSelectionType.ppSelectionShapes) return null;
            var app = selection.Application;
            // PowerPoint throws when no protected window is active.
            if (app.ProtectedViewWindows.Count != 0) return null;
            var view = app.ActiveWindow.ViewType;
            if (view != P.PpViewType.ppViewSlide && view != P.PpViewType.ppViewNormal) return null;
            var pres = app.ActivePresentation;
            if (pres.Permission.Enabled || selection.HasChildShapeRange) return null;
            var shapes = selection.ShapeRange;
            if (shapes.Count != 1) return null;
            var shape = shapes[1];
            if (shape.Type != Office.MsoShapeType.msoPicture ||
                shape.ActionSettings[P.PpMouseActivation.ppMouseClick].Action != P.PpActionType.ppActionNone)
                return null;
            // Shape.Export scales against slide dimensions. Limit the longest edge
            // to approximately 3200px, and avoid excessive scaling of tiny pictures.
            double longest = Math.Max(shape.Width, shape.Height);
            if (longest <= 0) return null;
            var page = pres.PageSetup;
            double scale = Math.Min(10.0, 2400.0 / longest);
            int w = Math.Max(1, (int)Math.Round(page.SlideWidth * scale));
            int h = Math.Max(1, (int)Math.Round(page.SlideHeight * scale));
            string file = Path.Combine(Path.GetTempPath(), "OfficePictureZoom-" + Guid.NewGuid().ToString("N") + ".png");
            try
            {
                shape.Export(file, P.PpShapeFormat.ppShapeFormatPNG, w, h, P.PpExportMode.ppRelativeToSlide);
                if (new FileInfo(file).Length > Picture.MaxBytes) return null;
                return new Picture(File.ReadAllBytes(file));
            }
            finally { try { File.Delete(file); } catch (Exception) { } }
        }
    }
}
