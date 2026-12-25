using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace OfficePictureZoom
{
    // Excel has no Shape.Export. Request the in-memory OLE rendering of the
    // picture's cells. Only a single compressed EMF+ image may leave this class.
    // Never render or forward the metafile itself: it can contain cell data.
    internal static class ExcelMemory
    {
        [ComImport, Guid("0000011C-0000-0000-C000-000000000046"),
         InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IOleItemContainer
        {
            void ParseDisplayName(IntPtr context, IntPtr name, IntPtr count, IntPtr moniker);
            void EnumObjects(uint flags, IntPtr results);
            void LockContainer(int locked);
            [PreserveSig]
            int GetObject([MarshalAs(UnmanagedType.LPWStr)] string name, uint speed,
                          IntPtr context, ref Guid iid, [MarshalAs(UnmanagedType.IUnknown)] out object item);
        }

        [DllImport("ole32.dll")]
        private static extern void ReleaseStgMedium(ref STGMEDIUM medium);
        [DllImport("gdi32.dll")]
        private static extern uint GetEnhMetaFileBits(IntPtr emf, uint size, [Out] byte[] data);

        internal static byte[] TryRead(Excel.Workbook workbook, Excel.Worksheet sheet, Excel.Shape shape)
        {
            try
            {
                if (shape.Type != Office.MsoShapeType.msoPicture ||
                    shape.Visible != Office.MsoTriState.msoTrue || shape.Rotation != 0 ||
                    shape.HorizontalFlip != 0 || shape.VerticalFlip != 0 ||
                    !((Excel.Picture)shape.DrawingObject).PrintObject) return null;
                // A picture without a hyperlink raises Excel's 1004 error.
                try { if (shape.Hyperlink != null) return null; }
                catch (COMException e) { if (e.ErrorCode != unchecked((int)0x800a03ec)) return null; }
                var format = shape.PictureFormat;
                if (format.CropBottom != 0 || format.CropLeft != 0 ||
                    format.CropRight != 0 || format.CropTop != 0) return null;
                string name = sheet.Name;
                foreach (char c in name)
                    if (!char.IsLetterOrDigit(c) && " _-.".IndexOf(c) < 0) return null;

                Excel.Range first = shape.TopLeftCell, last = shape.BottomRightCell;
                int r1 = first.Row, c1 = first.Column, r2 = last.Row, c2 = last.Column;
                if (r1 > r2 || c1 > c2 || (long)(r2 - r1 + 1) * (c2 - c1 + 1) > 8192)
                    return null;
                var area = sheet.get_Range(first, last);
                double x = (double)area.Left, y = (double)area.Top;
                double w = (double)area.Width, h = (double)area.Height;
                if (w <= 0 || h <= 0 || w > 6000 || h > 6000 || w * h > 8000000) return null;
                int id = shape.ID;
                var shapes = sheet.Shapes;
                int count = shapes.Count;
                if (count > 256) return null;
                bool found = false;
                for (int i = 1; i <= count; ++i)
                {
                    var other = shapes.Item(i);
                    if (other.ID == id) { found = true; continue; }
                    if (other.Visible == 0) continue;
                    if (other.Rotation != 0 || (other.Left < x + w && other.Top < y + h &&
                        other.Left + other.Width > x && other.Top + other.Height > y)) return null;
                }
                if (!found) return null;
                string item = string.Format(CultureInfo.InvariantCulture,
                    "{0}!R{1}C{2}:R{3}C{4}", name, r1, c1, r2, c2);
                return ReadItem((IOleItemContainer)(object)workbook, item);
            }
            catch (Exception) { return null; }
        }

        private static byte[] ReadItem(IOleItemContainer container, string name)
        {
            object item = null;
            try
            {
                Guid iid = typeof(IDataObject).GUID;
                // BINDSPEED_IMMEDIATE; no external files or clipboard calls.
                if (container.GetObject(name, 3, IntPtr.Zero, ref iid, out item) != 0) return null;
                var fmt = new FORMATETC { cfFormat = 14, dwAspect = DVASPECT.DVASPECT_CONTENT,
                                          tymed = TYMED.TYMED_ENHMF, lindex = -1 };
                STGMEDIUM medium;
                ((IDataObject)item).GetData(ref fmt, out medium);
                try
                {
                    if (medium.tymed != TYMED.TYMED_ENHMF || medium.unionmember == IntPtr.Zero) return null;
                    uint size = GetEnhMetaFileBits(medium.unionmember, 0, null);
                    if (size < 88 || size > 48 * 1024 * 1024) return null;
                    var data = new byte[size];
                    if (GetEnhMetaFileBits(medium.unionmember, size, data) != size) return null;
                    return Extract(data);
                }
                finally { ReleaseStgMedium(ref medium); }
            }
            finally
            {
                // Balance only the reference obtained by GetObject, never a host-owned RCW.
                if (item != null && Marshal.IsComObject(item)) Marshal.ReleaseComObject(item);
            }
        }

        // Walk EMR_COMMENT records containing EMF+ data. The object id must be
        // referenced by exactly one DrawImage / DrawImagePoints instruction.
        private static byte[] Extract(byte[] data)
        {
            if (BitConverter.ToInt32(data, 0) != 1 || BitConverter.ToInt32(data, 40) != 0x464D4520 ||
                BitConverter.ToInt32(data, 48) != data.Length) return null;
            int imageId = -1, written = 0;
            byte[] bitmap = null;
            bool drawn = false;
            for (int pos = 0, block; pos < data.Length; pos += block)
            {
                if (data.Length - pos < 8) return null;
                block = BitConverter.ToInt32(data, pos + 4);
                if (block < 8 || block > data.Length - pos) return null;
                if (BitConverter.ToInt32(data, pos) != 70 || block < 16 ||
                    BitConverter.ToInt32(data, pos + 12) != 0x2B464D45) continue;
                int bytes = BitConverter.ToInt32(data, pos + 8);
                if (bytes < 4 || bytes > block - 12) return null;
                int end = pos + 12 + bytes;
                for (int p = pos + 16, size; p < end; p += size)
                {
                    if (end - p < 12) return null;
                    int kind = BitConverter.ToUInt16(data, p);
                    int flags = BitConverter.ToUInt16(data, p + 2), id = flags & 255;
                    size = BitConverter.ToInt32(data, p + 4);
                    int n = BitConverter.ToInt32(data, p + 8), start = p + 12;
                    if (size < 12 || size > end - p || n < 0 || n > size - 12) return null;
                    if (kind == 0x401a || kind == 0x401b)
                    {
                        if (drawn || id != imageId || written != bitmap.Length) return null;
                        drawn = true;
                    }
                    if (kind != 0x4008 || (flags & 0x7f00) != 0x0500) continue;
                    int total = n;
                    if ((flags & 0x8000) != 0)
                    {
                        if (n <= 4) return null;
                        total = BitConverter.ToInt32(data, start);
                        start += 4;
                        n -= 4;
                    }
                    if (bitmap == null)
                    {
                        if (total < 44 || total > data.Length || n < 28 ||
                            BitConverter.ToInt32(data, start + 4) != 1 ||  // bitmap
                            BitConverter.ToInt32(data, start + 24) != 1) return null; // compressed
                        bitmap = new byte[total - 28];
                        imageId = id;
                        start += 28;
                        n -= 28;
                    }
                    if (drawn || imageId != id || total != bitmap.Length + 28 ||
                        n <= 0 || n > bitmap.Length - written) return null;
                    Buffer.BlockCopy(data, start, bitmap, written, n);
                    written += n;
                }
            }
            if (!drawn) return null;
            int length = bitmap.Length;
            // EMF+ object payloads are DWORD aligned. Remove only alignment bytes.
            while (length > bitmap.Length - 3 && bitmap[length - 1] == 0) --length;
            bool png = BitConverter.ToUInt32(bitmap, 0) == 0x474e5089 &&
                       BitConverter.ToUInt32(bitmap, length - 8) == 0x444e4549;
            bool jpg = bitmap[0] == 255 && bitmap[1] == 216 &&
                       bitmap[length - 2] == 255 && bitmap[length - 1] == 217;
            if (!png && !jpg) return null;
            if (length != bitmap.Length) Array.Resize(ref bitmap, length);
            return bitmap;
        }
    }
}
