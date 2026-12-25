using System;
using System.Collections.Generic;
using System.IO;
using System.Xml.Linq;
using W = Microsoft.Office.Interop.Word;

namespace OfficePictureZoom
{
    internal static class WordImages
    {
        internal static Picture ReadInline(W.InlineShape picture)
        {
            // 17 is wdInlineShapeGraphic in newer releases (embedded SVG with a raster fallback).
            var type = picture.Type;
            if (type != W.WdInlineShapeType.wdInlineShapePicture && (int)type != 17) return null;
            W.Range range = picture.Range;
            if (range.Hyperlinks.Count != 0 || range.Fields.Count != 0) return null;
            var doc = range.Document;
            if (doc.Saved && range.StoryType == W.WdStoryType.wdMainTextStory)
            {
                try
                {
                    // Avoid asking Word to base64-encode a large media part. Only trust a local
                    // saved package if both persistent drawing identifiers match exactly.
                    var result = FromSaved(doc.FullName, picture.AnchorID, picture.EditID);
                    if (result != null) return result;
                }
                catch (Exception) { } // Encrypted, unavailable or different on-disk layout.
            }
            return FromRange(range);
        }

        internal static Picture FromRange(W.Range range)
        {
            // Word sometimes exports a one-character picture range as an empty paragraph.
            // Expand only a duplicate, never the user's selection. Try the paragraph mark
            // first when the picture is the only object in its paragraph.
            int start = range.Start, end = range.End;
            var paragraph = range.Paragraphs[1].Range;
            bool ownLine = paragraph.Start == start && paragraph.End == end + 1;
            if (ownLine)
            {
                var expanded = TryRange(paragraph, start, end);
                if (expanded != null) return expanded;
            }
            var exact = TryRange(range, start, end);
            if (exact != null) return exact;
            if (!ownLine)
            {
                var right = range.Duplicate;
                if (right.MoveEnd(W.WdUnits.wdCharacter, 1) == 1)
                {
                    var expanded = TryRange(right, start, end);
                    if (expanded != null) return expanded;
                }
            }
            var left = range.Duplicate;
            if (left.MoveStart(W.WdUnits.wdCharacter, -1) == -1)
                return TryRange(left, start, end);
            return null;
        }

        private static Picture TryRange(W.Range candidate, int start, int end)
        {
            try
            {
                var items = candidate.InlineShapes;
                if (items.Count != 1) return null;
                var unique = items[1].Range;
                if (unique.Start != start || unique.End != end) return null;
                return OfficeXml.ReadWord(candidate.WordOpenXML, null);
            }
            catch (System.Runtime.InteropServices.COMException) { return null; }
        }

        internal static Picture FromSaved(string path, int anchor, int edit)
        {
            return WordPackage.Read(path, anchor, edit, null);
        }

        internal static Picture ReadFloating(W.Shape shape)
        {
            // On Word 2024, even reading Shape.Type or ShapeRange.Type can
            // dirty a saved document. Match the anchor ID and verify the actual
            // pic:pic element and internal image relationship in OfficeXml.
            var anchor = shape.Anchor;
            var doc = anchor.Document;
            int id = shape.ID;
            if (doc.Saved && anchor.StoryType == W.WdStoryType.wdMainTextStory)
            {
                try
                {
                    var image = WordPackage.Read(doc.FullName, shape.AnchorID, shape.EditID, id);
                    if (image != null) return image;
                }
                catch (Exception) { } // Fall back to a live range when persistent ids are unavailable.
            }
            return OfficeXml.ReadWord(anchor.Paragraphs[1].Range.WordOpenXML, id, shape.Name);
        }

        // Edited documents already have one large UTF-16 export from Word. Never
        // allocate another full-size buffer to decode it or to send it to the pipe.
        internal static Picture BufferMedia(Func<byte[], int, int, int> read, XElement fill,
                                            XElement properties, byte[] prefix = null)
        {
            var data = new Blocks();
            data.Load(read, prefix);
            if (data.Length < 16) throw new InvalidDataException();
            return new Picture(data, fill, properties);
        }

        // Preserve the byte-array entry point for callers that explicitly need one.
        internal static byte[] ReadMedia(Func<byte[], int, int, int> read)
        {
            using (var image = BufferMedia(read, null, null)) return image.Bytes;
        }

        internal static bool IsGif(byte[] b) { return b[0] == 'G' && b[1] == 'I' && b[2] == 'F'; }

        private sealed class Blocks : Picture.ISource
        {
            private const int Size = 65536;
            private readonly List<byte[]> blocks = new List<byte[]>();
            public int Length { get; private set; }
            public byte[] Header { get { return blocks[0]; } }
            internal byte this[int i] { get { return blocks[i / Size][i % Size]; } }

            internal void Load(Func<byte[], int, int, int> read, byte[] prefix)
            {
                var frame = new GifFrame();

                while (Length < Picture.MaxBytes)
                {
                    int start = Length % Size;
                    if (start == 0) blocks.Add(new byte[Size]);
                    if (prefix != null)
                    {
                        Buffer.BlockCopy(prefix, 0, blocks[0], 0, prefix.Length);
                        Length = prefix.Length;
                        prefix = null;
                    }
                    else
                    {
                        int n = read(blocks[Length / Size], start, Size - start);
                        if (n == 0) return;
                        Length += n;
                    }
                    if (Length < 6 || !IsGif(Header)) continue;
                    int end = frame.Scan(this);
                    if (end == 0) continue;
                    if (end >= Picture.MaxBytes) throw new InvalidDataException();
                    if (end / Size == blocks.Count) blocks.Add(new byte[1]);
                    blocks[end / Size][end % Size] = 0x3b; // Preview-only GIF terminator.
                    Length = end + 1;
                    return;
                }
                if (read(new byte[1], 0, 1) != 0) throw new InvalidDataException();
            }

            public void WriteTo(Stream target)
            {
                for (int i = 0, left = Length; left > 0; i++, left -= Size)
                {
                    target.Write(blocks[i], 0, Math.Min(Size, left));
                    blocks[i] = null; // Make completed chunks collectible during slow writes.
                }
            }
            public void Dispose() { blocks.Clear(); }
        }

        // Parse only record lengths and palette sizes. Keep the cursor across reads,
        // including sub-blocks or a descriptor that straddles a 64 KiB boundary.
        private sealed class GifFrame
        {
            private int offset;
            private bool blocks, image;
            private static int Table(byte packed) { return (packed & 128) == 0 ? 0 : 3 * (2 << (packed & 7)); }

            internal int Scan(Blocks bytes)
            {
                if (bytes.Length < 13) return 0;
                if (offset == 0) offset = 13 + Table(bytes[10]);
                while (offset < bytes.Length)
                {
                    int next = bytes[offset];
                    if (blocks)
                    {
                        offset += 1 + next;
                        if (next != 0) continue;
                        if (image) return offset;
                        blocks = false;
                    }
                    else if (next == 0x21) { offset += 2; blocks = true; } // extension
                    else if (next == 0x2c)
                    {
                        if (bytes.Length - offset < 10) return 0;
                        offset += 11 + Table(bytes[offset+9]); // descriptor, local palette and LZW size
                        blocks = image = true;
                    }
                    else throw new InvalidDataException();
                }
                return 0;
            }
        }
    }
}

