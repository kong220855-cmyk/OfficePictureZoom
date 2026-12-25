using System;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;

namespace OfficePictureZoom
{
    // One saved-file read holds a single ZIP handle. Only the selected image survives
    // lookup. Ownership passes to Picture after validation and ends when the pipe closes.
    internal sealed class WordPackage : Picture.ISource
    {
        private const string WordNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private const string Word14 = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing";
        private const string DrawingNs = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        private readonly ZipArchive zip;
        private Stream media;
        private bool transferred;
        public int Length { get; private set; }
        public byte[] Header { get; private set; }

        private WordPackage(string path)
        {
            var file = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            try { zip = new ZipArchive(file, ZipArchiveMode.Read); }
            catch { file.Dispose(); throw; }
        }

        internal static Picture Read(string path, int anchor, int edit, int? shapeId)
        {
            if (anchor == 0 || edit == 0 || string.IsNullOrEmpty(path) || path.Length < 4 ||
                path[1] != ':' || path[2] != '\\') return null;
            string ext = Path.GetExtension(path);
            if (!ext.Equals(".docx", StringComparison.OrdinalIgnoreCase) &&
                !ext.Equals(".docm", StringComparison.OrdinalIgnoreCase)) return null;
            if (new DriveInfo(path.Substring(0, 1)).DriveType != DriveType.Fixed) return null;

            var package = new WordPackage(path);
            try
            {
                XElement drawing = package.FindDrawing(anchor, edit, shapeId);
                if (drawing == null) return null;
                return OfficeXml.Drawing(drawing, package.Resolve, package.OpenImage);
            }
            finally { if (!package.transferred) package.Dispose(); }
        }

        private XmlReader Xml(string name, int limit)
        {
            var part = zip.GetEntry(name);
            if (part == null || part.Length > limit) throw new InvalidDataException();
            var settings = OfficeXml.Settings(limit);
            settings.CloseInput = true;
            var stream = part.Open();
            try { return XmlReader.Create(stream, settings); }
            catch { stream.Dispose(); throw; }
        }

        private XElement FindDrawing(int anchor, int edit, int? shapeId)
        {
            string anchorId = unchecked((uint)anchor).ToString("X8", CultureInfo.InvariantCulture);
            string editId = unchecked((uint)edit).ToString("X8", CultureInfo.InvariantCulture);
            string tag = shapeId.HasValue ? "anchor" : "inline";
            XElement match = null;
            using (var reader = Xml("word/document.xml", 16 * 1024 * 1024))
            {
                int excluded = -1;
                while (reader.Read())
                {
                    if (excluded >= 0)
                    {
                        if (reader.Depth == excluded && reader.NodeType == XmlNodeType.EndElement) excluded = -1;
                        continue;
                    }
                    if (reader.NodeType != XmlNodeType.Element) continue;
                    string name = reader.LocalName;
                    if ((name == "hyperlink" || name == "object" || name == "fldSimple") &&
                        reader.NamespaceURI == WordNs && !reader.IsEmptyElement)
                    {
                        excluded = reader.Depth;
                        continue;
                    }
                    if (name != tag || reader.NamespaceURI != DrawingNs ||
                        !string.Equals(reader.GetAttribute("anchorId", Word14), anchorId, StringComparison.OrdinalIgnoreCase) ||
                        !string.Equals(reader.GetAttribute("editId", Word14), editId, StringComparison.OrdinalIgnoreCase)) continue;
                    if (match != null) return null; // Duplicate identifiers must not select a neighbour.
                    using (var node = reader.ReadSubtree()) match = XElement.Load(node);
                    if (shapeId.HasValue)
                    {
                        var prop = match.Element(XName.Get("docPr", DrawingNs));
                        if (prop == null || (long?)prop.Attribute("id") != unchecked((uint)shapeId.Value)) return null;
                    }
                }
            }
            return match;
        }

        private string Resolve(string id)
        {
            if (string.IsNullOrEmpty(id)) throw new InvalidDataException();
            string target = null;
            using (var reader = Xml("word/_rels/document.xml.rels", 4 * 1024 * 1024))
            {
                if (reader.MoveToContent() != XmlNodeType.Element || reader.LocalName != "Relationships" ||
                    reader.NamespaceURI != OfficeXml.Rel.NamespaceName) throw new InvalidDataException();
                while (reader.ReadToFollowing("Relationship", OfficeXml.Rel.NamespaceName))
                {
                    if (reader.Depth != 1 || reader.GetAttribute("Id") != id) continue;
                    if (target != null) throw new InvalidDataException();
                    using (var node = reader.ReadSubtree())
                        target = OfficeXml.ValidateTarget(XElement.Load(node), "image");
                }
            }
            if (target == null) throw new InvalidDataException();
            return target;
        }

        private Picture OpenImage(string target, XElement fill, XElement properties)
        {
            var part = zip.GetEntry(target.Substring(1));
            if (part == null || part.Length < 16) throw new InvalidDataException();
            media = part.Open();
            Header = new byte[(int)Math.Min(88L, part.Length)];
            for (int p = 0, n; p < Header.Length; p += n)
            {
                n = media.Read(Header, p, Header.Length - p);
                if (n == 0) throw new EndOfStreamException();
            }
            // GIF transport ends at the first frame. Its size cannot be inferred
            // from the ZIP entry, which may also hold hundreds of later frames.
            if (WordImages.IsGif(Header))
                return WordImages.BufferMedia(media.Read, fill, properties, Header);
            if (part.Length > Picture.MaxBytes) throw new InvalidDataException();
            Length = (int)part.Length;
            var image = new Picture(this, fill, properties);
            transferred = true;
            return image;
        }

        public void WriteTo(Stream target)
        {
            target.Write(Header, 0, Header.Length);
            int left = Length - Header.Length;
            var buffer = new byte[Math.Min(left, 65536)];
            while (left > 0)
            {
                int count = media.Read(buffer, 0, Math.Min(buffer.Length, left));
                if (count == 0) throw new EndOfStreamException();
                target.Write(buffer, 0, count);
                left -= count;
            }
            if (media.ReadByte() != -1) throw new InvalidDataException();
        }

        public void Dispose()
        {
            try { if (media != null) media.Dispose(); }
            finally { zip.Dispose(); }
        }
    }
}

