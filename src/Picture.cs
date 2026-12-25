using System;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Xml;
using System.Xml.Linq;

namespace OfficePictureZoom
{
    // Only the selected image and its numeric transform ever cross the process boundary.
    internal sealed class Picture : IDisposable
    {
        internal const int MaxBytes = 80 * 1024 * 1024;

        // A payload has a single owner. The UI hands it to the pipe writer, which
        // never calls Office or holds a reference to a COM object.
        internal interface ISource : IDisposable
        {
            int Length { get; }
            byte[] Header { get; }
            void WriteTo(Stream target);
        }

        private ISource source;
        private byte[] bytes;
        internal int Length { get; private set; }
        internal readonly string Arguments;

        internal Picture(ISource input, XElement fill, XElement properties) : this(input.Header, fill, properties)
        {
            if (input.Length < 16 || input.Length > MaxBytes) throw new InvalidDataException();
            Length = input.Length;
            source = input;
            bytes = null;
        }

        // Materialize only for consumers which need a byte array (including tests).
        internal byte[] Bytes
        {
            get
            {
                if (bytes != null) return bytes;
                if (source == null) throw new ObjectDisposedException("Picture");
                var result = new byte[Length];
                using (var target = new MemoryStream(result, true))
                {
                    WriteTo(target);
                    if (target.Position != Length) throw new EndOfStreamException();
                }
                return bytes = result;
            }
        }

        internal void WriteTo(Stream target)
        {
            if (bytes != null) { target.Write(bytes, 0, Length); return; }
            if (source == null) throw new ObjectDisposedException("Picture");
            var input = source;
            source = null;
            using (input) input.WriteTo(target);
        }

        public void Dispose()
        {
            var input = source;
            source = null;
            bytes = null;
            if (input != null) input.Dispose();
        }


        internal Picture(byte[] bytes, XElement fill = null, XElement properties = null)
        {
            if (!Supported(bytes)) throw new InvalidDataException();
            this.bytes = bytes;
            Length = bytes.Length;
            var src = fill == null ? null : fill.Element(OfficeXml.A + "srcRect");
            var tr = properties == null ? null : properties.Element(OfficeXml.A + "xfrm");
            int l = Crop(src, "l"), t = Crop(src, "t"), r = Crop(src, "r"), b = Crop(src, "b");
            if (l + r >= 100000 || t + b >= 100000) throw new InvalidDataException();
            int angle = tr == null ? 0 : ((int?)tr.Attribute("rot") ?? 0);
            angle = (angle % 21600000 + 21600000) % 21600000;
            int flipH = Flag(tr, "flipH"), flipV = Flag(tr, "flipV");
            Arguments = (l | t | r | b | angle | flipH | flipV) == 0 ? "--preview" :
                string.Format(CultureInfo.InvariantCulture, "--preview {0} {1} {2} {3} {4} {5} {6}",
                              l, t, r, b, angle, flipH, flipV);
        }

        private static int Flag(XElement e, string name)
        {
            return e != null && ((bool?)e.Attribute(name) ?? false) ? 1 : 0;
        }

        private static int Crop(XElement e, string name)
        {
            if (e == null) return 0;
            // Negative percentages are empty margins, not hidden picture content.
            int n = (int?)e.Attribute(name) ?? 0;
            if (n >= 100000) throw new InvalidDataException();
            return Math.Max(n, 0);
        }

        private static bool Supported(byte[] b)
        {
            if (b == null || b.Length < 16 || b.Length > MaxBytes) return false;
            uint tag = BitConverter.ToUInt32(b, 0);
            return (b[0] == 0xff && b[1] == 0xd8 && b[2] == 0xff) ||
                tag == 0x474e5089 || tag == 0x38464947 || (b[0] == 66 && b[1] == 77) ||
                tag == 0x002a4949 || tag == 0x2a004d4d || tag == 0x9ac6cdd7 ||
                tag == 0x00090001 || tag == 0x00090002 ||
                (b.Length >= 88 && tag == 1 && BitConverter.ToUInt32(b, 40) == 0x464d4520);
        }
    }

    internal static class OfficeXml
    {
        internal static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
        internal static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        internal static readonly XNamespace Rel = "http://schemas.openxmlformats.org/package/2006/relationships";
        private static readonly XNamespace Pkg = "http://schemas.microsoft.com/office/2006/xmlPackage";
        private static readonly XNamespace Wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        private static readonly XNamespace Pic = "http://schemas.openxmlformats.org/drawingml/2006/picture";

        internal static XmlReaderSettings Settings(long max)
        {
            return new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = max
            };
        }

        internal static string Target(XElement rels, string id, string kind)
        {
            if (string.IsNullOrEmpty(id)) throw new InvalidDataException();
            var rel = rels.Elements(Rel + "Relationship").Single(e => (string)e.Attribute("Id") == id);
            return ValidateTarget(rel, kind);
        }

        internal static string ValidateTarget(XElement rel, string kind)
        {
            if (rel.Attribute("TargetMode") != null && (string)rel.Attribute("TargetMode") != "Internal")
                throw new InvalidDataException();
            if ((string)rel.Attribute("Type") != R.NamespaceName + "/" + kind) throw new InvalidDataException();
            string target = (string)rel.Attribute("Target");
            if (string.IsNullOrEmpty(target) || target.IndexOfAny(new [] { ':', '\\', '?', '#', '%' }) >= 0 ||
                target.StartsWith("//", StringComparison.Ordinal)) throw new InvalidDataException();
            return target;
        }

        private const int XmlLimit = 120 * 1024 * 1024;

        // Word may include several large images in one paragraph. Keep metadata
        // in small subtrees and stream only the requested image out of the package.
        private static XElement Metadata(string xml, string name)
        {
            using (var reader = XmlReader.Create(new StringReader(xml), Settings(XmlLimit)))
            {
                while (reader.ReadToFollowing("part", Pkg.NamespaceName))
                {
                    if (reader.GetAttribute("name", Pkg.NamespaceName) != name) continue;
                    using (var fragment = reader.ReadSubtree()) return XElement.Load(fragment);
                }
            }
            throw new InvalidDataException();
        }

        private static Picture Binary(string xml, string target, XElement fill, XElement properties)
        {
            using (var reader = XmlReader.Create(new StringReader(xml), Settings(XmlLimit)))
            {
                while (reader.ReadToFollowing("part", Pkg.NamespaceName))
                {
                    if (reader.GetAttribute("name", Pkg.NamespaceName) != target) continue;
                    using (var part = reader.ReadSubtree())
                    {
                        if (!part.ReadToFollowing("binaryData", Pkg.NamespaceName)) throw new InvalidDataException();
                        return WordImages.BufferMedia(part.ReadElementContentAsBase64, fill, properties);
                    }
                }
            }
            throw new InvalidDataException();
        }

        // A floating picture shares its anchor paragraph with other shapes. Never take
        // the first binary part, or fall back to a different object if a match fails.
        internal static Picture ReadWord(string xml, int? shapeId, string shapeName = null)
        {
            if (string.IsNullOrEmpty(xml) || xml.Length > XmlLimit) return null;
            var body = Metadata(xml, "/word/document.xml");
            var candidates = shapeId.HasValue ?
                body.Descendants(Wp + "anchor").Where(e => e.Element(Wp + "docPr") != null &&
                    (long?)e.Element(Wp + "docPr").Attribute("id") == unchecked((uint)shapeId.Value)) :
                body.Descendants(Wp + "inline");
            var matches = candidates.Take(2).ToArray();
            if (matches.Length > 1) return null;
            if (matches.Length == 0 && !body.Descendants(XName.Get("imagedata","urn:schemas-microsoft-com:vml")).Any())
                return null;
            var rels = Metadata(xml, "/word/_rels/document.xml.rels")
                .Element(Pkg + "xmlData").Element(Rel + "Relationships");
            if (matches.Length == 0)
                return LegacyWord.Read(body, rels, shapeId, shapeName, target => {
                    using (var image = Binary(xml, target, null, null)) return image.Bytes;
                });
            return Drawing(matches[0], id => Target(rels, id, "image"),
                (target, fill, properties) => Binary(xml, target, fill, properties));
        }

        internal static Picture Drawing(XElement drawing, XElement rels, Func<string,byte[]> binary)
        {
            return Drawing(drawing, id => Target(rels, id, "image"),
                (target, fill, properties) => new Picture(binary(target), fill, properties));
        }

        internal static Picture Drawing(XElement drawing, Func<string,string> resolve,
            Func<string,XElement,XElement,Picture> readImage)
        {
            XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            if (drawing.Descendants(A + "hlinkClick").Any() || drawing.Ancestors(w+"hyperlink").Any() ||
                drawing.Ancestors(w+"object").Any() || drawing.Ancestors(w+"fldSimple").Any()) return null;
            var graphic = drawing.Element(A + "graphic");
            var data = graphic == null ? null : graphic.Element(A + "graphicData");
            var pic = data == null ? null : data.Element(Pic + "pic");
            if (pic == null) return null;
            var fill = pic.Element(Pic + "blipFill");
            var blip = fill == null ? null : fill.Element(A + "blip");
            if (blip == null || blip.Attribute(R + "link") != null || blip.Attribute(R + "embed") == null)
                return null;
            var target = resolve((string)blip.Attribute(R + "embed"));
            if (!target.StartsWith("/", StringComparison.Ordinal)) target = "/word/" + target;
            if (!target.StartsWith("/word/media/", StringComparison.Ordinal) || target.Contains("..")) return null;
            return readImage(target, fill, pic.Element(Pic + "spPr"));
        }
    }
}


