using System;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Xml.Linq;

namespace OfficePictureZoom
{
    // In compatibility mode Word exports ordinary pictures as w:pict/v:shape,
    // even when the source is a modern PNG. Never treat an OLE preview as a picture.
    internal static class LegacyWord
    {
        private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private static readonly XNamespace V = "urn:schemas-microsoft-com:vml";
        private static readonly XNamespace O = "urn:schemas-microsoft-com:office:office";
        private static readonly XNamespace Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        private static readonly XNamespace Wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        private static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;

        internal static Picture Read(XElement body, XElement rels, int? shapeId, string shapeName, Func<string, byte[]> binary)
        {
            if (body == null || rels == null || binary == null) return null;
            try
            {
                // Do not decode the VML fallback of a modern drawing that was rejected.
                if (body.Descendants(Wp + (shapeId.HasValue ? "anchor" : "inline")).Any()) return null;
                var candidates = body.Descendants(W + "pict").Elements(V + "shape")
                    .Where(x => IsKind(x, shapeId.HasValue)).ToArray();
                var shape = Match(candidates, shapeId, shapeName);
                if (shape == null || (string)shape.Attribute("type") != "#_x0000_t75") return null;
                var pict = shape.Parent;
                if (pict.Parent == null || pict.Parent.Name != W + "r" ||
                    pict.Elements(V + "shape").Count() != 1 ||
                    pict.Descendants(O + "OLEObject").Any() || pict.Descendants(V + "group").Any() ||
                    shape.Ancestors().Any(x => x.Name == W + "object" || x.Name == W + "hyperlink" ||
                        x.Name == W + "fldSimple" || x.Name == Mc + "AlternateContent" ||
                        x.Name == V + "group" || x.Name == V + "shape")) return null;
                var para = pict.Ancestors(W + "p").FirstOrDefault();
                if (para == null || para.Descendants(W + "fldChar").Any() || para.Descendants(W + "instrText").Any())
                    return null;
                var image = shape.Elements(V + "imagedata").SingleOrDefault();
                if (image == null || shape.DescendantsAndSelf().Attributes().Any(a =>
                    a.Name.LocalName == "href" || a.Name.LocalName == "src" ||
                    a.Name.LocalName == "link" || a.Name.LocalName == "althref" ||
                    a.Name.LocalName == "ole" || a.Name.LocalName == "path" ||
                    a.Name.LocalName == "clip" || a.Name.LocalName == "relid")) return null;
                if (shape.Elements().Any(e => e.Name == V + "path" || e.Name == O + "skew" ||
                    e.Name.LocalName == "clippath" || e.Name == V + "textbox")) return null;
                string target = OfficeXml.Target(rels, (string)image.Attribute(OfficeXml.R + "id"), "image");
                if (!target.StartsWith("/", StringComparison.Ordinal)) target = "/word/" + target;
                if (!target.StartsWith("/word/media/", StringComparison.Ordinal) ||
                    target.Contains("..") || target.Substring("/word/media/".Length).Contains("/")) return null;

                var crop = new XElement(OfficeXml.A + "srcRect");
                foreach (string edge in new[] { "left", "top", "right", "bottom" })
                {
                    string value = (string)image.Attribute("crop" + edge);
                    if (value != null) crop.SetAttributeValue(edge.Substring(0, 1), Crop(value));
                }
                var transform = new XElement(OfficeXml.A + "xfrm");
                string rotation = Style(shape, "rotation");
                if (rotation != null)
                {
                    decimal degrees = Fraction(rotation);
                    transform.SetAttributeValue("rot", (int)Math.Round((degrees % 360m) * 60000m));
                }
                string flip = Style(shape, "flip");
                if (flip != null)
                {
                    foreach (string axis in flip.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries))
                    {
                        if (axis != "x" && axis != "y") return null;
                        transform.SetAttributeValue(axis == "x" ? "flipH" : "flipV", true);
                    }
                }
                if (Style(shape, "clip") != null) return null;
                return new Picture(binary(target), new XElement("fill", crop), new XElement("properties", transform));
            }
            catch (InvalidOperationException) { return null; }
            catch (InvalidDataException) { return null; }
            catch (OverflowException) { return null; }
            catch (FormatException) { return null; }
        }

        private static string ShapeKey(XElement x)
        {
            return (string)x.Attribute(O + "spid") ?? (string)x.Attribute("id") ?? "";
        }

        private static bool IsKind(XElement x, bool floating)
        {
            string key = ShapeKey(x);
            string pos = Style(x, "position");
            return floating ? key.StartsWith("_x0000_s", StringComparison.Ordinal) &&
                                  (pos == "absolute" || pos == "relative")
                            : key.StartsWith("_x0000_i", StringComparison.Ordinal) &&
                                  (pos == null || pos == "static");
        }

        private static XElement Match(XElement[] candidates, int? shapeId, string name)
        {
            if (!shapeId.HasValue) return candidates.SingleOrDefault();
            // Word can renumber spids when exporting only the anchor paragraph.
            // Match only a persistent name or the sole anonymous picture.
            // Never infer a position from the generated _x0000_sNNNN suffix.
            if (!string.IsNullOrEmpty(name))
            {
                var named = candidates.Where(x => x.Attribute(O + "spid") != null &&
                    (string)x.Attribute("id") == name).SingleOrDefault();
                if (named != null) return named;
            }
            if (candidates.Length == 1 && candidates[0].Attribute(O + "spid") == null)
                return candidates[0];
            return null;
        }

        private static string Style(XElement x, string key)
        {
            var style = (string)x.Attribute("style") ?? "";
            return style.Split(';').Select(s => s.Split(new[] { ':' }, 2))
                .Where(pair => pair.Length == 2 && pair[0].Trim().Equals(key, StringComparison.OrdinalIgnoreCase))
                .Select(pair => pair[1].Trim().ToLowerInvariant()).SingleOrDefault();
        }

        // VML fractions are decimal values or signed 16.16 fixed-point values ending in 'f'.
        private static decimal Fraction(string text)
        {
            text = text.Trim();
            if (text.EndsWith("f", StringComparison.OrdinalIgnoreCase))
                return int.Parse(text.Substring(0, text.Length - 1), NumberStyles.Integer, Invariant) / 65536m;
            return decimal.Parse(text, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint, Invariant);
        }

        private static int Crop(string text)
        {
            decimal n = Fraction(text);
            if (n >= 1m) throw new InvalidDataException();
            return n <= 0m ? 0 : (int)Math.Round(n * 100000m);
        }
    }
}

