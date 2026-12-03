using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace XSlide.Tests
{
    /// <summary>测试用最小 pptx 生成器（不依赖 PowerPoint）。</summary>
    internal static class PptxBuilder
    {
        public static byte[] Build(params Action<ShapeTree>[] slides)
        {
            var stream = new MemoryStream();
            using (var document = PresentationDocument.Create(stream, PresentationDocumentType.Presentation))
            {
                var presentationPart = document.AddPresentationPart();
                presentationPart.Presentation = new Presentation(new SlideIdList());

                uint slideId = 256;
                foreach (var build in slides)
                {
                    var slidePart = presentationPart.AddNewPart<SlidePart>();
                    var tree = new ShapeTree(
                        new NonVisualGroupShapeProperties(
                            new NonVisualDrawingProperties { Id = 1U, Name = "" },
                            new NonVisualGroupShapeDrawingProperties(),
                            new ApplicationNonVisualDrawingProperties()),
                        new GroupShapeProperties());

                    build(tree);

                    slidePart.Slide = new Slide(new CommonSlideData(tree));
                    presentationPart.Presentation.SlideIdList.Append(new SlideId
                    {
                        Id = slideId++,
                        RelationshipId = presentationPart.GetIdOfPart(slidePart)
                    });
                }
            }
            return stream.ToArray();
        }

        public static void Text(ShapeTree tree, uint id, params string[] runs)
        {
            var body = new P.TextBody(new A.BodyProperties(), new A.ListStyle());
            var paragraph = new A.Paragraph();

            foreach (var run in runs)
            {
                paragraph.Append(new A.Run(new A.RunProperties(), new A.Text(run)));
            }
            body.Append(paragraph);

            tree.Append(new Shape(
                new NonVisualShapeProperties(
                    new NonVisualDrawingProperties { Id = id, Name = "Text " + id },
                    new NonVisualShapeDrawingProperties(),
                    new ApplicationNonVisualDrawingProperties()),
                new ShapeProperties(
                    new A.Transform2D(
                        new A.Offset { X = 100000L, Y = 100000L },
                        new A.Extents { Cx = 4000000L, Cy = 800000L }),
                    new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }),
                body));
        }

        public static void Table(ShapeTree tree, uint id, params string[][] rows)
        {
            var columns = 0;
            foreach (var row in rows) columns = Math.Max(columns, row.Length);

            var table = new A.Table();
            table.Append(new A.TableProperties { FirstRow = true, BandRow = true });
            table.Append(new A.TableGrid(BuildColumns(columns)));

            foreach (var row in rows)
            {
                var tableRow = new A.TableRow { Height = 400000L };
                for (var i = 0; i < columns; i++)
                {
                    var value = i < row.Length ? row[i] : string.Empty;
                    tableRow.Append(new A.TableCell(
                        new A.TextBody(
                            new A.BodyProperties(),
                            new A.ListStyle(),
                            new A.Paragraph(new A.Run(new A.Text(value)))),
                        new A.TableCellProperties()));
                }
                table.Append(tableRow);
            }

            tree.Append(new GraphicFrame(
                new NonVisualGraphicFrameProperties(
                    new NonVisualDrawingProperties { Id = id, Name = "Table " + id },
                    new NonVisualGraphicFrameDrawingProperties(),
                    new ApplicationNonVisualDrawingProperties()),
                new P.Transform(
                    new A.Offset { X = 100000L, Y = 1200000L },
                    new A.Extents { Cx = 5000000L, Cy = 2000000L }),
                new A.Graphic(new A.GraphicData(table)
                {
                    Uri = "http://schemas.openxmlformats.org/drawingml/2006/table"
                })));
        }

        private static A.TableGrid BuildColumns(int count)
        {
            var grid = new A.TableGrid();
            for (var i = 0; i < count; i++)
            {
                grid.Append(new A.GridColumn { Width = 2500000L });
            }
            return grid;
        }
    }

    /// <summary>读回输出，做断言用。</summary>
    internal static class PptxReader
    {
        public static int SlideCount(byte[] pptx)
        {
            using (var stream = new MemoryStream(pptx))
            using (var document = PresentationDocument.Open(stream, false))
            {
                return document.PresentationPart.SlideParts.Count();
            }
        }

        public static string SlideText(byte[] pptx, int index)
        {
            using (var stream = new MemoryStream(pptx))
            using (var document = PresentationDocument.Open(stream, false))
            {
                var slide = OrderedSlides(document)[index];
                var text = string.Empty;
                foreach (var run in slide.Slide.Descendants<A.Text>()) text += run.Text;
                return text;
            }
        }

        public static string SlideXml(byte[] pptx, int index)
        {
            using (var stream = new MemoryStream(pptx))
            using (var document = PresentationDocument.Open(stream, false))
            {
                return OrderedSlides(document)[index].Slide.OuterXml;
            }
        }

        public static List<string[]> TableCells(byte[] pptx, int slideIndex)
        {
            using (var stream = new MemoryStream(pptx))
            using (var document = PresentationDocument.Open(stream, false))
            {
                var slide = OrderedSlides(document)[slideIndex].Slide;
                var table = slide.Descendants<A.Table>().First();
                var rows = new List<string[]>();

                foreach (var row in table.Elements<A.TableRow>())
                {
                    var cells = new List<string>();
                    foreach (var cell in row.Elements<A.TableCell>())
                    {
                        var text = string.Empty;
                        foreach (var run in cell.Descendants<A.Text>()) text += run.Text;
                        cells.Add(text);
                    }
                    rows.Add(cells.ToArray());
                }
                return rows;
            }
        }

        public static List<byte[]> Images(byte[] pptx, int slideIndex)
        {
            var result = new List<byte[]>();
            using (var stream = new MemoryStream(pptx))
            using (var document = PresentationDocument.Open(stream, false))
            {
                var slidePart = OrderedSlides(document)[slideIndex];
                foreach (var blip in slidePart.Slide.Descendants<A.Blip>())
                {
                    if (blip.Embed == null || string.IsNullOrEmpty(blip.Embed.Value)) continue;
                    var part = slidePart.GetPartById(blip.Embed.Value) as ImagePart;
                    if (part == null) continue;
                    using (var image = part.GetStream())
                    using (var buffer = new MemoryStream())
                    {
                        image.CopyTo(buffer);
                        result.Add(buffer.ToArray());
                    }
                }
            }
            return result;
        }

        public static int PictureCount(byte[] pptx, int slideIndex)
        {
            using (var stream = new MemoryStream(pptx))
            using (var document = PresentationDocument.Open(stream, false))
            {
                return OrderedSlides(document)[slideIndex].Slide.Descendants<Picture>().Count();
            }
        }

        public static int ShapeCount(byte[] pptx, int slideIndex)
        {
            using (var stream = new MemoryStream(pptx))
            using (var document = PresentationDocument.Open(stream, false))
            {
                return OrderedSlides(document)[slideIndex].Slide.Descendants<Shape>().Count();
            }
        }

        public static List<string> HyperlinkTargets(byte[] pptx, int slideIndex)
        {
            var targets = new List<string>();
            using (var stream = new MemoryStream(pptx))
            using (var document = PresentationDocument.Open(stream, false))
            {
                var part = OrderedSlides(document)[slideIndex];
                foreach (var relationship in part.HyperlinkRelationships)
                {
                    targets.Add(relationship.Uri.ToString());
                }
            }
            return targets;
        }

        public static int HyperlinkClickCount(byte[] pptx, int slideIndex)
        {
            using (var stream = new MemoryStream(pptx))
            using (var document = PresentationDocument.Open(stream, false))
            {
                return OrderedSlides(document)[slideIndex].Slide.Descendants<A.HyperlinkOnClick>().Count();
            }
        }

        public static int AttachmentCount(byte[] pptx, int slideIndex)
        {
            using (var stream = new MemoryStream(pptx))
            using (var document = PresentationDocument.Open(stream, false))
            {
                return OrderedSlides(document)[slideIndex].EmbeddedObjectParts.Count();
            }
        }

        public static byte[] FirstAttachmentBytes(byte[] pptx, int slideIndex)
        {
            using (var stream = new MemoryStream(pptx))
            using (var document = PresentationDocument.Open(stream, false))
            {
                var part = OrderedSlides(document)[slideIndex].EmbeddedObjectParts.First();
                using (var data = part.GetStream())
                using (var buffer = new MemoryStream())
                {
                    data.CopyTo(buffer);
                    return buffer.ToArray();
                }
            }
        }

        public static int OleObjectCount(byte[] pptx, int slideIndex)
        {
            using (var stream = new MemoryStream(pptx))
            using (var document = PresentationDocument.Open(stream, false))
            {
                return OrderedSlides(document)[slideIndex].Slide
                    .Descendants<DocumentFormat.OpenXml.Presentation.OleObject>().Count();
            }
        }

        private static List<SlidePart> OrderedSlides(PresentationDocument document)
        {
            var result = new List<SlidePart>();
            var part = document.PresentationPart;
            foreach (var slideId in part.Presentation.SlideIdList.Elements<SlideId>())
            {
                result.Add((SlidePart)part.GetPartById(slideId.RelationshipId.Value));
            }
            return result;
        }
    }
}
