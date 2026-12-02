using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace XSlide.Samples
{
    /// <summary>
    /// 生成一个 PowerPoint 能正常打开的模板（含 slideMaster / slideLayout / theme），
    /// 然后调用 XSlide 渲染出成品。
    /// </summary>
    internal static class TemplateBuilder
    {
        private const string ThemeXml = @"<a:theme xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main' name='XSlide'>
<a:themeElements>
<a:clrScheme name='XSlide'>
<a:dk1><a:sysClr val='windowText' lastClr='000000'/></a:dk1>
<a:lt1><a:sysClr val='window' lastClr='FFFFFF'/></a:lt1>
<a:dk2><a:srgbClr val='203864'/></a:dk2>
<a:lt2><a:srgbClr val='F2F2F2'/></a:lt2>
<a:accent1><a:srgbClr val='2F5597'/></a:accent1>
<a:accent2><a:srgbClr val='4472C4'/></a:accent2>
<a:accent3><a:srgbClr val='A5A5A5'/></a:accent3>
<a:accent4><a:srgbClr val='FFC000'/></a:accent4>
<a:accent5><a:srgbClr val='5B9BD5'/></a:accent5>
<a:accent6><a:srgbClr val='70AD47'/></a:accent6>
<a:hlink><a:srgbClr val='0563C1'/></a:hlink>
<a:folHlink><a:srgbClr val='954F72'/></a:folHlink>
</a:clrScheme>
<a:fontScheme name='XSlide'>
<a:majorFont><a:latin typeface='Calibri Light'/><a:ea typeface='微软雅黑'/><a:cs typeface=''/></a:majorFont>
<a:minorFont><a:latin typeface='Calibri'/><a:ea typeface='微软雅黑'/><a:cs typeface=''/></a:minorFont>
</a:fontScheme>
<a:fmtScheme name='XSlide'>
<a:fillStyleLst>
<a:solidFill><a:schemeClr val='phClr'/></a:solidFill>
<a:solidFill><a:schemeClr val='phClr'><a:tint val='50000'/></a:schemeClr></a:solidFill>
<a:solidFill><a:schemeClr val='phClr'><a:shade val='80000'/></a:schemeClr></a:solidFill>
</a:fillStyleLst>
<a:lnStyleLst>
<a:ln w='6350'><a:solidFill><a:schemeClr val='phClr'/></a:solidFill></a:ln>
<a:ln w='12700'><a:solidFill><a:schemeClr val='phClr'/></a:solidFill></a:ln>
<a:ln w='19050'><a:solidFill><a:schemeClr val='phClr'/></a:solidFill></a:ln>
</a:lnStyleLst>
<a:effectStyleLst>
<a:effectStyle><a:effectLst/></a:effectStyle>
<a:effectStyle><a:effectLst/></a:effectStyle>
<a:effectStyle><a:effectLst/></a:effectStyle>
</a:effectStyleLst>
<a:bgFillStyleLst>
<a:solidFill><a:schemeClr val='phClr'/></a:solidFill>
<a:solidFill><a:schemeClr val='phClr'><a:tint val='95000'/></a:schemeClr></a:solidFill>
<a:solidFill><a:schemeClr val='phClr'><a:shade val='80000'/></a:schemeClr></a:solidFill>
</a:bgFillStyleLst>
</a:fmtScheme>
</a:themeElements>
</a:theme>";

        private const string LayoutXml = @"<p:sldLayout xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships' xmlns:p='http://schemas.openxmlformats.org/presentationml/2006/main' type='obj' preserve='1'>
<p:cSld name='Blank'>
<p:spTree>
<p:nvGrpSpPr><p:cNvPr id='1' name=''/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
<p:grpSpPr/>
</p:spTree>
</p:cSld>
<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>";

        private const string MasterXmlTemplate = @"<p:sldMaster xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships' xmlns:p='http://schemas.openxmlformats.org/presentationml/2006/main'>
<p:cSld>
<p:bg><p:bgRef idx='1001'><a:schemeClr val='bg1'/></p:bgRef></p:bg>
<p:spTree>
<p:nvGrpSpPr><p:cNvPr id='1' name=''/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
<p:grpSpPr/>
</p:spTree>
</p:cSld>
<p:clrMap bg1='lt1' tx1='dk1' bg2='lt2' tx2='dk2' accent1='accent1' accent2='accent2' accent3='accent3' accent4='accent4' accent5='accent5' accent6='accent6' hlink='hlink' folHlink='folHlink'/>
<p:sldLayoutIdLst><p:sldLayoutId id='2147483649' r:id='{LAYOUT_RID}'/></p:sldLayoutIdLst>
<p:txStyles>
<p:titleStyle><a:lvl1pPr><a:defRPr sz='4400'/></a:lvl1pPr></p:titleStyle>
<p:bodyStyle><a:lvl1pPr><a:defRPr sz='2000'/></a:lvl1pPr></p:bodyStyle>
<p:otherStyle><a:lvl1pPr><a:defRPr sz='1800'/></a:lvl1pPr></p:otherStyle>
</p:txStyles>
</p:sldMaster>";

        public static byte[] Create(string logoPath)
        {
            var logo = File.ReadAllBytes(logoPath);

            var stream = new MemoryStream();
            using (var document = PresentationDocument.Create(stream, PresentationDocumentType.Presentation))
            {
                var presentationPart = document.AddPresentationPart();

                var masterPart = presentationPart.AddNewPart<SlideMasterPart>();
                var themePart = masterPart.AddNewPart<ThemePart>();
                themePart.Theme = new A.Theme(ThemeXml);

                var layoutPart = masterPart.AddNewPart<SlideLayoutPart>();
                layoutPart.SlideLayout = new SlideLayout(LayoutXml);
                masterPart.SlideMaster = new SlideMaster(MasterXmlTemplate.Replace("{LAYOUT_RID}", masterPart.GetIdOfPart(layoutPart)));

                presentationPart.Presentation = new Presentation(
                    new SlideMasterIdList(new SlideMasterId
                    {
                        Id = 2147483648U,
                        RelationshipId = presentationPart.GetIdOfPart(masterPart)
                    }),
                    new SlideIdList(),
                    new SlideSize { Cx = 12192000, Cy = 6858000 },
                    new NotesSize { Cx = 6858000, Cy = 9144000 });

                uint slideId = 256;

                // 1. 封面
                AddSlide(presentationPart, layoutPart, ref slideId, tree =>
                {
                    tree.Append(Box(10, 0, 0, 12192000, 6858000, "1F3864", null));
                    tree.Append(Text(11, "XALL", 457200, 400000, 6000000, 700000, 24, "8EAADB", false));
                    tree.Append(Text(12, "{{Title}}", 800000, 1800000, 10000000, 1600000, 44, "FFFFFF", true));
                    tree.Append(Text(13, "{{Subtitle}}", 800000, 3500000, 9000000, 800000, 20, "D6DCE5", false));
                    tree.Append(Text(14, "生成日期：{{Date:yyyy年MM月dd日}}", 800000, 4400000, 8000000, 600000, 14, "BDD7EE", false));
                    tree.Append(Text(15, "{{Photo}}", 9200000, 4200000, 2200000, 1800000, 12, "FFFFFF", false));
                });

                // 2. 表格
                AddSlide(presentationPart, layoutPart, ref slideId, tree =>
                {
                    tree.Append(Text(12, "区域收入", 600000, 400000, 8000000, 700000, 28, "1F3864", true));
                    tree.Append(Text(13, "以下数据由 XSlide 按模板行复制生成", 600000, 1050000, 8000000, 500000, 14, "595959", false));
                    tree.Append(Table(20, 600000, 1700000, 10992000, 3000000,
                        new[] { "区域", "收入（万元）", "同比" },
                        new[] { "{{Items.Region}}", "{{Items.Revenue:N1}}", "{{Items.Growth:P1}}" }));
                });

                // 3. 图片 + 公司
                AddSlide(presentationPart, layoutPart, ref slideId, tree =>
                {
                    tree.Append(Text(12, "{{Company}}", 600000, 400000, 8000000, 700000, 28, "1F3864", true));
                    tree.Append(Text(13, "图片标签会把形状替换成同尺寸图片；换图片不用改版式。", 600000, 1050000, 10000000, 500000, 14, "595959", false));
                    tree.Append(Text(14, "{{Photo}}", 600000, 1800000, 3600000, 3000000, 12, "808080", false));
                });

                // 4. 复制页模板
                AddSlide(presentationPart, layoutPart, ref slideId, tree =>
                {
                    tree.Append(Box(10, 0, 0, 12192000, 150000, "2F5597", null));
                    tree.Append(Text(12, "{{item.Name}}", 800000, 700000, 8000000, 900000, 36, "1F3864", true));
                    tree.Append(Text(13, "数量：{{item.Qty}}", 800000, 2200000, 6000000, 600000, 20, "404040", false));
                    tree.Append(Text(14, "金额：￥{{item.Amount:N0}}", 800000, 2900000, 6000000, 600000, 20, "404040", false));
                    tree.Append(Text(15, "本页由第 4 页模板复制生成", 800000, 5600000, 8000000, 400000, 12, "808080", false));
                });
            }
            return stream.ToArray();
        }

        public static byte[] CreateLogo()
        {
            using (var bitmap = new Bitmap(480, 320))
            using (var stream = new MemoryStream())
            {
                using (var graphics = Graphics.FromImage(bitmap))
                {
                    graphics.Clear(Color.FromArgb(47, 85, 151));
                    using (var font = new System.Drawing.Font("Arial", 64, FontStyle.Bold))
                    using (var brush = new SolidBrush(Color.White))
                    {
                        graphics.DrawString("XALL", font, brush, 70, 100);
                    }
                }
                bitmap.Save(stream, ImageFormat.Png);
                return stream.ToArray();
            }
        }

        private static void AddSlide(PresentationPart presentationPart, SlideLayoutPart layoutPart, ref uint slideId, Action<ShapeTree> build)
        {
            var slidePart = presentationPart.AddNewPart<SlidePart>();
            var tree = new ShapeTree(
                new NonVisualGroupShapeProperties(
                    new NonVisualDrawingProperties { Id = 1U, Name = "" },
                    new NonVisualGroupShapeDrawingProperties(),
                    new ApplicationNonVisualDrawingProperties()),
                new GroupShapeProperties());

            build(tree);

            slidePart.Slide = new P.Slide(
                new CommonSlideData(tree),
                new ColorMapOverride(new A.MasterColorMapping()));
            slidePart.AddPart(layoutPart);

            presentationPart.Presentation.SlideIdList.Append(new SlideId
            {
                Id = slideId++,
                RelationshipId = presentationPart.GetIdOfPart(slidePart)
            });
        }

        private static Shape Box(uint id, long x, long y, long cx, long cy, string fill, string text)
        {
            var properties = new ShapeProperties(
                new A.Transform2D(new A.Offset { X = x, Y = y }, new A.Extents { Cx = cx, Cy = cy }),
                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle },
                new A.SolidFill(new A.RgbColorModelHex { Val = fill }));

            var body = new P.TextBody(new A.BodyProperties(), new A.ListStyle());
            var paragraph = new A.Paragraph();
            if (text != null)
            {
                paragraph.Append(new A.Run(new A.RunProperties { Language = "zh-CN" }, new A.Text(text)));
            }
            body.Append(paragraph);

            return new Shape(
                new NonVisualShapeProperties(
                    new NonVisualDrawingProperties { Id = id, Name = "Box " + id },
                    new NonVisualShapeDrawingProperties(),
                    new ApplicationNonVisualDrawingProperties()),
                properties,
                body);
        }

        private static Shape Text(uint id, string text, long x, long y, long cx, long cy, double size, string color, bool bold)
        {
            var runProperties = new A.RunProperties
            {
                Language = "zh-CN",
                FontSize = (int)(size * 100),
                Bold = bold
            };
            runProperties.Append(new A.SolidFill(new A.RgbColorModelHex { Val = color }));

            var paragraph = new A.Paragraph(
                new A.ParagraphProperties { Alignment = A.TextAlignmentTypeValues.Left },
                new A.Run(runProperties, new A.Text(text)));

            var body = new P.TextBody(
                new A.BodyProperties { Anchor = A.TextAnchoringTypeValues.Top, Wrap = A.TextWrappingValues.Square },
                new A.ListStyle(),
                paragraph);

            return new Shape(
                new NonVisualShapeProperties(
                    new NonVisualDrawingProperties { Id = id, Name = "Text " + id },
                    new NonVisualShapeDrawingProperties(),
                    new ApplicationNonVisualDrawingProperties()),
                new ShapeProperties(
                    new A.Transform2D(new A.Offset { X = x, Y = y }, new A.Extents { Cx = cx, Cy = cy }),
                    new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }),
                body);
        }

        private static GraphicFrame Table(uint id, long x, long y, long cx, long cy, string[] headers, string[] templateRow)
        {
            var table = new A.Table();
            table.Append(new A.TableProperties { FirstRow = true, BandRow = true });

            var grid = new A.TableGrid();
            for (var i = 0; i < headers.Length; i++) grid.Append(new A.GridColumn { Width = cx / headers.Length });
            table.Append(grid);

            table.Append(Row(headers, true));
            table.Append(Row(templateRow, false));

            return new GraphicFrame(
                new NonVisualGraphicFrameProperties(
                    new NonVisualDrawingProperties { Id = id, Name = "Table " + id },
                    new NonVisualGraphicFrameDrawingProperties(),
                    new ApplicationNonVisualDrawingProperties()),
                new P.Transform(new A.Offset { X = x, Y = y }, new A.Extents { Cx = cx, Cy = cy }),
                new A.Graphic(new A.GraphicData(table)
                {
                    Uri = "http://schemas.openxmlformats.org/drawingml/2006/table"
                }));
        }

        private static A.TableRow Row(string[] values, bool header)
        {
            var row = new A.TableRow { Height = 500000L };
            foreach (var value in values)
            {
                var runProperties = new A.RunProperties
                {
                    Language = "zh-CN",
                    FontSize = 1400,
                    Bold = header
                };
                if (header) runProperties.Append(new A.SolidFill(new A.RgbColorModelHex { Val = "FFFFFF" }));

                var cell = new A.TableCell(
                    new A.TextBody(
                        new A.BodyProperties(),
                        new A.ListStyle(),
                        new A.Paragraph(new A.Run(runProperties, new A.Text(value)))),
                    CellProperties(header));
                row.Append(cell);
            }
            return row;
        }

        private static A.TableCellProperties CellProperties(bool header)
        {
            var properties = new A.TableCellProperties();
            properties.Append(new A.SolidFill(new A.RgbColorModelHex { Val = header ? "2F5597" : "EEF3FA" }));
            return properties;
        }
    }
}
