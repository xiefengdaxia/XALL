using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using A = DocumentFormat.OpenXml.Drawing;

namespace XAll.XSlide
{
    /// <summary>
    /// XSlide 入口：读 pptx 模板，按数据填充，输出新的 pptx。
    /// 不依赖 Office / COM，跨平台。
    /// </summary>
    public static class SlideTemplate
    {
        public static byte[] Render(byte[] template, object data)
        {
            return Render(template, ValueResolver.ToDictionary(data), new SlideRenderOptions());
        }

        public static byte[] Render(byte[] template, IDictionary<string, object> data)
        {
            return Render(template, data, new SlideRenderOptions());
        }

        public static byte[] Render(byte[] template, object data, SlideRenderOptions options)
        {
            return Render(template, ValueResolver.ToDictionary(data), options);
        }

        /// <summary>
        /// 渲染模板。data 可以是 IDictionary&lt;string,object&gt;、匿名对象或 POCO。
        /// </summary>
        public static byte[] Render(byte[] template, IDictionary<string, object> data, SlideRenderOptions options)
        {
            if (template == null) throw new ArgumentNullException("template");
            if (template.Length == 0) throw new ArgumentException("模板为空。", "template");

            options = options ?? new SlideRenderOptions();
            var resolver = new ValueResolver(data);

            using (var stream = new MemoryStream())
            {
                stream.Write(template, 0, template.Length);
                stream.Position = 0;

                using (var document = PresentationDocument.Open(stream, true))
                {
                    var presentationPart = document.PresentationPart;
                    if (presentationPart == null || presentationPart.Presentation == null)
                        throw new InvalidOperationException("不是有效的 pptx：缺少 presentation part。");

                    var slides = GetSlides(presentationPart);
                    var repeatIndex = options.RepeatSlideIndex;

                    if (repeatIndex > 0)
                    {
                        if (repeatIndex > slides.Count)
                            throw new ArgumentOutOfRangeException("options", "RepeatSlideIndex 超出范围（页数 " + slides.Count + "）。");
                        if (string.IsNullOrEmpty(options.RepeatKey))
                            throw new ArgumentException("设置了 RepeatSlideIndex 就必须给 RepeatKey。", "options");

                        Repeat(presentationPart, slides[repeatIndex - 1], resolver, options);
                    }

                    for (var i = 0; i < slides.Count; i++)
                    {
                        if (repeatIndex > 0 && i == repeatIndex - 1) continue;

                        var plan = TablePaginator.Plan(slides[i].Slide, resolver, options.RowsPerSlide);
                        if (plan != null)
                        {
                            Paginate(presentationPart, slides[i], resolver, plan);
                            continue;
                        }

                        FillSlide(slides[i], resolver);
                    }
                }

                return stream.ToArray();
            }
        }

        public static void SaveAsByTemplate(string outputPath, string templatePath, object data)
        {
            SaveAsByTemplate(outputPath, templatePath, data, null);
        }

        public static void SaveAsByTemplate(string outputPath, string templatePath, object data, SlideRenderOptions options)
        {
            if (string.IsNullOrEmpty(outputPath)) throw new ArgumentNullException("outputPath");
            if (string.IsNullOrEmpty(templatePath)) throw new ArgumentNullException("templatePath");

            var bytes = File.ReadAllBytes(templatePath);
            var result = Render(bytes, data, options);
            File.WriteAllBytes(outputPath, result);
        }

        private static void Repeat(PresentationPart presentationPart, SlidePart templatePart,
            ValueResolver resolver, SlideRenderOptions options)
        {
            var raw = resolver.Resolve(options.RepeatKey);
            var list = raw as IEnumerable;
            var nextSlideId = SlideCloner.MaxSlideId(presentationPart) + 1;

            // 复制页要紧跟在模板页后面，删掉模板页后就落在原位。
            var anchor = FindSlideId(presentationPart, templatePart);

            if (list != null)
            {
                foreach (var item in list)
                {
                    var clone = SlideCloner.Clone(presentationPart, templatePart, ref nextSlideId, anchor);
                    var cloneId = FindSlideId(presentationPart, clone);
                    if (cloneId != null) anchor = cloneId;

                    FillSlide(clone, resolver.With(options.ItemKey, item));
                }
            }

            if (options.RemoveTemplateSlide) RemoveSlide(presentationPart, templatePart);
        }

        private static void Paginate(PresentationPart presentationPart, SlidePart templatePart,
            ValueResolver resolver, TablePagePlan plan)
        {
            var templateId = FindSlideId(presentationPart, templatePart);
            if (templateId == null) return;

            var anchor = templateId;
            var nextSlideId = SlideCloner.MaxSlideId(presentationPart) + 1;

            foreach (var chunk in plan.Chunks)
            {
                var clone = SlideCloner.Clone(presentationPart, templatePart, ref nextSlideId, anchor);
                var cloneId = FindSlideId(presentationPart, clone);
                if (cloneId != null) anchor = cloneId;

                FillSlide(clone, resolver.With(plan.ListKey, chunk));
            }

            RemoveSlide(presentationPart, templatePart);
        }

        private static SlideId FindSlideId(PresentationPart presentationPart, SlidePart slidePart)
        {
            var list = presentationPart.Presentation.SlideIdList;
            if (list == null) return null;

            var relationshipId = presentationPart.GetIdOfPart(slidePart);
            foreach (var slideId in list.Elements<SlideId>())
            {
                if (slideId.RelationshipId != null && slideId.RelationshipId.Value == relationshipId)
                    return slideId;
            }
            return null;
        }

        private static void RemoveSlide(PresentationPart presentationPart, SlidePart slidePart)
        {
            var relationshipId = presentationPart.GetIdOfPart(slidePart);
            var list = presentationPart.Presentation.SlideIdList;

            if (list != null)
            {
                foreach (var slideId in list.Elements<SlideId>().ToList())
                {
                    if (slideId.RelationshipId != null &&
                        slideId.RelationshipId.Value == relationshipId)
                    {
                        slideId.Remove();
                    }
                }
            }

            presentationPart.DeletePart(slidePart);
        }

        private static void FillSlide(SlidePart slidePart, ValueResolver resolver)
        {
            var slide = slidePart.Slide;
            if (slide == null) return;

            var links = new HyperlinkContext(slidePart);

            // 顺序很重要：先处理形状级链接/换图（形状会被替换掉），再处理表格（复制行），最后扫文本。
            HyperlinkFiller.Fill(slide, resolver, links);
            AttachmentFiller.Fill(slidePart, slide, resolver);
            PictureFiller.Fill(slidePart, slide, resolver);
            TableFiller.Fill(slide, resolver, links);

            foreach (var paragraph in slide.Descendants<A.Paragraph>())
            {
                TextFiller.Fill(paragraph, resolver, links);
            }
        }

        private static List<SlidePart> GetSlides(PresentationPart presentationPart)
        {
            var result = new List<SlidePart>();
            var list = presentationPart.Presentation.SlideIdList;

            if (list != null)
            {
                foreach (var slideId in list.Elements<SlideId>())
                {
                    if (slideId.RelationshipId == null) continue;
                    var part = presentationPart.GetPartById(slideId.RelationshipId.Value) as SlidePart;
                    if (part != null) result.Add(part);
                }
            }

            if (result.Count == 0)
            {
                result.AddRange(presentationPart.SlideParts);
            }

            return result;
        }
    }
}
