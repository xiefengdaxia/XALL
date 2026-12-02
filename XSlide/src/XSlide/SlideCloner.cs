using System;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using A = DocumentFormat.OpenXml.Drawing;

namespace XAll.XSlide
{
    /// <summary>
    /// 复制幻灯片：拷贝 slide XML、版式关系、图片部件并重映射 r:embed。
    /// （Open XML SDK 没有内置的 slide clone。）
    /// </summary>
    internal static class SlideCloner
    {
        public static SlidePart Clone(PresentationPart presentationPart, SlidePart source, ref uint nextSlideId, SlideId insertAfter = null)
        {
            if (presentationPart == null) throw new ArgumentNullException("presentationPart");
            if (source == null || source.Slide == null) throw new ArgumentNullException("source");

            var newPart = presentationPart.AddNewPart<SlidePart>();
            newPart.Slide = (Slide)source.Slide.CloneNode(true);

            if (source.SlideLayoutPart != null)
            {
                newPart.AddPart(source.SlideLayoutPart);
            }

            foreach (var blip in newPart.Slide.Descendants<A.Blip>())
            {
                if (blip.Embed == null || string.IsNullOrEmpty(blip.Embed.Value)) continue;

                OpenXmlPart part = null;
                try
                {
                    part = source.GetPartById(blip.Embed.Value);
                }
                catch (ArgumentOutOfRangeException)
                {
                    continue;
                }

                var image = part as ImagePart;
                if (image == null) continue;

                var newImage = newPart.AddImagePart(image.ContentType);
                using (var stream = image.GetStream())
                {
                    newImage.FeedData(stream);
                }
                blip.Embed = newPart.GetIdOfPart(newImage);
            }

            var slideIdList = presentationPart.Presentation.SlideIdList;
            if (slideIdList == null)
            {
                slideIdList = new SlideIdList();
                presentationPart.Presentation.Append(slideIdList);
            }

            var created = new SlideId
            {
                Id = nextSlideId++,
                RelationshipId = presentationPart.GetIdOfPart(newPart)
            };
            slideIdList.Append(created);

            if (insertAfter != null)
            {
                slideIdList.RemoveChild(created);
                insertAfter.InsertAfterSelf(created);
            }

            return newPart;
        }

        public static uint MaxSlideId(PresentationPart presentationPart)
        {
            uint max = 255;
            if (presentationPart == null || presentationPart.Presentation == null) return max;

            var list = presentationPart.Presentation.SlideIdList;
            if (list == null) return max;

            foreach (var slideId in list.Elements<SlideId>())
            {
                if (slideId.Id != null && slideId.Id.Value > max) max = slideId.Id.Value;
            }
            return max;
        }
    }
}
