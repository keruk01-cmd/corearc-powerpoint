using System;

namespace Byx.PowerPointTools
{
    internal sealed class PicturePlacement
    {
        internal float Width, Height, OffsetX, OffsetY;

        internal static PicturePlacement Fill(float frameWidth, float frameHeight, float pictureWidth,
            float pictureHeight, float offsetX, float offsetY, double ratio)
        {
            if (frameWidth <= 0 || frameHeight <= 0 || pictureWidth <= 0 || pictureHeight <= 0 ||
                ratio <= 0 || double.IsNaN(ratio) || double.IsInfinity(ratio))
                throw new InvalidOperationException("그림 크기 또는 비율을 읽을 수 없습니다.");
            double zoom = Math.Max(1, Math.Min(pictureWidth / frameWidth, pictureHeight / frameHeight));
            float width = (float)(Math.Max(frameWidth, frameHeight * ratio) * zoom);
            float height = (float)(width / ratio);
            return new PicturePlacement {
                Width = width, Height = height,
                OffsetX = Math.Max(-(width - frameWidth) / 2, Math.Min((width - frameWidth) / 2, offsetX * width / pictureWidth)),
                OffsetY = Math.Max(-(height - frameHeight) / 2, Math.Min((height - frameHeight) / 2, offsetY * height / pictureHeight))
            };
        }
    }
}
