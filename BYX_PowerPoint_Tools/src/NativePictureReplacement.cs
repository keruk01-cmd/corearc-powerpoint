namespace Byx.PowerPointTools {
    internal sealed partial class PowerPointSession {
        // Frame data is shared by the offline group-image preparation path.
        private sealed class PictureFrame {
            internal float Left,Top,Width,Height,PictureWidth,PictureHeight,OffsetX,OffsetY,Rotation;
            internal int FlipH,FlipV;
            internal PictureFrame(object value) {
                dynamic shape=value,crop=shape.PictureFormat.Crop;
                Left=(float)shape.Left;Top=(float)shape.Top;Width=(float)shape.Width;Height=(float)shape.Height;
                PictureWidth=(float)crop.PictureWidth;PictureHeight=(float)crop.PictureHeight;
                OffsetX=(float)crop.PictureOffsetX;OffsetY=(float)crop.PictureOffsetY;Rotation=(float)shape.Rotation;
                FlipH=(int)shape.HorizontalFlip;FlipV=(int)shape.VerticalFlip;
            }
        }
    }
}