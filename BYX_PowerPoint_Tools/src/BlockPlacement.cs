using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace Byx.PowerPointTools {
    // A block's origin and drawing units are independent of its changing bounds.
    // No extra PowerPoint shapes are inserted into the user's group.
    internal sealed class BlockPlacement {
        internal double X,Y,UnitWidth,UnitHeight,Rotation;
        internal int FlipH,FlipV;
        internal double Left,Top,Width,Height;
        internal string Geometry,Content;
        internal bool ContentDirty;
        private static readonly CultureInfo Inv=CultureInfo.InvariantCulture;
        internal static void Rotate(double x,double y,double angle,out double rx,out double ry) {
            double a=angle*Math.PI/180;rx=x*Math.Cos(a)-y*Math.Sin(a);ry=x*Math.Sin(a)+y*Math.Cos(a);
        }
        internal static BlockPlacement Read(object value,string saved) {
            dynamic shape=value;
            var p=new BlockPlacement{Left=(double)shape.Left,Top=(double)shape.Top,Width=(double)shape.Width,Height=(double)shape.Height,
                Rotation=(double)shape.Rotation,FlipH=(int)shape.HorizontalFlip,FlipV=(int)shape.VerticalFlip};
            if(p.Width<=0 || p.Height<=0)throw new InvalidOperationException("크기가 없는 블록은 반영할 수 없습니다.");
            // The initial origin is the center at creation/first observation, not
            // the center of the bounding box after every internal edit.
            p.X=p.Left+p.Width/2;p.Y=p.Top+p.Height/2;p.UnitWidth=p.Width;p.UnitHeight=p.Height;
            var parts=(saved??"").Split('|');double nx,ny,uw,uh;
            if(parts.Length==5 && parts[0]=="1" && double.TryParse(parts[1],NumberStyles.Float,Inv,out nx) &&
                double.TryParse(parts[2],NumberStyles.Float,Inv,out ny) && double.TryParse(parts[3],NumberStyles.Float,Inv,out uw) &&
                double.TryParse(parts[4],NumberStyles.Float,Inv,out uh) && uw>0 && uh>0 &&
                !double.IsNaN(nx+ny+uw+uh) && !double.IsInfinity(nx+ny+uw+uh)) {
                double dx,dy;Rotate(nx*p.Width,ny*p.Height,p.Rotation,out dx,out dy);
                p.X+=dx;p.Y+=dy;p.UnitWidth=uw*p.Width;p.UnitHeight=uh*p.Height;
            }
            var geometry=new StringBuilder();var content=new StringBuilder();
            Describe(value,p,geometry,content,true);p.Geometry=geometry.ToString();p.Content=content.ToString();return p;
        }
        private static string Number(double n){return Math.Round(n,4).ToString("0.####",Inv);}
        private static void Describe(object value,BlockPlacement root,StringBuilder geometry,StringBuilder content,bool top) {
            dynamic shape=value;int type=(int)shape.Type;
            geometry.Append('[').Append(type);content.Append('[').Append(type);
            if(!top) {
                // Office exposes child centers and angles in slide coordinates,
                // including the parent group's rotation. Undo that transform.
                double x,y;Rotate((double)shape.Left+(double)shape.Width/2-root.Left-root.Width/2,
                    (double)shape.Top+(double)shape.Height/2-root.Top-root.Height/2,-root.Rotation,out x,out y);
                if(root.FlipH==-1)x=-x;if(root.FlipV==-1)y=-y;
                double angle=((double)shape.Rotation-root.Rotation+720)%360;
                geometry.Append('|').Append(Number(x/root.Width)).Append('|').Append(Number(y/root.Height))
                    .Append('|').Append(Number((double)shape.Width/root.Width)).Append('|').Append(Number((double)shape.Height/root.Height)).Append('|').Append(Number(angle));
            }
            if(type==6){for(int i=1;i<=(int)shape.GroupItems.Count;i++)Describe((object)shape.GroupItems.Item(i),root,geometry,content,false);}
            else {
                // These distinguish content edits from an instance-only transform.
                // The rendered fingerprint still detects changes outside this list.
                try{if((int)shape.HasTextFrame!=0){string text=(string)shape.TextFrame.TextRange.Text;content.Append('|').Append(text.Length).Append(':').Append(text);
                    content.Append('|').Append(shape.TextFrame.TextRange.Font.Name).Append('|').Append(shape.TextFrame.TextRange.Font.Bold).Append('|').Append(shape.TextFrame.TextRange.Font.Italic).Append('|').Append(shape.TextFrame.TextRange.Font.Color.RGB);}}catch{}
                try{content.Append('|').Append(shape.Fill.Type).Append('|').Append(shape.Fill.Visible).Append('|').Append(shape.Fill.ForeColor.RGB).Append('|').Append(shape.Fill.BackColor.RGB).Append('|').Append(shape.Fill.Transparency);}catch{}
                try{content.Append('|').Append(shape.Line.Visible).Append('|').Append(shape.Line.ForeColor.RGB).Append('|').Append(shape.Line.DashStyle);}catch{}
                if(type==19)for(int r=1;r<=(int)shape.Table.Rows.Count;r++)for(int c=1;c<=(int)shape.Table.Columns.Count;c++){
                    string text=(string)shape.Table.Cell(r,c).Shape.TextFrame.TextRange.Text;content.Append('|').Append(text.Length).Append(':').Append(text);
                }
                if(type==13 || type==11)try{content.Append('|').Append(shape.Tags.Item(ImageSource.HashTag)).Append('|').Append(shape.PictureFormat.CropLeft).Append('|').Append(shape.PictureFormat.CropRight).Append('|').Append(shape.PictureFormat.CropTop).Append('|').Append(shape.PictureFormat.CropBottom);}catch{}
            }
            geometry.Append(']');content.Append(']');
        }
        internal bool PoseChanged(BlockPlacement current) {
            return Math.Abs(Left-current.Left)>.05 || Math.Abs(Top-current.Top)>.05 || Math.Abs(Width-current.Width)>.05 || Math.Abs(Height-current.Height)>.05 ||
                Math.Abs(Rotation-current.Rotation)>.01 || FlipH!=current.FlipH || FlipV!=current.FlipV;
        }
        internal string Serialize() {
            double dx,dy;Rotate(X-Left-Width/2,Y-Top-Height/2,-Rotation,out dx,out dy);
            return "1|"+(dx/Width).ToString("R",Inv)+"|"+(dy/Height).ToString("R",Inv)+"|"+(UnitWidth/Width).ToString("R",Inv)+"|"+(UnitHeight/Height).ToString("R",Inv);
        }
        internal void KeepAnchor(BlockPlacement previous) {
            X=previous.X;Y=previous.Y;UnitWidth=previous.UnitWidth;UnitHeight=previous.UnitHeight;
        }
        internal void FollowTransform(BlockPlacement previous) {
            double dx,dy;Rotate(previous.X-previous.Left-previous.Width/2,previous.Y-previous.Top-previous.Height/2,-previous.Rotation,out dx,out dy);
            dx*=Width/previous.Width;dy*=Height/previous.Height;
            if(FlipH!=previous.FlipH)dx=-dx;if(FlipV!=previous.FlipV)dy=-dy;
            double rx,ry;Rotate(dx,dy,Rotation,out rx,out ry);X=Left+Width/2+rx;Y=Top+Height/2+ry;
            UnitWidth=previous.UnitWidth*Width/previous.Width;UnitHeight=previous.UnitHeight*Height/previous.Height;
        }
        internal void Apply(object value,BlockPlacement source) {
            dynamic copy=value;
            double width=source.Width*UnitWidth/source.UnitWidth,height=source.Height*UnitHeight/source.UnitHeight;
            double dx,dy;Rotate(source.X-source.Left-source.Width/2,source.Y-source.Top-source.Height/2,-source.Rotation,out dx,out dy);
            dx*=UnitWidth/source.UnitWidth;dy*=UnitHeight/source.UnitHeight;
            if(FlipH!=source.FlipH)dx=-dx;if(FlipV!=source.FlipV)dy=-dy;
            copy.LockAspectRatio=0;copy.Width=(float)width;copy.Height=(float)height;
            if((int)copy.HorizontalFlip!=FlipH)copy.Flip(0);if((int)copy.VerticalFlip!=FlipV)copy.Flip(1);
            if(Math.Abs((double)copy.Rotation-Rotation)>.01)copy.Rotation=(float)Rotation;
            double rx,ry;Rotate(dx,dy,Rotation,out rx,out ry);
            double left=X-rx-width/2,top=Y-ry-height/2;
            if((int)copy.Type==19) {
                // Native tables enforce a minimum row height after text reflow.
                // Keep the instance's top-left; let additional rows grow down
                // instead of flattening the cells or squeezing their contents.
                height=Math.Max(height,(double)copy.Height);left=Left;top=Top;
            }
            copy.Left=(float)left;copy.Top=(float)top;
            if(Math.Abs((double)copy.Width-width)>.15 || Math.Abs((double)copy.Height-height)>.15 ||
                Math.Abs((double)copy.Left-left)>.15 || Math.Abs((double)copy.Top-top)>.15 ||
                Math.Abs((double)copy.Rotation-Rotation)>.05 || (int)copy.HorizontalFlip!=FlipH || (int)copy.VerticalFlip!=FlipV)
                throw new InvalidOperationException("블록의 기준점·배율·회전을 유지할 수 없어 반영을 중단했습니다.");
        }
    }
    internal sealed partial class PowerPointSession {
        private const string BlockPlacementTag="COREARC_BLOCK_PLACEMENT";
        private readonly Dictionary<string,BlockPlacement> blockPlacements=new Dictionary<string,BlockPlacement>();
        private BlockPlacement ObserveBlockPlacement(string key,bool adoptTransform) {
            dynamic shape=LiveShape(key);var current=BlockPlacement.Read((object)shape,ReadTag((object)shape,BlockPlacementTag));BlockPlacement previous;
            if(blockPlacements.TryGetValue(key,out previous)) {
                bool sameGeometry=current.Geometry==previous.Geometry;
                current.ContentDirty=previous.ContentDirty || !sameGeometry || current.Content!=previous.Content;
                if(sameGeometry && (current.Content==previous.Content || !previous.PoseChanged(current)))current.FollowTransform(previous);else current.KeepAnchor(previous);
                // Moving/scaling/rotating an entire instance is not an independent
                // content edit and must not block another instance's content update.
                if(adoptTransform && !current.ContentDirty && sameGeometry && current.Content==previous.Content && previous.PoseChanged(current))blockSessionHashes[key]=BlockHash(key);
            }
            blockPlacements[key]=current;return current;
        }
        private void StoreBlockPlacement(string key,BlockPlacement anchor) {
            dynamic shape=LiveShape(key);var current=BlockPlacement.Read((object)shape,null);current.KeepAnchor(anchor);
            shape.Tags.Add(BlockPlacementTag,current.Serialize());blockPlacements[key]=current;
        }
    }
}
