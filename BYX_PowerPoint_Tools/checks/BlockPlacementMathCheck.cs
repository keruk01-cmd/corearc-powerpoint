using System;
using Byx.PowerPointTools;

public sealed class PlacementFixture {
    public double Left,Top,Width,Height,Rotation;
    public int LockAspectRatio,HorizontalFlip,VerticalFlip;
    public int Type=6;
    public void Flip(int direction){if(direction==0)HorizontalFlip=HorizontalFlip==0?-1:0;else VerticalFlip=VerticalFlip==0?-1:0;}
}
internal static class BlockPlacementMathCheck {
    static void Near(double actual,double expected,string message){if(Math.Abs(actual-expected)>.001)throw new Exception(message+": "+actual+" != "+expected);Console.WriteLine("PASS "+message);}
    static void Main() {
        // The leftmost member moved 60 pt left. The three other members must
        // keep their original positions; the group bounds are allowed to grow.
        var source=new BlockPlacement{Left=40,Top=50,Width=260,Height=100,X=200,Y=100,UnitWidth=200,UnitHeight=100};
        var target=new BlockPlacement{Left=500,Top=275,Width=400,Height=50,X=700,Y=300,UnitWidth=400,UnitHeight=50};
        var copy=new PlacementFixture();target.Apply(copy,source);
        Near(copy.Width,520,"new bounds grow at target scale");Near(copy.Height,50,"independent vertical scale retained");
        Near(copy.Left,380,"bounds expand to the left of fixed origin");Near(copy.Top,275,"vertical position retained");
        Near(copy.Left+(100-source.Left)*2,500,"unchanged member does not shift when another member moves");
        target.Rotation=90;target.Apply(copy,source);
        Near(copy.Left,440,"rotated bounds X");Near(copy.Top,215,"rotated bounds Y");Near(copy.Rotation,90,"rotation retained");
        target.FlipH=-1;target.Apply(copy,source);
        Near(copy.Left,440,"mirrored rotated bounds X");Near(copy.Top,335,"mirrored rotated bounds Y");Near(copy.HorizontalFlip,-1,"horizontal mirror retained");
        var prior=new BlockPlacement{Left=40,Top=50,Width=260,Height=100,X=200,Y=100,UnitWidth=200,UnitHeight=100};
        var moved=new BlockPlacement{Left=300,Top=400,Width=520,Height=50,Rotation=90};moved.FollowTransform(prior);
        Near(moved.X,560,"origin follows whole-instance rotation X");Near(moved.Y,485,"origin follows whole-instance rotation Y");
        Near(moved.UnitWidth,400,"whole-instance horizontal scaling updates drawing units");Near(moved.UnitHeight,50,"whole-instance vertical scaling updates drawing units");
        var enlarged=new BlockPlacement{Left=0,Top=0,Width=800,Height=200};enlarged.KeepAnchor(moved);
        Near(enlarged.X,560,"internal edits retain origin X");Near(enlarged.Y,485,"internal edits retain origin Y");Near(enlarged.UnitWidth,400,"internal edits do not redefine drawing scale");
        Console.WriteLine("ALL BLOCK PLACEMENT MATH CHECKS PASSED");
    }
}
