using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using Byx.PowerPointTools;

internal static class BlockTransformCheck {
    static void Check(bool ok,string message){if(!ok)throw new Exception(message);Console.WriteLine("PASS "+message);}
    static void Near(double actual,double expected,string message){Check(Math.Abs(actual-expected)<.2,message+" actual="+actual+" expected="+expected);}
    static double[] Point(object rootValue,int child) {
        dynamic root=rootValue,s=root.GroupItems.Item(child);
        return new[]{(double)s.Left+(double)s.Width/2,(double)s.Top+(double)s.Height/2};
    }
    static string Key(dynamic slide,dynamic shape){return (int)slide.SlideID+":"+(int)shape.Id;}
    static void Auto(PowerPointSession session){for(int i=0;i<3;i++){Application.DoEvents();session.CheckBlocksAutomatically();}}
    [STAThread]static void Main(string[] args) {
        if(Process.GetProcessesByName("POWERPNT").Length>0)throw new Exception("Close PowerPoint first.");
        Directory.CreateDirectory(args[0]);dynamic app=null,doc=null;
        using(var clipboard=new PowerPointSession.ClipboardSnapshot())try {
            Clipboard.SetText("block-transform-check");
            app=Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application"));doc=app.Presentations.Add(-1);
            dynamic slide=doc.Slides.Add(1,12);doc.Windows.Item(1).ViewType=9;
            var names=new List<object>();
            for(int n=0;n<4;n++){dynamic shape=slide.Shapes.AddShape(1,50+n*80,50,40,40);shape.Name="Member "+n;names.Add((string)shape.Name);}
            slide.Shapes.Range(names.ToArray()).Select(-1);
            var session=new PowerPointSession((object)app);string source=session.CreateBlock("Anchor check");
            dynamic original=session.LiveShape(source),copy=original.Duplicate().Item(1);copy.Left=380;copy.Top=190;
            dynamic second=doc.Slides.Add(2,12);doc.Windows.Item(1).View.GotoSlide(2);session.InsertBlockCopy(source);
            foreach(var entry in session.ReadBlocks())session.LiveShape(entry.Key).Tags.Delete("COREARC_BLOCK_PLACEMENT");
            session=new PowerPointSession((object)app); // existing, pre-anchor blocks
            // Establish all baselines through selection observation, without
            // opening the block pane or performing an initial manual sync.
            doc.Windows.Item(1).View.GotoSlide(1);original.Select(-1);session.ObserveBlockSelection();
            var targets=session.ReadBlocks().Where(x=>x.Key!=source).ToArray();
            dynamic scaled=session.LiveShape(targets.First(x=>x.SlideNumber==2).Key);
            var poseBefore=BlockPlacement.Read((object)scaled,null);
            scaled.LockAspectRatio=0;scaled.Width=(float)scaled.Width*.65f;scaled.Height=(float)scaled.Height*1.4f;scaled.Rotation=37;scaled.Left=150;scaled.Top=140;
            var poseAfter=BlockPlacement.Read((object)scaled,null);
            Console.WriteLine("Geometry before="+poseBefore.Geometry+" after="+poseAfter.Geometry+" content equal="+(poseBefore.Content==poseAfter.Content));
            var before=new Dictionary<int,double[][]>();
            foreach(var t in targets)before[t.SlideNumber]=Enumerable.Range(1,4).Select(i=>Point((object)session.LiveShape(t.Key),i)).ToArray();
            double oldSourceWidth=(double)original.Width;
            original.GroupItems.Item(4).Left=(float)original.GroupItems.Item(4).Left+80;
            Auto(session);
            Console.WriteLine("Auto status="+session.Notice);
            Check(session.ReadBlocks().All(x=>!session.BlockStatus(x.Id).Contains("서로 다른")),"instance scale/rotation does not create a content conflict");
            foreach(var t in session.ReadBlocks().Where(x=>x.Key!=source)) {
                dynamic group=session.LiveShape(t.Key);double a=t.SlideNumber==2?37*Math.PI/180:0,sx=t.SlideNumber==2?.65:1;
                for(int i=1;i<=4;i++){
                    var p=Point((object)group,i);double delta=i==4?80*sx:0;
                    Near(p[0],before[t.SlideNumber][i-1][0]+delta*Math.Cos(a),"member "+i+" X remains anchored on slide "+t.SlideNumber);
                    Near(p[1],before[t.SlideNumber][i-1][1]+delta*Math.Sin(a),"member "+i+" Y remains anchored on slide "+t.SlideNumber);
                }
                Near((double)group.Rotation,t.SlideNumber==2?37:0,"instance rotation retained");
                Near((double)group.Width,((double)original.Width)*sx,"new bounds grow with content without squeezing other members");
            }
            // Expand the opposite edge too. The origin must not drift after a sync.
            var stable=session.ReadBlocks().Where(x=>x.Key!=source).ToDictionary(x=>x.SlideNumber,x=>Point((object)session.LiveShape(x.Key),2));
            original.GroupItems.Item(1).Left=(float)original.GroupItems.Item(1).Left-45;Auto(session);
            foreach(var t in session.ReadBlocks().Where(x=>x.Key!=source)){
                var p=Point((object)session.LiveShape(t.Key),2);Near(p[0],stable[t.SlideNumber][0],"second edit keeps untouched member X");Near(p[1],stable[t.SlideNumber][1],"second edit keeps untouched member Y");
            }
            string file=Path.Combine(args[0],"block-transforms.pptx");doc.SaveAs(file,24);doc.Close();doc=null;
            doc=app.Presentations.Open(file,0,0,-1);session=new PowerPointSession((object)app);doc.Windows.Item(1).View.GotoSlide(1);
            source=session.ReadBlocks().First(x=>x.SlideNumber==1).Key;original=session.LiveShape(source);original.Select(-1);session.ObserveBlockSelection();
            var reopened=session.ReadBlocks().Where(x=>x.Key!=source).ToDictionary(x=>x.SlideNumber,x=>Point((object)session.LiveShape(x.Key),2));
            original.GroupItems.Item(4).Top=(float)original.GroupItems.Item(4).Top+35;Auto(session);
            foreach(var t in session.ReadBlocks().Where(x=>x.Key!=source)){
                var p=Point((object)session.LiveShape(t.Key),2);Near(p[0],reopened[t.SlideNumber][0],"reopened block retains origin X");Near(p[1],reopened[t.SlideNumber][1],"reopened block retains origin Y");
            }
            // Edit the scaled, rotated instance itself; synchronizing back must
            // retain the untouched members in the other instances as well.
            source=session.ReadBlocks().Single(x=>x.SlideNumber==2).Key;original=session.LiveShape(source);
            doc.Windows.Item(1).View.GotoSlide(2);original.Select(-1);session.ObserveBlockSelection();
            var reverse=session.ReadBlocks().Where(x=>x.Key!=source).ToDictionary(x=>x.ShapeId,x=>Point((object)session.LiveShape(x.Key),2));
            var positions=reverse.Values.ToArray();original.GroupItems.Item(4).Left=(float)original.GroupItems.Item(4).Left+20;Auto(session);
            var afterReverse=session.ReadBlocks().Where(x=>x.Key!=source).Select(x=>Point((object)session.LiveShape(x.Key),2)).ToArray();
            foreach(var expected in positions)Check(afterReverse.Any(p=>Math.Abs(p[0]-expected[0])<.2 && Math.Abs(p[1]-expected[1])<.2),"editing a scaled rotated source leaves untouched members anchored");
            // A genuine independent edit still needs explicit conflict resolution.
            var target=session.ReadBlocks().First(x=>x.Key!=source);dynamic targetShape=session.LiveShape(target.Key);
            targetShape.GroupItems.Item(2).Fill.ForeColor.RGB=255;original.GroupItems.Item(3).Fill.ForeColor.RGB=65280;Auto(session);
            Check(session.BlockStatus(target.Id).Contains("서로 다른"),"independent content edits remain protected");
            Check((int)targetShape.GroupItems.Item(2).Fill.ForeColor.RGB==255,"conflicting target content is preserved");
            targetShape.Left=(float)targetShape.Left+15;original.GroupItems.Item(3).Fill.ForeColor.RGB=16711680;Auto(session);
            Check((int)targetShape.GroupItems.Item(2).Fill.ForeColor.RGB==255 && session.BlockStatus(target.Id).Contains("서로 다른"),"moving a conflicted copy does not adopt and erase its independent edit");
            Console.WriteLine("ALL BLOCK TRANSFORM CHECKS PASSED");
        }catch(Exception error){Console.WriteLine(error);Environment.ExitCode=1;}
        finally{try{if(doc!=null){doc.Saved=-1;doc.Close();}if(app!=null && (int)app.Presentations.Count==0)app.Quit();}catch{}}
    }
}
