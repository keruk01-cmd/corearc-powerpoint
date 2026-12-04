using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Byx.PowerPointTools;

internal static class BlockCheck {
    static void Check(bool ok,string message){if(!ok)throw new Exception(message);Console.WriteLine("PASS "+message);}
    static string TextOf(object value){dynamic group=value;return (string)group.GroupItems.Item(2).TextFrame.TextRange.Text;}
    static bool ClipboardRestored() {
        var clock=Stopwatch.StartNew();
        do {if(Clipboard.GetText()=="block-regression-clipboard")return true;Application.DoEvents();System.Threading.Thread.Sleep(20);}while(clock.ElapsedMilliseconds<1500);
        return false;
    }
    [STAThread] static void Main(string[] args) {
        if(Process.GetProcessesByName("POWERPNT").Length>0){Console.WriteLine("BLOCKED: Close PowerPoint before block regression checks.");Environment.ExitCode=2;return;}
        Directory.CreateDirectory(args[1]);var priorClipboard=new PowerPointSession.ClipboardSnapshot();
        dynamic app=Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application")),doc=null,addin=null;
        bool connected=false;
        try {
            try{addin=app.COMAddIns.Item("BYX.PowerPointTools");connected=(bool)addin.Connect;addin.Connect=false;}catch{}
            doc=app.Presentations.Add(-1);dynamic first=doc.Slides.Add(1,12),second=doc.Slides.Add(2,12);
            doc.Windows.Item(1).Activate();doc.Windows.Item(1).ViewType=9;doc.Windows.Item(1).View.GotoSlide(1);
            dynamic box=first.Shapes.AddShape(1,50,50,160,80),label=first.Shapes.AddTextbox(1,65,65,120,40);
            label.TextFrame.TextRange.Text="initial";
            first.Shapes.Range(new object[]{(string)box.Name,(string)label.Name}).Select(-1);
            var session=new PowerPointSession((object)app);string source=session.CreateBlock("Shared label");
            Check(session.BlockAuto,"new blocks synchronize by default using this session's baseline");
            Check(session.ReadBlocks().Count==1 && (int)session.LiveShape(source).Type==6,"block creation produces one native group");
            session.BlockAuto=true;
            var hash=typeof(PowerPointSession).GetMethod("BlockHash",BindingFlags.Instance|BindingFlags.NonPublic);
            Check((string)hash.Invoke(session,new object[]{source})==(string)hash.Invoke(session,new object[]{source}),"unchanged block render fingerprint is stable");
            dynamic copy=session.LiveShape(source).Duplicate().Item(1);copy.Left=300;copy.Top=180;
            string duplicate=(int)first.SlideID+":"+(int)copy.Id;
            Check(session.ReadBlocks(false).Count==2,"native duplication appears immediately in active-slide block list");
            Clipboard.SetText("block-regression-clipboard");
            session.LiveShape(source).GroupItems.Item(2).TextFrame.TextRange.Text="first edit";
            session.LiveShape(source).Select(-1);session.ObserveBlockSelection();
            for(int tick=0;tick<3;tick++){Application.DoEvents();session.CheckBlocksAutomatically();}
            Console.WriteLine("First automatic status="+session.Notice+" selection="+session.SelectedBlockKey()+" textSelection="+session.HasTextSelection());
            Check(session.ReadBlocks().All(x=>TextOf((object)session.LiveShape(x.Key))=="first edit"),"native duplicate syncs without first forcing a manual synchronization");
            app.ActiveWindow.Selection.Unselect();session.ObserveBlockSelection();session.CheckBlocksAutomatically();
            session.LiveShape(source).GroupItems.Item(2).TextFrame.TextRange.Text="unselected edit";
            session.CheckBlocksAutomatically();
            Check(session.ReadBlocks().All(x=>TextOf((object)session.LiveShape(x.Key))=="unselected edit"),"content changes propagate even when selection tracking missed the edited block");
            session.SynchronizeBlock(source,true);
            doc.Windows.Item(1).View.GotoSlide(2);Clipboard.SetText("block-regression-clipboard");
            Check(ClipboardRestored(),"clipboard fixture is ready before insertion");
            session.InsertBlockCopy(source);
            Check(ClipboardRestored(),"inserting linked block preserves clipboard");
            Check(session.ReadBlocks().Count==3,"same-slide duplication and cross-slide insertion retain connection");
            var target=session.ReadBlocks().First(x=>x.SlideNumber==2);dynamic targetShape=session.LiveShape(target.Key);
            targetShape.Left=210;targetShape.Top=120;
            session.SynchronizeBlock(source,true);
            target=session.ReadBlocks().First(x=>x.SlideNumber==2);targetShape=session.LiveShape(target.Key);
            float left=(float)targetShape.Left,top=(float)targetShape.Top,width=(float)targetShape.Width,height=(float)targetShape.Height;
            doc.Windows.Item(1).View.GotoSlide(1);session.LiveShape(source).Select(-1);session.ObserveBlockSelection();
            Console.WriteLine("Selected block="+session.SelectedBlockKey()+" shapeSelection="+session.HasShapeSelection()+" selected ID="+app.ActiveWindow.Selection.ShapeRange.Item(1).Id);
            session.LiveShape(source).GroupItems.Item(2).TextFrame.TextRange.Text="updated";
            Console.WriteLine("Before auto watch="+typeof(PowerPointSession).GetField("watchedBlock",BindingFlags.Instance|BindingFlags.NonPublic).GetValue(session)+" window="+PowerPointSession.WindowIdentity((object)app.ActiveWindow));
            for(int tick=0;tick<3;tick++)session.CheckBlocksAutomatically();
            Console.WriteLine("After auto watch="+typeof(PowerPointSession).GetField("watchedBlock",BindingFlags.Instance|BindingFlags.NonPublic).GetValue(session)+" window="+PowerPointSession.WindowIdentity((object)app.ActiveWindow));
            Check(session.ReadBlocks().All(x=>TextOf((object)session.LiveShape(x.Key))=="updated"),"one edited instance updates all linked instances automatically");
            target=session.ReadBlocks().First(x=>x.SlideNumber==2);targetShape=session.LiveShape(target.Key);
            Check(Math.Abs((float)targetShape.Left-left)<.1 && Math.Abs((float)targetShape.Top-top)<.1 && Math.Abs((float)targetShape.Width-width)<.1 && Math.Abs((float)targetShape.Height-height)<.1,"sync preserves instance position and dimensions");
            Check(ClipboardRestored(),"automatic sync preserves clipboard");
            session.LiveShape(source).GroupItems.Item(2).TextFrame.TextRange.Text="source edit";
            targetShape.GroupItems.Item(2).TextFrame.TextRange.Text="independent edit";
            Console.WriteLine("Watch="+typeof(PowerPointSession).GetField("watchedBlock",BindingFlags.Instance|BindingFlags.NonPublic).GetValue(session)+" source="+source+" textSelection="+session.HasTextSelection());
            Console.WriteLine("Source changed="+((string)hash.Invoke(session,new object[]{source})!=session.ReadBlocks().First(x=>x.Key==source).Hash));
            for(int tick=0;tick<3;tick++)session.CheckBlocksAutomatically();
            Console.WriteLine("Conflict target="+TextOf((object)targetShape)+" status="+session.BlockStatus(target.Id)+" notice="+session.Notice);
            Check(TextOf((object)targetShape)=="independent edit" && session.BlockStatus(target.Id).Contains("서로 다른"),"conflicting edits are not overwritten automatically");
            session.SynchronizeBlock(source,true);
            Check(session.ReadBlocks().All(x=>TextOf((object)session.LiveShape(x.Key))=="source edit"),"explicit source resolves conflict");
            target=session.ReadBlocks().First(x=>x.SlideNumber==2);session.DetachBlock(target.Key);
            Check(session.ReadBlocks().Count==2 && (int)session.LiveShape(target.Key).Type==6,"detach leaves an ordinary editable group");
            string file=Path.Combine(args[1],"blocks.pptx");doc.SaveAs(file,24);doc.Close();Marshal.ReleaseComObject((object)doc);doc=null;
            doc=app.Presentations.Open(file,0,0,-1);
            doc.Slides.Item(1).Shapes.Item("Shared label").GroupItems.Item(2).TextFrame.TextRange.Text="collaborator content";
            Check(session.ReadBlocks().Count==2 && (int)doc.Slides.Item(2).Shapes.Item(1).Type==6,"saved blocks reopen as native groups with add-in disabled");
            doc.Windows.Item(1).View.GotoSlide(1);
            var returned=session.ReadBlocks().First();
            session.LiveShape(returned.Key).Select(-1);session.ObserveBlockSelection();
            session.CheckBlocksAutomatically();
            Check(session.ReadBlocks().Any(x=>TextOf((object)session.LiveShape(x.Key))=="source edit"),"first selection after reopening does not propagate pre-existing collaborator edits");
            doc.Windows.Item(1).View.GotoSlide(1);dynamic table=doc.Slides.Item(1).Shapes.AddTable(2,2,30,30,240,90);
            table.Table.Cell(1,1).Shape.TextFrame.TextRange.Text="table source";table.Select(-1);
            string tableKey=session.CreateBlock("Editable table");
            Check((int)session.LiveShape(tableKey).Type==19,"single table becomes block without flattening cells");
            doc.Windows.Item(1).View.GotoSlide(2);session.InsertBlockCopy(tableKey);
            session.LiveShape(tableKey).Table.Cell(1,1).Shape.TextFrame.TextRange.Text="table changed";
            session.SynchronizeBlock(tableKey,true);
            Check(session.ReadBlocks().Where(x=>x.Name=="Editable table").All(x=>(string)session.LiveShape(x.Key).Table.Cell(1,1).Shape.TextFrame.TextRange.Text=="table changed"),"table block sync preserves editable cells");
            doc.Windows.Item(1).View.GotoSlide(1);table=doc.Slides.Item(1).Shapes.AddTable(2,2,30,30,240,90);
            table.Table.Cell(1,1).Shape.TextFrame.TextRange.Text="grouped cells";dynamic caption=doc.Slides.Item(1).Shapes.AddTextbox(1,30,130,240,40);caption.TextFrame.TextRange.Text="caption";
            var originalFile=File.ReadAllBytes(file);var groupClock=Stopwatch.StartNew();
            table.Select(-1);caption.Select(0);string tableGroup=session.GroupSelection();dynamic editable=session.LiveShape(tableGroup);
            Console.WriteLine("Table grouping milliseconds="+groupClock.ElapsedMilliseconds);
            Check(File.ReadAllBytes(file).SequenceEqual(originalFile) && (int)doc.Saved==0,"table grouping does not save the original presentation");
            Check((int)editable.Type==6 && (int)editable.GroupItems.Count==2,"table and caption form native group");
            editable.Select(-1);session.UngroupSelection();
            Check((int)app.ActiveWindow.Selection.ShapeRange.Count==2,"ungroup table group selects its original editable members");
            tableGroup=session.GroupSelection();editable=session.LiveShape(tableGroup);
            dynamic groupedTable=null;for(int j=1;j<=(int)editable.GroupItems.Count;j++)if((int)editable.GroupItems.Item(j).Type==19)groupedTable=editable.GroupItems.Item(j);
            Check(groupedTable!=null,"group preserves real table object");groupedTable.Table.Cell(1,1).Shape.TextFrame.TextRange.Text="still editable";
            editable.Select(-1);string groupedBlock=session.CreateBlock("Grouped table");doc.Windows.Item(1).View.GotoSlide(2);session.InsertBlockCopy(groupedBlock);
            Check(session.ReadBlocks().Count(x=>x.Name=="Grouped table")==2,"editable table group can be linked block");
            groupedTable.Table.Cell(1,1).Shape.TextFrame.TextRange.Text="group sync";session.SynchronizeBlock(groupedBlock,true);
            foreach(var block in session.ReadBlocks().Where(x=>x.Name=="Grouped table")){
                dynamic grouped=session.LiveShape(block.Key);bool found=false;for(int j=1;j<=(int)grouped.GroupItems.Count;j++)if((int)grouped.GroupItems.Item(j).Type==19)found=(string)grouped.GroupItems.Item(j).Table.Cell(1,1).Shape.TextFrame.TextRange.Text=="group sync";
                Check(found,"grouped table remains editable and synchronizes");
            }
            doc.Windows.Item(1).View.GotoSlide(1);dynamic chart=doc.Slides.Item(1).Shapes.AddChart(51,300,30,240,160);chart.Select(-1);
            string chartBlock=session.CreateBlock("Chart block");Check((int)session.LiveShape(chartBlock).Type==3,"chart becomes block without rasterization");
            session.DetachBlock(chartBlock);dynamic chartCaption=doc.Slides.Item(1).Shapes.AddTextbox(1,300,200,200,40);chartCaption.TextFrame.TextRange.Text="chart caption";chart.Select(-1);chartCaption.Select(0);
            string chartGroup=session.GroupSelection();Check((int)session.LiveShape(chartGroup).Type==6,"chart and caption group natively");
            string finalFile=Path.Combine(args[1],"editable-groups.pptx");doc.SaveAs(finalFile,24);doc.Close();Marshal.ReleaseComObject((object)doc);doc=app.Presentations.Open(finalFile,0,0,-1);
            Check(session.ReadBlocks().Count(x=>x.Name=="Grouped table")==2,"editable table groups persist after save and reopen");
            Console.WriteLine("ALL BLOCK CHECKS PASSED");
        }catch(Exception error){Console.WriteLine(error);Environment.ExitCode=1;}
        finally {
            try{if(doc!=null){doc.Saved=-1;doc.Close();}if(addin!=null)addin.Connect=connected;if((int)app.Presentations.Count==0)app.Quit();}catch(Exception error){Console.WriteLine(error.Message);}
            if(doc!=null)Marshal.ReleaseComObject((object)doc);if(addin!=null)Marshal.ReleaseComObject((object)addin);Marshal.ReleaseComObject((object)app);
            priorClipboard.Dispose();
        }
    }
}
