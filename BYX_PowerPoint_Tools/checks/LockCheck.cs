using System;
using System.Collections;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Byx.PowerPointTools;

internal static class LockCheck
{
    static void Check(bool value, string message) { if (!value) throw new Exception(message); Console.WriteLine("PASS " + message); }
    [STAThread]
    static void Main(string[] args)
    {
        Application.SetUnhandledExceptionMode(UnhandledExceptionMode.ThrowException);
        if (Process.GetProcessesByName("POWERPNT").Length != 0) throw new Exception("Close PowerPoint before lock regression checks.");
        string root = args[0], output = args[1]; Directory.CreateDirectory(output);
        string file = Path.Combine(output,"legacy-locked.pptx"); File.Copy(Path.Combine(root,"checks","Fixture.pptx"),file);
        using (var package = new PresentationPackage(file,true)) {
            foreach (var entry in package.Items.Where(x=>x.SlideNumber==1).ToList()) package.SetLock(entry.Key,true);
            package.Save();
        }
        dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application"));
        dynamic doc = null, addin = null;
        bool connected = false;
        try {
            addin = app.COMAddIns.Item("BYX.PowerPointTools"); connected = (bool)addin.Connect; addin.Connect = false;
            doc = app.Presentations.Open(file,0,0,-1);
            dynamic shapes = doc.Slides.Item(1).Shapes;
            for(int i=1;i<=(int)shapes.Count;i++) {
                try { dynamic shape = shapes.Item(i); Console.WriteLine("INDEX " + i + " => " + shape.Name); }
                catch(Exception error) { Console.WriteLine("INDEX " + i + " => " + error.GetType().Name + ": " + error.Message); }
            }
            try { foreach(dynamic shape in (IEnumerable)shapes) Console.WriteLine("ENUM => " + shape.Name); }
            catch(Exception error) { Console.WriteLine("ENUM => " + error.GetType().Name + ": " + error.Message); }
            var session = new PowerPointSession((object)app);
            var entries = session.LiveEntries(true);
            Check(entries.Count(x=>x.Locked)==2,"legacy locks remain discoverable");
            Check(entries.Count(x=>x.Picture)==2,"unlocked pictures remain discoverable");
            byte[] before = File.ReadAllBytes(file);
            doc.Slides.Item(1).Shapes.AddTextbox(1,20,400,100,30).TextFrame.TextRange.Text="unsaved edit";
            entries = session.LiveEntries(true);
            Check(entries.Count(x=>x.Locked)==2 && (int)doc.Saved==0,"snapshot discovers locks without saving unsaved work");
            Check(before.SequenceEqual(File.ReadAllBytes(file)),"snapshot leaves source file unchanged");
            doc.Save();
            using(var form = new Form { Width=470, Height=720 })
            using(var pane = new ToolPane(new SymbolLibrary(Path.Combine(output,"library")))) {
                pane.Dock=DockStyle.Fill; form.Controls.Add(pane); pane.Bind(session,file); form.Show(); Application.DoEvents();
                Check(pane.CurrentEntries.Count(x=>x.Locked)==2,"panel opens with legacy locked objects");
                form.Close();
            }
            // Explicit test consent; only this generated fixture is saved and reopened.
            var oldDoc = (object)doc;
            session.Unlock(entries.Where(x=>x.Locked).ToList(),false);
            doc = app.ActivePresentation; Marshal.ReleaseComObject(oldDoc);
            Check(!session.LiveEntries(true).Any(x=>x.Locked),"legacy unlock completes without accessing blocked COM shapes");
            dynamic unlocked = doc.Slides.Item(1).Shapes.Item(1);
            unlocked.Select(-1);
            Check(session.HasShapeSelection(),"formerly locked object is selectable");
            float left=(float)unlocked.Left; unlocked.Left=left+10;
            Check(Math.Abs((float)unlocked.Left-left-10)<.1,"formerly locked object is movable");
            session.LockSelection();
            var fast = session.LiveEntries(true).Where(x=>x.Locked).ToList();
            Check(fast.Count==1 && !fast[0].PackageLocked,"subsequent lock uses fast live tag");
            float lockedLeft=(float)unlocked.Left,lockedTop=(float)unlocked.Top,lockedWidth=(float)unlocked.Width;
            unlocked.Left=lockedLeft+100;unlocked.Top=lockedTop+40;unlocked.Width=lockedWidth+50;
            app.ActiveWindow.Selection.Unselect();session.GuardSelection();
            Check(Math.Abs((float)unlocked.Left-lockedLeft)<.1 && Math.Abs((float)unlocked.Top-lockedTop)<.1 && Math.Abs((float)unlocked.Width-lockedWidth)<.1,"fast drag or resize is restored even after selection clears");
            dynamic freeA=doc.Slides.Item(1).Shapes.AddShape(1,200,250,60,40);
            dynamic freeB=doc.Slides.Item(1).Shapes.AddShape(1,280,250,60,40);
            unlocked.Select(-1);freeA.Select(0);freeB.Select(0);session.GuardSelection();
            dynamic remaining=app.ActiveWindow.Selection.ShapeRange;
            Check((int)remaining.Count==2,"mixed selection retains both unlocked objects");
            var selectedIds=new[]{(int)remaining.Item(1).Id,(int)remaining.Item(2).Id};
            Check(selectedIds.Contains((int)freeA.Id) && selectedIds.Contains((int)freeB.Id) && !selectedIds.Contains((int)unlocked.Id),"mixed selection removes only locked object");
            using(var thumb=session.Thumbnail(fast[0]))Check(thumb.Width==96 && thumb.Height==64,"fast locked shape thumbnail is available");
            unlocked.Select(-1);session.GuardSelection();Check(!session.HasShapeSelection(),"all locked selection is still cleared");
            session.Unlock(fast);
            unlocked.Select(-1); Check(session.HasShapeSelection(),"fast unlock works after legacy repair");
            try { unlocked.Locked=-1;Console.WriteLine("NATIVE LOCK PROPERTY: "+unlocked.Locked);unlocked.Locked=0; }
            catch(Exception error) {Console.WriteLine("NATIVE LOCK UNAVAILABLE: "+error.Message);}
            Console.WriteLine("ALL LOCK CHECKS PASSED");
        } catch(Exception error) { Console.WriteLine(error); Environment.ExitCode=1; }
        finally {
            if(doc!=null) { doc.Saved=-1; doc.Close(); Marshal.ReleaseComObject((object)doc); }
            if(addin!=null) { addin.Connect=connected; Marshal.ReleaseComObject((object)addin); }
            if((int)app.Presentations.Count==0) app.Quit();
            Marshal.ReleaseComObject((object)app);
        }
    }
}
