using System;
using System.Drawing;
using System.Diagnostics;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Byx.PowerPointTools;

internal static class BatchImageCheck
{
    static void Assert(bool value, string message) { if (!value) throw new Exception(message); Console.WriteLine("PASS " + message); }
    static void Call(object instance, string method, params object[] args) { instance.GetType().GetMethod(method, BindingFlags.Instance | BindingFlags.NonPublic).Invoke(instance, args); }
    [STAThread] static void Main(string[] args)
    {
        try { Run(args); } catch(Exception error) {Console.WriteLine("FAIL "+error.Message);Environment.ExitCode=1;}
    }
    static void Run(string[] args)
    {
        string output = Path.GetFullPath(args[0]); Directory.CreateDirectory(output);
        string first = Path.Combine(output, "xplan-1.png"), second = Path.Combine(output, "xplan_2.png");
        foreach (var file in new[] { first, second }) using (var image = new Bitmap(100, 50)) { using (var g = Graphics.FromImage(image)) g.Clear(file == first ? Color.Blue : Color.Red); image.Save(file); }
        if (args.Length > 1 && args[1] == "--powerpoint") {
            try { CheckPowerPoint(output, first, second); }
            catch (Exception error) { Console.WriteLine("FAIL " + error.GetType().Name + ": " + error.Message); Environment.ExitCode = 1; }
            return;
        }
        var one = new ShapeEntry { Name = "xplan_1", SlideNumber = 1, SlideId = 256, ShapeId = 1, Picture = true, EditablePicture = true };
        var two = new ShapeEntry { Name = "xplan-2", SlideNumber = 2, SlideId = 257, ShapeId = 2, Picture = true, EditablePicture = true };
        Assert(ImageMatching.Find(one, new[] { second, first }, output) == first, "separator-insensitive name matching");
        Assert(ImageMatching.Find(one, new[] { first, Path.Combine(output, "xplan_1.jpg") }, output) == null, "ambiguous names stay unmatched");
        Assert(ImageMatching.Find(one, new[] { second }, output) == null, "unrelated files stay unmatched");
        var order = new[] { "xplan-10", "xplan_2", "xplan_1" }.OrderBy(ImageMatching.OrderKey, StringComparer.Ordinal).ToArray();
        Assert(order[1] == "xplan_2", "natural numeric order");
        using (var dialog = new BatchImageDialog(new[] { one, two }, e => new Bitmap(96, 64), output)) {
            dialog.Show(); Application.DoEvents();
            Assert(dialog.Matches.Count == 0, "initially unmatched");
            var dropGrid=(DataGridView)typeof(BatchImageDialog).GetField("grid",BindingFlags.Instance|BindingFlags.NonPublic).GetValue(dialog);
            var external=new DataObject(DataFormats.FileDrop,new[]{second,first,first});
            var position=dropGrid.PointToScreen(new Point(80,60));
            var drag=new DragEventArgs(external,0,position.X,position.Y,DragDropEffects.Copy,DragDropEffects.None);
            typeof(Control).GetMethod("OnDragEnter",BindingFlags.Instance|BindingFlags.NonPublic).Invoke(dropGrid,new object[]{drag});
            Assert(drag.Effect==DragDropEffects.Copy,"external files accepted on drag enter");
            drag=new DragEventArgs(external,0,position.X,position.Y,DragDropEffects.Copy,DragDropEffects.None);
            typeof(Control).GetMethod("OnDragOver",BindingFlags.Instance|BindingFlags.NonPublic).Invoke(dropGrid,new object[]{drag});
            Assert(drag.Effect==DragDropEffects.Copy,"external files remain accepted while dragging over grid");
            typeof(Control).GetMethod("OnDragDrop",BindingFlags.Instance|BindingFlags.NonPublic).Invoke(dropGrid,new object[]{drag});Application.DoEvents();
            Assert(dialog.Matches.Count == 2 && dialog.Matches[0].File == first && dialog.Matches[1].File == second, "added files auto-match and deduplicate");
            Call(dialog, "SetFile", 0, second); Call(dialog, "AddFiles", (object)new[]{first});
            Assert(dialog.Matches[0].File == second, "adding files preserves manual mapping");
            Call(dialog,"AutoMatch");
            Assert(dialog.Matches[0].File==first,"explicit name matching updates assignments");
            Call(dialog,"MatchFileOrder");
            Assert(dialog.Matches[0].File==first,"first order click ascending");
            Call(dialog,"MatchFileOrder");
            Assert(dialog.Matches[0].File==second,"second order click descending");
            Call(dialog,"MoveMapping",0,1);
            Assert(dialog.Matches[0].File==first && dialog.Matches[0].Entry==one,"moving replacement keeps PPT targets fixed");
            string format=(string)typeof(BatchImageDialog).GetField("rowDragFormat",BindingFlags.Instance|BindingFlags.NonPublic).GetValue(dialog);
            var rowData=new DataObject();rowData.SetData(format,false,"0");position=dropGrid.PointToScreen(new Point(80,180));
            var rowDrag=new DragEventArgs(rowData,0,position.X,position.Y,DragDropEffects.Move,DragDropEffects.None);
            typeof(Control).GetMethod("OnDragOver",BindingFlags.Instance|BindingFlags.NonPublic).Invoke(dropGrid,new object[]{rowDrag});
            Assert(rowDrag.Effect==DragDropEffects.Move,"internal row drag uses independent string payload");
            typeof(Control).GetMethod("OnDragDrop",BindingFlags.Instance|BindingFlags.NonPublic).Invoke(dropGrid,new object[]{rowDrag});
            Assert(dialog.Matches[1].File==first,"internal drop moves file to target row");
            Call(dialog,"AutoMatch");
            var grid=(DataGridView)typeof(BatchImageDialog).GetField("grid",BindingFlags.Instance|BindingFlags.NonPublic).GetValue(dialog);
            grid.CurrentCell=grid.Rows[0].Cells[3];grid.BeginEdit(true);
            var combo=(ComboBox)grid.EditingControl;
            Assert(combo.GetItemText(combo.Items[1])==Path.GetFileName(second),"open dropdown displays filename without directory");
            grid.EndEdit();
            Call(dialog, "SetFile", 1, null);
            Assert(dialog.Matches.Count == 1, "skip excludes unmatched rows");
            using (var bitmap = new Bitmap(dialog.Width, dialog.Height)) { dialog.DrawToBitmap(bitmap, dialog.ClientRectangle); bitmap.Save(Path.Combine(output, "batch-dialog.png")); }
            dialog.Close();
        }
        using (var image = Image.FromFile(first)) Assert(image.Width == 100, "preview does not modify input");
    }
    static void CheckPowerPoint(string output, string first, string second)
    {
        if (Process.GetProcessesByName("POWERPNT").Length != 0) throw new InvalidOperationException("Close PowerPoint before integration checks.");
        Console.WriteLine("Starting PowerPoint integration check");
        dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application"));
        dynamic doc = null, addin = null; bool connected = false;
        try {
            addin = app.COMAddIns.Item("BYX.PowerPointTools"); connected = (bool)addin.Connect; addin.Connect = false;
            doc = app.Presentations.Add(-1);
            var keys = new List<string>();
            for (int i = 0; i < 3; i++) {
                dynamic slide = doc.Slides.Add(i + 1, 12);
                dynamic shape = slide.Shapes.AddPicture(first, 0, -1, 80, 60, 240, 120);
                keys.Add((int)slide.SlideID + ":" + (int)shape.Id);
            }
            string deck = Path.Combine(output, "batch.pptx"); doc.SaveAs(deck, 24);
            var session = new PowerPointSession((object)app);
            var before=session.LiveEntries(true);
            var untouchedEntry=before.First(x=>x.Key==keys[2]);
            using(session.BeginImageListUpdate())using(session.BeginImageBatch())foreach (string key in keys.Take(2)) {
                session.Connect(key, second, true, false);
                Console.WriteLine("Timing read="+session.LastImageReadMilliseconds+" verify="+session.LastImageVerificationMilliseconds+" total="+session.LastImageTotalMilliseconds+" ms");
            }
            Assert(object.ReferenceEquals(untouchedEntry,session.LiveEntries(false).First(x=>x.Key==keys[2])),"unchanged slide cache retained after replacement");
            foreach (string key in keys.Take(2)) {
                dynamic shape = session.LiveShape(session.CurrentImageKey(key));
                Assert((string)shape.Name == "xplan_2", "replacement name follows file across slides");
                Assert(Math.Abs((double)shape.Left - 80) < .1 && Math.Abs((double)shape.Width - 240) < .1, "batch preserves frame");
                string reference = (string)shape.Tags.Item(ImageSource.SourceTag);
                Assert(string.Equals(ImageSource.Resolve(deck, reference), second, StringComparison.OrdinalIgnoreCase), "replacement establishes source link");
            }
            dynamic untouched = session.LiveShape(keys[2]);
            Assert((string)untouched.Tags.Item(ImageSource.SourceTag) == "", "unmatched image remains unmanaged");
            doc.Save();
        } finally {
            if (doc != null) { doc.Saved = -1; doc.Close(); Marshal.ReleaseComObject((object)doc); }
            if (addin != null) { addin.Connect = connected; Marshal.ReleaseComObject((object)addin); }
            if ((int)app.Presentations.Count == 0) app.Quit(); Marshal.ReleaseComObject((object)app);
        }
    }
}
