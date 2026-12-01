using System;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows.Forms;
using Byx.PowerPointTools;

internal static class ArtworkCheck
{
    static readonly BindingFlags Private=BindingFlags.Instance|BindingFlags.NonPublic;
    static void Check(bool value,string message) {if(!value)throw new Exception(message);Console.WriteLine("PASS "+message);}
    static void Save(Control control,string file) {using(var image=new Bitmap(control.Width,control.Height)){control.DrawToBitmap(image,new Rectangle(Point.Empty,control.Size));image.Save(file);}}
    [STAThread] static void Main(string[] args)
    {
        Directory.CreateDirectory(args[1]);
        var library=new SymbolLibrary(Path.Combine(args[0],"assets-v2"));
        var entries=library.Read().ToList();
        foreach(var kind in new[]{"badge","cover","icon"}) {
            var entry=entries.First(x=>x.Kind==kind);
            using(var image=LibraryArtwork.Preview(entry,Color.FromArgb(32,70,170),Color.White,"27",640,360))image.Save(Path.Combine(args[1],kind+".png"));
        }
        using(var pane=new ToolPane(library,new SymbolLibrary(Path.Combine(args[1],"templates")))) {
            pane.Size=new Size(445,680);pane.CreateControl();pane.ShowTab(2);
            typeof(ToolPane).GetMethod("ReloadLibrary",Private).Invoke(pane,null);
            Save(pane,Path.Combine(args[1],"library-pane.png"));
            typeof(ToolPane).GetMethod("LoadLibraryThumbnails",Private).Invoke(pane,null);
            Save(pane,Path.Combine(args[1],"library-loaded.png"));
            var thumbs=(ImageList)typeof(ToolPane).GetField("symbolThumbs",Private).GetValue(pane);
            Check(thumbs.Images.Count>0 && thumbs.Images.Count<=4,"icon list loads a bounded visible batch");
            var symbols=(ListView)typeof(ToolPane).GetField("symbols",Private).GetValue(pane);
            Check(symbols.Items.Count>500 && symbols.Items.Count<=750,"default list collapses duplicate icon concepts and identical files");
            Check(symbols.View==View.LargeIcon && symbols.GetItemRect(1).Left>symbols.GetItemRect(0).Left,"symbols form multiple grid columns");
            var category=(ComboBox)typeof(ToolPane).GetField("symbolCategory",Private).GetValue(pane);
            Check(category.Items.Cast<string>().All(x=>!x.Contains("Google") && !x.Contains("COREARC")),"category selector hides vendor names");
            category.SelectedItem="건축 프로그램·교육";
            for(int i=0;i<4;i++)typeof(ToolPane).GetMethod("LoadLibraryThumbnails",Private).Invoke(pane,null);
            Save(pane,Path.Combine(args[1],"education-grid.png"));
            category.SelectedItem="전체";
            var search=(TextBox)typeof(ToolPane).GetField("symbolSearch",Private).GetValue(pane);
            search.Text="표지";
            Check(symbols.Items.Count==3,"cover styles are not duplicated by color");
            symbols.Items[0].Selected=true;
            typeof(ToolPane).GetMethod("UpdatePreview",Private).Invoke(pane,null);
            Save(pane,Path.Combine(args[1],"cover-pane.png"));
        }
        using(var dialog=new FilterDialog(Path.Combine(args[0],"checks","Replacement.png")))Save(dialog,Path.Combine(args[1],"filter-dialog.png"));
        using(var picker=new RgbColorPicker()) {picker.Value=Color.FromArgb(12,45,200);Check(picker.Value.ToArgb()==Color.FromArgb(12,45,200).ToArgb(),"RGB controls preserve exact channel values");}
        using(var white=(Bitmap)LibraryArtwork.Preview(entries.First(x=>x.Kind=="icon"),Color.White,Color.White,"",96,96)) {
            bool light=false,dark=false;
            for(int y=0;y<96;y++)for(int x=0;x<96;x++){var p=white.GetPixel(x,y);light|=p.R>245 && p.G>245;dark|=p.R<220;}
            Check(light && dark,"white icon remains visible against checker background");
            white.Save(Path.Combine(args[1],"white-icon.png"));
        }
        var drop=new DataObject();drop.SetData(DataFormats.FileDrop,new[]{Path.Combine(args[0],"checks","Replacement.png")});
        Check(ToolPane.AcceptImageDrop(drop),"image list accepts source file drop");
        using(var dialog=new FilterDialog(new FilterInput {File=Path.Combine(args[0],"checks","Replacement.png"),ExistingFilter=true})) {
            var apply=(Button)typeof(FilterDialog).GetField("apply",Private).GetValue(dialog);
            Check(!apply.Enabled,"legacy filter cannot be silently reset by default Apply");
        }
        Console.WriteLine("ALL ARTWORK CHECKS PASSED");
    }
}
