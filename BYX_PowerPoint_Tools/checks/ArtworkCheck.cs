using System;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows.Forms;
using System.Xml.Linq;
using System.Runtime.InteropServices;
using Byx.PowerPointTools;

internal static class ArtworkCheck
{
    [UnmanagedFunctionPointer(CallingConvention.StdCall)]
    private delegate int GetNames(IntPtr dispatch,ref Guid iid,
        [MarshalAs(UnmanagedType.LPArray,ArraySubType=UnmanagedType.LPWStr)] string[] names,
        uint count,uint locale,[Out,MarshalAs(UnmanagedType.LPArray,SizeConst=1)] int[] ids);
    private static void CheckDispatch() {
        var addin=new AddIn();IntPtr dispatch=Marshal.GetIDispatchForObject(addin);
        try {
            IntPtr table=Marshal.ReadIntPtr(dispatch);
            var lookup=(GetNames)Marshal.GetDelegateForFunctionPointer(Marshal.ReadIntPtr(table,5*IntPtr.Size),typeof(GetNames));
            Guid empty=Guid.Empty;var ids=new int[1];
            Check(lookup(dispatch,ref empty,new[]{"ReplacePicture"},1,0,ids)==0 && ids[0]==108,"native Office IDispatch resolves ReplacePicture to 108");
        } finally {Marshal.Release(dispatch);GC.KeepAlive(addin);}
    }
    static readonly BindingFlags Private=BindingFlags.Instance|BindingFlags.NonPublic;
    static void Check(bool value,string message) {if(!value)throw new Exception(message);Console.WriteLine("PASS "+message);}
    static void Save(Control control,string file) {using(var image=new Bitmap(control.Width,control.Height)){control.DrawToBitmap(image,new Rectangle(Point.Empty,control.Size));image.Save(file);}}
    [STAThread] static void Main(string[] args)
    {
        Directory.CreateDirectory(args[1]);
        string planDeck=Path.Combine(args[1],"plan.pptx"),oldFolder=Path.Combine(args[1],"old"),newFolder=Path.Combine(args[1],"new");
        Directory.CreateDirectory(oldFolder);Directory.CreateDirectory(newFolder);
        var anchor=new ShapeEntry{SlideId=1,ShapeId=1,Picture=true,Source=ImageSource.Encode(planDeck,Path.Combine(oldFolder,"front_v1.png"),true)};
        var repeated=new ShapeEntry{SlideId=2,ShapeId=2,Picture=true,Source=anchor.Source};
        var sibling=new ShapeEntry{SlideId=1,ShapeId=3,Picture=true,Source=ImageSource.Encode(planDeck,Path.Combine(oldFolder,"side.png"),true)};
        var unrelated=new ShapeEntry{SlideId=1,ShapeId=4,Picture=true,Source=ImageSource.Encode(planDeck,Path.Combine(args[1],"unrelated","side.png"),true)};
        var plan=ImageFolderPlan.Build(planDeck,new[]{anchor,repeated,sibling,unrelated},anchor,Path.Combine(newFolder,"front_v2.png"),false);
        Check(plan.Count==2 && plan.Single(x=>x.Entry==repeated).NewFile==Path.Combine(newFolder,"front_v2.png") && plan.Single(x=>x.Entry==sibling).NewFile==Path.Combine(newFolder,"side.png"),"folder mapping follows exact names and repeated chosen source, excludes other folders");
        anchor.Hash="ABC";unrelated.Hash="ABC";sibling.Hash="DEF";
        var same=ImageFolderPlan.SameImage(planDeck,new[]{anchor,repeated,sibling,unrelated},anchor,Path.Combine(newFolder,"front_v2.png"),false);
        Check(same.Count==2 && same.Any(x=>x.Entry==repeated) && same.Any(x=>x.Entry==unrelated) && !same.Any(x=>x.Entry==sibling),"replacement includes same source and identical bytes but excludes different sibling images");
        File.WriteAllText(Path.Combine(newFolder,"elevation_v2.png"),"test");File.WriteAllText(Path.Combine(newFolder,"elevation-detail.png"),"test");
        Check(ImageFolderPlan.Suggestions(Path.Combine(newFolder,"elevation_v1.png")).SequenceEqual(new[]{"elevation_v2.png"}),"version-name suggestions stay separate from automatic mapping");
        CheckDispatch();
        var ribbon=System.Xml.Linq.XDocument.Parse(new AddIn().GetCustomUI("Microsoft.PowerPoint.Presentation"));
        foreach(var action in ribbon.Descendants().Attributes("onAction").Select(x=>x.Value).Distinct())
            Check(typeof(IRibbonActions).GetMethod(action)!=null,"Office dispatch exposes ribbon callback "+action);
        foreach(var callback in ribbon.Descendants().Attributes("getVisible").Select(x=>x.Value).Distinct())Check(typeof(IRibbonActions).GetMethod(callback)!=null,"lock menu visibility callback is COM exposed: "+callback);
        string swatchFile=Path.Combine(args[1],"test-swatches.txt");
        var colors=RgbColorPicker.DefaultSwatches();colors[2]=Color.FromArgb(17,83,149);
        RgbColorPicker.WriteSwatches(swatchFile,colors);
        Check(RgbColorPicker.ReadSwatches(swatchFile).Select(x=>x.ToArgb()).SequenceEqual(colors.Select(x=>x.ToArgb())),"custom palette survives save and reload");
        File.WriteAllText(swatchFile,"invalid");
        Check(RgbColorPicker.ReadSwatches(swatchFile).Length==8,"invalid palette falls back safely");
        var position=SymbolPositionDialog.Normalize(new Point(180,270),new Size(720,360));
        Check(position.X==.25f && position.Y==.75f,"slide preview click maps to proportional position");
        using(var slide=new Bitmap(960,540)) {
            using(var g=Graphics.FromImage(slide)){g.Clear(Color.White);g.FillRectangle(Brushes.LightSteelBlue,80,90,230,180);}
            using(var dialog=new SymbolPositionDialog(slide)) {
                dialog.Show();Application.DoEvents();Save(dialog,Path.Combine(args[1],"symbol-position.png"));dialog.Close();
            }
        }
        var uncropped=PicturePlacement.Fill(300,150,300,150,0,0,2);
        Check(uncropped.Width==300 && uncropped.Height==150 && uncropped.OffsetX==0 && uncropped.OffsetY==0,"same uncropped image retains geometry");
        var cropped=PicturePlacement.Fill(180,120,300,150,25,-10,2);
        Check(cropped.Width==300 && cropped.Height==150 && cropped.OffsetX==25 && cropped.OffsetY==-10,"same cropped image retains zoom and center");
        var portrait=PicturePlacement.Fill(300,150,300,150,0,0,.5);
        Check(portrait.Width==300 && portrait.Height==600,"portrait replacement fills landscape frame without stretching");
        var landscape=PicturePlacement.Fill(150,300,150,300,0,0,2);
        Check(landscape.Width==600 && landscape.Height==300,"landscape replacement fills portrait frame without stretching");
        var edge=PicturePlacement.Fill(180,120,300,150,500,-500,.5);
        Check(Math.Abs(edge.OffsetX)<=(edge.Width-180)/2 && Math.Abs(edge.OffsetY)<=(edge.Height-120)/2,"crop center is clamped to prevent empty margins");
        var library=new SymbolLibrary(Path.Combine(args[0],"assets-v2"));
        var entries=library.Read().ToList();
        foreach(var kind in new[]{"badge","cover","icon"}) {
            var entry=entries.First(x=>x.Kind==kind);
            using(var image=LibraryArtwork.Preview(entry,Color.FromArgb(32,70,170),Color.White,"27",640,360))image.Save(Path.Combine(args[1],kind+".png"));
        }
        using(var pane=new ToolPane(library,new SymbolLibrary(Path.Combine(args[1],"templates")))) {
            var images=(ListView)typeof(ToolPane).GetField("images",Private).GetValue(pane);
            var locks=(ListView)typeof(ToolPane).GetField("locks",Private).GetValue(pane);
            var imageCache=(ImageList)typeof(ToolPane).GetField("thumbnails",Private).GetValue(pane);
            var imageHandle=imageCache.Handle;
            var changedEntry=new ShapeEntry{SlideId=100,ShapeId=200,Name="edited-source"};
            using(var original=new Bitmap(96,64)) {
                using(var g=Graphics.FromImage(original))g.Clear(Color.LightGray);
                imageCache.Images.Add(changedEntry.Key,original);
                using(var badge=ArtworkColor.RefreshBadge(original)) {
                    Check(badge.GetPixel(5,5)==original.GetPixel(5,5) && badge.GetPixel(83,52)!=original.GetPixel(83,52),"refresh badge overlays only thumbnail corner");
                    badge.Save(Path.Combine(args[1],"refresh-badge.png"));
                }
            }
            var changedRow=new ListViewItem(new[]{"","edited-source","업데이트 필요"}){Tag=changedEntry};
            var applyBadge=typeof(ToolPane).GetMethod("ApplyImageBadge",Private);
            applyBadge.Invoke(pane,new object[]{changedRow});
            Check(changedRow.ImageKey==changedEntry.Key+"|refresh","changed source gets refresh thumbnail badge");
            changedRow.SubItems[2].Text="상대경로";applyBadge.Invoke(pane,new object[]{changedRow});
            Check(changedRow.ImageKey==changedEntry.Key,"up-to-date source removes refresh badge");
            Check(images.ContextMenuStrip.Items.Cast<ToolStripItem>().Any(x=>x.Text=="이미지 교체…") &&
                images.ContextMenuStrip.Items.Cast<ToolStripItem>().Any(x=>x.Text=="이미지 필터…"),"image context menu exposes replacement and filter editing");
            Check(images.MultiSelect,"image list supports multiple selection");
            images.CreateControl();
            images.Items.Add(new ListViewItem("A"){Tag=new ShapeEntry{SlideId=1,ShapeId=91,Name="A"}});
            images.Items.Add(new ListViewItem("B"){Tag=new ShapeEntry{SlideId=2,ShapeId=92,Name="B"}});
            var selectAll=new KeyEventArgs(Keys.Control|Keys.A);
            typeof(Control).GetMethod("OnKeyDown",Private).Invoke(images,new object[]{selectAll});
            Check(images.Items.Cast<ListViewItem>().All(x=>x.Selected) && selectAll.SuppressKeyPress,"Ctrl+A selects every image row and consumes shortcut");
            Check(locks.ContextMenuStrip.Items.Cast<ToolStripItem>().Count(x=>x.Text.StartsWith("잠금 해제"))==1 && locks.ContextMenuStrip.Items.Cast<ToolStripItem>().Any(x=>x.Text=="잠금 해제"),"lock context menu has one unified unlock action");
            pane.Size=new Size(445,680);pane.CreateControl();pane.ShowTab(2);
            typeof(ToolPane).GetMethod("ReloadLibrary",Private).Invoke(pane,null);
            ((Timer)typeof(ToolPane).GetField("libraryThumbnailTimer",Private).GetValue(pane)).Stop();
            var loadWatch=System.Diagnostics.Stopwatch.StartNew();
            while((bool)typeof(ToolPane).GetField("libraryReading",Private).GetValue(pane) && loadWatch.ElapsedMilliseconds<30000){Application.DoEvents();System.Threading.Thread.Sleep(10);}
            Check(!(bool)typeof(ToolPane).GetField("libraryReading",Private).GetValue(pane),"background library loading completes");
            Console.WriteLine("Library load ms: "+loadWatch.ElapsedMilliseconds);
            Save(pane,Path.Combine(args[1],"library-pane.png"));
            typeof(ToolPane).GetMethod("LoadLibraryThumbnails",Private).Invoke(pane,null);
            Save(pane,Path.Combine(args[1],"library-loaded.png"));
            var thumbs=(ImageList)typeof(ToolPane).GetField("symbolThumbs",Private).GetValue(pane);
            Check(thumbs.Images.Count>0 && thumbs.Images.Count<=4,"icon list loads a bounded visible batch");
            var symbols=(ListView)typeof(ToolPane).GetField("symbols",Private).GetValue(pane);
            Check(symbols.ContextMenuStrip.Items.Cast<ToolStripItem>().Any(x=>x.Text=="태그 설정…") && symbols.ContextMenuStrip.Items.Cast<ToolStripItem>().Any(x=>x.Text=="삭제"),"symbol context menu supports tags and deletion");
            Func<int> filteredCount=()=>((System.Collections.Generic.IList<SymbolItem>)typeof(ToolPane).GetField("filteredSymbols",Private).GetValue(pane)).Count;
            Check(symbols.Items.Count==60 && filteredCount()>=1470 && symbols.Items.Cast<ListViewItem>().Where(x=>((SymbolItem)x.Tag).Kind=="icon").All(x=>((SymbolItem)x.Tag).Style=="tabler"),"Tabler retains full catalog and renders only 60 items");
            string firstPage=((SymbolItem)symbols.Items[0].Tag).File;
            ((Button)typeof(ToolPane).GetField("nextSymbolPage",Private).GetValue(pane)).PerformClick();
            Check(symbols.Items.Count==60 && ((SymbolItem)symbols.Items[0].Tag).File!=firstPage,"next page displays different symbols");
            ((Button)typeof(ToolPane).GetField("previousSymbolPage",Private).GetValue(pane)).PerformClick();
            Check(((SymbolItem)symbols.Items[0].Tag).File==firstPage,"previous page restores first page");
            var stylePicker=(ComboBox)typeof(ToolPane).GetField("symbolStyle",Private).GetValue(pane);
            stylePicker.SelectedIndex=1;
            Check(symbols.Items.Count==60 && filteredCount()>=1450 && symbols.Items.Cast<ListViewItem>().Where(x=>((SymbolItem)x.Tag).Kind=="icon").All(x=>((SymbolItem)x.Tag).Style=="lucide"),"Lucide is paginated without losing catalog entries");
            stylePicker.SelectedIndex=2;
            Check(symbols.Items.Count==60 && filteredCount()>500,"existing Material pack remains selectable");stylePicker.SelectedIndex=0;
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
            pane.ShowTab(4);
            var blockRows=(ListView)typeof(ToolPane).GetField("blocks",Private).GetValue(pane);
            blockRows.Items.Add(new ListViewItem(new[]{"공통 타이틀 · 3","1","연결됨"}));
            blockRows.Items.Add(new ListViewItem(new[]{"공통 타이틀 · 3","2","연결됨"}));
            Save(pane,Path.Combine(args[1],"block-pane.png"));
            Check(blockRows.Visible,"fifth navigation page exposes block manager");
            pane.ShowTab(0);Check(images.Visible && !locks.Visible,"lock ribbon route opens unified image tab");
            Save(pane,Path.Combine(args[1],"management-locks.png"));
            pane.ShowTab(1);Check(images.Visible && !locks.Visible,"image ribbon route opens shared management tab");
            Check(new PowerPointSession(null).Tab==1,"new application session starts with image management");
            var navigation=(NavigationTabs)typeof(ToolPane).GetField("tabs",Private).GetValue(pane);
            var originalOrder=navigation.Order;
            navigation.SetOrder(new[]{3,0,2,1});pane.ShowTabPosition(0);
            Check(navigation.SelectedIndex==3,"numeric tab navigation follows visible order");
            pane.ShowTabPosition(1);Check(navigation.SelectedIndex==0,"reordered second tab opens images");
            navigation.SetOrder(originalOrder);
            pane.ShowTab(0);navigation.SelectedIndex=1;navigation.SelectedIndex=0;
            Check(images.Visible && !locks.Visible,"returning from another tab resets management page to images");
            pane.ShowTab(0);
            var navButtons=(System.Collections.Generic.List<Button>)typeof(NavigationTabs).GetField("buttons",Private).GetValue(navigation);
            navButtons[0].PerformClick();
            Check(images.Visible && !locks.Visible,"clicking active management heading also opens images");
            Check(((NavigationTabs)typeof(ToolPane).GetField("tabs",Private).GetValue(pane)).SelectedIndex==0,"both managers share first navigation page");
            Save(pane,Path.Combine(args[1],"management-images.png"));
            typeof(ToolPane).GetField("session",Private).SetValue(pane,new PowerPointSession(null));
            typeof(ToolPane).GetField("deck",Private).SetValue(pane,planDeck);
            images.Items.Clear();
            var pathEntry=new ShapeEntry {SlideId=1,ShapeId=91,Name="Path check",Picture=true,EditablePicture=true,Source=ImageSource.Encode(planDeck,Path.Combine(oldFolder,"source.png"),true)};
            var pathRow=new ListViewItem(new[]{"","Path check","상대경로"}){Tag=pathEntry};images.Items.Add(pathRow);pathRow.Selected=true;
            typeof(ToolPane).GetMethod("ShowSourceDetails",Private).Invoke(pane,null);
            var popup=(ToolStripDropDown)typeof(ToolPane).GetField("sourcePopup",Private).GetValue(pane);
            var pathFields=((ToolStripControlHost)popup.Items[0]).Control.Controls.OfType<TextBox>().ToArray();
            Check(popup.AutoClose && pathFields.Length==3 && pathFields[2].Text==Path.Combine(oldFolder,"source.png"),"path popup auto-closes outside and exposes three individual paths");
            typeof(Control).GetMethod("OnKeyDown",Private).Invoke(pathFields[0],new object[]{new KeyEventArgs(Keys.Escape)});
            Check(!popup.Visible,"Escape closes path popup from focused path field");
            Application.DoEvents();
        }
        using(var dialog=new FilterDialog(Path.Combine(args[0],"checks","Replacement.png")))Save(dialog,Path.Combine(args[1],"filter-dialog.png"));
        using(var picker=new RgbColorPicker()) {picker.Value=Color.FromArgb(12,45,200);Check(picker.Value.ToArgb()==Color.FromArgb(12,45,200).ToArgb(),"RGB controls preserve exact channel values");}
        using(var white=(Bitmap)LibraryArtwork.Preview(entries.First(x=>x.Kind=="icon"),Color.White,Color.White,"",96,96)) {
            bool light=false,dark=false;
            for(int y=0;y<96;y++)for(int x=0;x<96;x++){var p=white.GetPixel(x,y);light|=p.R>245 && p.G>245;dark|=p.R<220;}
            Check(light && dark,"white icon remains visible against contrasting preview background");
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
