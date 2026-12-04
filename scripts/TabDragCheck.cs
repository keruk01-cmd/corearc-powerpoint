using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Collections.Generic;
using System.Windows.Forms;

internal static class TabDragCheck
{
    const BindingFlags Flags=BindingFlags.Instance|BindingFlags.Public|BindingFlags.NonPublic;
    static object Field(object value,string name){return value.GetType().GetField(name,Flags).GetValue(value);}
    static int[] Order(object tabs){return (int[])tabs.GetType().GetProperty("Order",Flags).GetValue(tabs,null);}
    [STAThread] static void Main(string[] args) {
        string settings=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"BYX","PowerPointTools","tab-order.txt");
        byte[] before=File.Exists(settings)?File.ReadAllBytes(settings):null;
        try {
            var type=Assembly.LoadFrom(args[0]).GetType("Byx.PowerPointTools.ToolPane");
            using(var pane=(Control)Activator.CreateInstance(type)) {
                var tabs=Field(pane,"tabs");var buttons=(List<Button>)Field(tabs,"buttons");
                int[] original=Order(tabs);int moving=original[0],target=original[2];
                var data=new DataObject(buttons[moving]);var drag=new DragEventArgs(data,0,0,0,DragDropEffects.Move,DragDropEffects.None);
                typeof(Control).GetMethod("OnDragEnter",Flags).Invoke(buttons[target],new object[]{drag});
                if(drag.Effect!=DragDropEffects.Move)throw new Exception("Tab drag was not accepted");
                typeof(Control).GetMethod("OnDragDrop",Flags).Invoke(buttons[target],new object[]{drag});
                if(Order(tabs)[2]!=moving)throw new Exception("Drop did not move the tab");
                using(var next=(Control)Activator.CreateInstance(type)) {
                    var restored=Field(next,"tabs");if(!Order(restored).SequenceEqual(Order(tabs)))throw new Exception("Tab order was not persisted");
                    type.GetMethod("ShowTabPosition",Flags).Invoke(next,new object[]{2});
                    if((int)restored.GetType().GetProperty("SelectedIndex",Flags).GetValue(restored,null)!=moving)throw new Exception("Shortcut position did not follow drop order");
                }
                Console.WriteLine("PASS installed tab DragEnter/DragDrop, saved order, recreated pane and numeric routing");
            }
        }catch(Exception error){Console.WriteLine(error);Environment.ExitCode=1;}
        finally {if(before!=null)File.WriteAllBytes(settings,before);else if(File.Exists(settings))File.Delete(settings);}
    }
}
