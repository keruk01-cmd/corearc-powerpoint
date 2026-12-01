using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using Byx.PowerPointTools;

internal static class NativePaneCheck
{
    [STAThread]
    static void Main(string[] args)
    {
        if(Process.GetProcessesByName("POWERPNT").Length!=0) throw new Exception("Close PowerPoint before installed-panel verification.");
        string file=Path.Combine(args[1],"installed-lock-test.pptx");
        File.Copy(Path.Combine(args[0],"checks","Fixture.pptx"),file);
        using(var package=new PresentationPackage(file,true)) {
            foreach(var entry in package.Items.Where(x=>x.SlideNumber==1).ToList()) package.SetLock(entry.Key,true);
            package.Save();
        }
        dynamic app=Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application"));
        try {
            dynamic addin=app.COMAddIns.Item("BYX.PowerPointTools");
            if(!(bool)addin.Connect) addin.Connect=true;
            Marshal.ReleaseComObject((object)addin);
            dynamic doc=app.Presentations.Open(file,0,0,-1);
            Marshal.ReleaseComObject((object)doc);
            Console.WriteLine("READY: installed-lock-test.pptx; finish marker: " + Path.Combine(args[1],"done"));
            var watch=Stopwatch.StartNew();
            while(watch.Elapsed.TotalSeconds<240 && !File.Exists(Path.Combine(args[1],"done"))) Thread.Sleep(500);
            Console.WriteLine("Installed-panel inspection finished.");
        } finally {
            for(int i=(int)app.Presentations.Count;i>=1;i--) {
                dynamic doc=app.Presentations.Item(i);
                if(string.Equals((string)doc.FullName,file,StringComparison.OrdinalIgnoreCase)) { doc.Saved=-1; doc.Close(); }
                Marshal.ReleaseComObject((object)doc);
            }
            if((int)app.Presentations.Count==0) app.Quit();
            Marshal.ReleaseComObject((object)app);
        }
    }
}
