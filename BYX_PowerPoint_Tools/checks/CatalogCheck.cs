using System;
using System.Diagnostics;
using System.Linq;
using Byx.PowerPointTools;

internal static class CatalogCheck
{
    static void Main(string[] args)
    {
        var library=new SymbolLibrary(args[0]);
        var watch=Stopwatch.StartNew();
        var items=library.Read().ToList();SymbolLibrary.PrepareDisplayHashes(items);library.SaveCatalog(items);
        Console.WriteLine("Catalog prepared: "+items.Count+" items in "+watch.ElapsedMilliseconds+" ms");
        watch.Restart();
        var cached=new SymbolLibrary(args[0]).Read().ToList();
        if(cached.Count!=items.Count || cached.Any(x=>x.Kind=="icon" && x.DisplayHash==null))throw new Exception("Catalog round trip failed");
        if(!cached.Select(x=>x.File+"|"+x.Name+"|"+x.Category+"|"+x.Keywords).SequenceEqual(items.Select(x=>x.File+"|"+x.Name+"|"+x.Category+"|"+x.Keywords)))throw new Exception("Catalog metadata changed");
        Console.WriteLine("PASS cached metadata and hashes: "+watch.ElapsedMilliseconds+" ms");
    }
}
