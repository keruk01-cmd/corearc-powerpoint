using System;

namespace Byx.PowerPointTools {
    internal sealed partial class PowerPointSession {
        private int imageUndoDepth;
        internal IDisposable BeginImageBatch() { return BeginImageUndo(); }

        private IDisposable BeginImageUndo() {
            if(imageUndoDepth==0){app.StartNewUndoEntry();imageKeyAliases.Clear();}
            imageUndoDepth++;return new ImageUndoScope(this);
        }
        private sealed class ImageUndoScope : IDisposable {
            private PowerPointSession owner;
            internal ImageUndoScope(PowerPointSession value){owner=value;}
            public void Dispose(){if(owner==null)return;var session=owner;owner=null;if(--session.imageUndoDepth==0)session.InvalidateLive();}
        }
    }
}
