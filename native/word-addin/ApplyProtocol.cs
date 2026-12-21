using System;
using System.Collections;
using System.Linq;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Payload = System.Collections.Generic.Dictionary<string,object>;

namespace ObsidianInWord.NativePane
{
    public sealed partial class EditorControl
    {
        private const string EditorUrl="https://editor.oiw.invalid/index.html";

        // Keep the WebView callback free of Word COM work and modal dialogs.
        private async Task<Payload> RequestPlan(CoreWebView2 core,JavaScriptSerializer json,
            bool partial,bool direct,object wordFont)
        {
            var id=Guid.NewGuid().ToString("N");
            var ready=new TaskCompletionSource<Payload>(TaskCreationOptions.RunContinuationsAsynchronously);
            using var timeout=new Timer {Interval=90000};
            void Cancel(object sender,EventArgs args) => ready.TrySetCanceled();
            timeout.Tick+=(_,args)=>ready.TrySetException(new TimeoutException("편집기 응답 시간이 초과되었습니다."));
            bool reviewing=false,checking=false;
            async void Receive(object sender,CoreWebView2WebMessageReceivedEventArgs args)
            {
                if(args.Source!=EditorUrl || ready.Task.IsCompleted) return;
                string raw;
                try { raw=args.TryGetWebMessageAsString(); } catch(ArgumentException) { return; }
                if(!raw.StartsWith("apply:",StringComparison.Ordinal)) return;
                try {
                    var reply=json.Deserialize<Payload>(raw.Substring(6));
                    if((string)reply["id"]!=id) return;
                    string kind=(string)reply["kind"];
                    if(kind=="error") { ready.TrySetResult(reply); return; }
                    if(checking) throw InvalidPlan();
                    if(kind=="files") {
                        if(reviewing) throw InvalidPlan();
                        checking=true;
                        var folder=AttachmentFolder();
                        var files=((IEnumerable)reply["files"]).Cast<string>().ToArray();
                        var missing=await Task.Run(()=>files.Where(name=>AttachmentPath(folder,name)==null).ToArray());
                        if(ready.Task.IsCompleted) return;
                        checking=false;
                        core.PostWebMessageAsJson(json.Serialize(new {kind="files-checked",id,missing}));
                    } else if(kind=="review") {
                        reviewing=(bool)reply["open"];
                        // User review is unbounded. Rendering has its own deadline.
                        timeout.Enabled=!reviewing;
                    } else {
                        if(reviewing) throw InvalidPlan();
                        ready.TrySetResult(reply);
                    }
                } catch(Exception error) { ready.TrySetException(error); }
            }
            core.WebMessageReceived+=Receive;
            core.NavigationStarting+=Cancel;
            Disposed+=Cancel;
            try {
                timeout.Start();
                core.PostWebMessageAsJson(json.Serialize(new {kind="apply",id,partial,direct,wordFont}));
                return await ready.Task;
            } finally {
                timeout.Stop();
                Disposed-=Cancel;
                if(!IsDisposed) {
                    core.WebMessageReceived-=Receive;
                    core.NavigationStarting-=Cancel;
                    if(ready.Task.IsFaulted)
                        core.PostWebMessageAsJson(json.Serialize(new {kind="cancel-apply",id}));
                }
            }
        }
    }
}
