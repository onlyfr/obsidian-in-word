using System;
using System.Linq;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;

namespace ObsidianInWord.NativePane
{
    public sealed partial class EditorControl
    {
        private const string EditorUrl="https://editor.oiw.invalid/index.html";

        // Keep the WebView callback free of Word COM work and modal dialogs.
        private async Task<ApplyReply> RequestPlan(CoreWebView2 core,JavaScriptSerializer json,
            bool partial,bool direct,bool upgrade,string restoreId,object wordFont)
        {
            var id=Guid.NewGuid().ToString("N");
            var ready=new TaskCompletionSource<ApplyReply>(TaskCreationOptions.RunContinuationsAsynchronously);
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
                    var data=Wire.Map(json.DeserializeObject(raw.Substring(6)));
                    if(!data.TryGetValue("id",out var requestId) || !id.Equals(requestId)) return;
                    var reply=ReplyReader.Parse(data);
                    if(reply is RichReply rich) Wire.Validate(rich);
                    if(reply is ErrorReply) { ready.TrySetResult(reply); return; }
                    if(checking) throw InvalidPlan();
                    if(reply is FilesReply query) {
                        if(reviewing) throw InvalidPlan();
                        checking=true;
                        var folder=AttachmentFolder();
                        var files=query.files;
                        var missing=await Task.Run(()=>files.Where(name=>AttachmentPath(folder,name)==null).ToArray());
                        if(ready.Task.IsCompleted) return;
                        checking=false;
                        core.PostWebMessageAsJson(json.Serialize(new {kind="files-checked",id,missing}));
                    } else if(reply is ReviewReply review) {
                        reviewing=review.open;
                        // User review is unbounded. Rendering has its own deadline.
                        timeout.Enabled=!reviewing;
                    } else {
                        if(reviewing || !(reply is PlanReply)) throw InvalidPlan();
                        ready.TrySetResult(reply);
                    }
                } catch(System.Collections.Generic.KeyNotFoundException) { ready.TrySetException(Wire.Invalid()); }
                catch(Exception error) { ready.TrySetException(error); }
            }
            core.WebMessageReceived+=Receive;
            core.NavigationStarting+=Cancel;
            Disposed+=Cancel;
            try {
                timeout.Start();
                core.PostWebMessageAsJson(json.Serialize(new {kind="apply",id,partial,direct,upgrade,restoreId,wordFont}));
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
