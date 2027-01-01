using System;
using System.IO;
using System.Collections.Generic;
using System.Web.Script.Serialization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Office.Core;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using ObsidianInWord.Launcher;

namespace ObsidianInWord.NativePane
{
    [ComVisible(true), Guid("B25E7D3B-3658-44AB-9502-71BBD0FBC878"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonActions {
        [DispId(1)] void OpenEditor(IRibbonControl control);
#if TEST_HIDDEN
        [DispId(2)] string Fixture(string action, object window);
#endif
    }

    [ComVisible(true), Guid("EA0FD484-E7CD-4CBE-BA43-C3379B613B9C"), ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(IRibbonActions))]
    public sealed class Addin : IOfficeConnection, IRibbonExtensibility, ICustomTaskPaneConsumer, IRibbonActions
    {
        private ICTPFactory factory;
        private readonly System.Collections.Generic.List<CustomTaskPane> panes = new System.Collections.Generic.List<CustomTaskPane>();
        public void CTPFactoryAvailable(ICTPFactory value) { factory = value; }
        public string GetCustomUI(string ribbonId) => "<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui'><ribbon><tabs><tab idMso='TabHome'><group id='OiwNative' label='Markdown'><button id='OiwNativeEditor' label='네이티브 편집기' imageMso='FileOpen' onAction='OpenEditor'/></group></tab></tabs></ribbon></customUI>";
        public void OpenEditor(IRibbonControl control)
        {
            if (factory == null) return;
            foreach (var existing in panes.ToArray())
            {
                try
                {
                    if (Equals(existing.Window,(object)control.Context)) {
                        // Word can reattach the pane after closing the last document.
                        // The original Window RCW may now point at a deleted document.
                        var editor=(EditorControl)existing.ContentControl;
                        if (editor.OwnsDocument((object)control.Context)) {
                            editor.OwnerWindow=(object)control.Context;
                            existing.Visible=true;
                            return;
                        }
                        panes.Remove(existing);
                        existing.Delete();
                        continue;
                    }
                    if (existing.Window == null) panes.Remove(existing);
                }
                catch (COMException) { panes.Remove(existing); }
            }
            var pane = factory.CreateCTP("ObsidianInWord.NativeEditorControl","Obsidian in Word",(object)control.Context);
            panes.Add(pane);
            ((EditorControl)pane.ContentControl).OwnerWindow = (object)control.Context;
            pane.Width = 380;
            pane.Visible = true;
        }
        public void OnConnection(object app,int mode,object instance,ref Array custom) {
#if TEST_HIDDEN
            dispatcher=new Control();
            _=dispatcher.Handle;
            ((dynamic)instance).Object=this;
#endif
        }
#if TEST_HIDDEN
        // The automation client may enter through an MTA. WebView2 and Word
        // both require the original Word UI thread, even with no visible form.
        private Control dispatcher;
        private readonly Dictionary<int,EditorControl> fixtures=new Dictionary<int,EditorControl>();
        public string Fixture(string action,object window) {
            if(dispatcher.InvokeRequired)
                return (string)dispatcher.Invoke(new Func<string>(()=>Fixture(action,window)));
            int hwnd=((dynamic)window).Hwnd;
            fixtures.TryGetValue(hwnd,out var fixture);
            if(action=="open") {
                fixture?.Parent?.Dispose();
                fixture=new EditorControl {OwnerWindow=window,Width=380,Height=800};
                fixtures[hwnd]=fixture;
                var host=new Form {Width=400,Height=820,ShowInTaskbar=false};
                host.Controls.Add(fixture);
                _=host.Handle;
                _=fixture.Handle;
            }
            if(fixture==null) throw new InvalidOperationException("No fixture for this window");
            if(action=="close") { fixture.Parent.Dispose(); fixtures.Remove(hwnd); return "closed"; }
            return fixture.ActionForTest(action);
        }
#endif
        public void OnStartupComplete(ref Array custom) {}
        public void OnAddInsUpdate(ref Array custom) {}
        public void OnBeginShutdown(ref Array custom) { panes.Clear(); factory=null; }
        public void OnDisconnection(int mode,ref Array custom) {
#if TEST_HIDDEN
            foreach(var fixture in fixtures.Values) fixture.Parent?.Dispose();
            fixtures.Clear();
            dispatcher?.Dispose();
#endif
            panes.Clear();
            factory=null;
        }
    }

    [ProgId("ObsidianInWord.NativeEditorControl"), ComVisible(true), Guid("76BB8C3A-746A-4C5D-A9EC-6066B73F4C8A"), ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed partial class EditorControl : UserControl
    {
        internal object OwnerWindow { private get; set; }
        internal bool OwnsDocument(dynamic window)
        {
            try { return OwnerWindow!=null && Equals((object)((dynamic)OwnerWindow).Document,(object)window.Document); }
            catch(COMException) { return false; }
        }
        private bool started;
        private readonly Button read = new Button {Text="선택한 문단 읽기", AutoSize=true, Enabled=false};
        private readonly Button apply = new Button {Text="수정한 셀 적용", AutoSize=true, Enabled=false};
        private readonly Button insert = new Button {Text="새로 삽입",AutoSize=true,Enabled=false};
        private readonly Button partial = new Button {Text="한 문단만 적용",AutoSize=true,Visible=false};
        private static readonly Lazy<Dictionary<string,string>> Messages = new Lazy<Dictionary<string,string>>(() => {
            using var stream=typeof(EditorControl).Assembly.GetManifestResourceStream("Oiw.Messages");
            using var reader=new StreamReader(stream);
            return new JavaScriptSerializer().Deserialize<Dictionary<string,string>>(reader.ReadToEnd());
        });
        private bool english;
        private string Ui(string label) =>
            english && Messages.Value.TryGetValue(label,out var text) ? text : label;
        private void UpdateButtons(bool dark)
        {
            actions.BackColor=dark ? System.Drawing.Color.FromArgb(32,37,48) : System.Drawing.Color.White;
            read.Text = Ui("불러오기");
            insert.Text = Ui("새로 삽입");
            partial.Text = Ui("한 문단만 적용");
            apply.Text = Ui("적용");
            foreach (var button in new[] { read, apply, insert, partial })
            {
                button.FlatStyle = FlatStyle.Flat;
                button.FlatAppearance.BorderSize = 0;
                button.BackColor = button == read ? System.Drawing.Color.FromArgb(50,92,197)
                    : dark ? System.Drawing.Color.FromArgb(40,47,61) : System.Drawing.Color.FromArgb(245,247,251);
                button.ForeColor = button == read || dark ? System.Drawing.Color.White : System.Drawing.Color.FromArgb(32,42,59);
                button.Padding = new Padding(5,2,5,2);
                button.Margin = new Padding(2);
                button.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            }
        }
#if TEST_HIDDEN
        private string testStatus="";
        private CoreWebView2 testCore;
        internal string ActionForTest(string action) {
            if(action.StartsWith("edit:") || action=="inspect") {
                testStatus="";
                testCore.PostWebMessageAsString(action);
            } else if(action=="read" || action=="apply" || action=="partial" || action=="insert") {
                testStatus="";
                var button=action=="read" ? read : action=="insert" ? insert : action=="partial" ? partial : apply;
                if(!button.Enabled) throw new InvalidOperationException("Disabled button");
                typeof(Button).GetMethod("OnClick",System.Reflection.BindingFlags.NonPublic|System.Reflection.BindingFlags.Instance)
                    .Invoke(button,new object[]{EventArgs.Empty});
            }
            return testStatus;
        }
#endif
        private bool pickingFolder;
        private bool darkTheme;
        private bool applying;
        private string pendingRead;
        private readonly FlowLayoutPanel actions=new FlowLayoutPanel {
            Dock=DockStyle.Top, AutoSize=true, AutoSizeMode=AutoSizeMode.GrowAndShrink,
            WrapContents=true, Padding=new Padding(4,2,4,2)
        };
        public EditorControl()
        {
            actions.Controls.AddRange(new Control[]{read,apply,insert,partial});
            Controls.Add(actions);
            UpdateButtons(false);
        }

        protected override async void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            if (started) return;
            started = true;
            try
            {
                var folder = Path.Combine(Path.GetDirectoryName(typeof(EditorControl).Assembly.Location),"editor");
                var profile = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"ObsidianInWord","NativeWebView2");
                var web = new WebView2 {Dock=DockStyle.Fill,CreationProperties=new CoreWebView2CreationProperties {UserDataFolder=profile}};
                Controls.Add(web);
                // WinForms docks in reverse z-order. Reserve every visible top button before filling the remainder.
                web.BringToFront();
#if TEST_HIDDEN
                testStatus="initializing";
                _=web.Handle;
#endif
                await web.EnsureCoreWebView2Async();
#if TEST_HIDDEN
                testCore=web.CoreWebView2;
                testStatus="initialized";
#endif
                if (IsDisposed || web.IsDisposed) return;
                var core = web.CoreWebView2;
                core.Settings.AreHostObjectsAllowed=false;
                core.Settings.IsWebMessageEnabled=true;
                core.WebMessageReceived += (_,args) => {
                    if (args.Source!=EditorUrl) return;
                    string message;
                    try { message=args.TryGetWebMessageAsString(); } catch (ArgumentException) { return; }
#if TEST_HIDDEN
                    if(message.StartsWith("fixture:")) { testStatus=message.Substring(8); return; }
#endif
                    if(message.StartsWith("apply:",StringComparison.Ordinal)) return;
                    if(pendingRead!=null && (message=="read-ok:"+pendingRead || message=="read-cancel:"+pendingRead)) {
                        pendingRead=null;
                        if(message.StartsWith("read-ok:",StringComparison.Ordinal) && !applying) ReadSelection(core);
                        return;
                    }
                    if(message=="math:upgrade") {
                        BeginInvoke(new Action(()=>{ if(!IsDisposed && !web.IsDisposed) ApplySelection(core,upgrade:true); }));
                        return;
                    }
                    if (message=="fonts:get") {
                        using (var fonts=new System.Drawing.Text.InstalledFontCollection()) {
                            var names=fonts.Families.Select(f=>f.Name).Distinct().OrderBy(n=>n).ToArray();
                            core.PostWebMessageAsJson(new JavaScriptSerializer().Serialize(new {kind="fonts",names}));
                        }
                        return;
                    }
                    if (message=="attachments:get" || message=="attachments:pick" || message=="attachments:clear") {
                        // Return from the WebView2 callback before opening the modal Office dialog.
                        BeginInvoke(new Action(() => {
                            if (IsDisposed || web.IsDisposed) return;
                            try {
                                if (message=="attachments:pick") {
                                    if (pickingFolder) return;
                                    dynamic window=OwnerWindow;
                                    dynamic picker=window.Application.FileDialog(4); // msoFileDialogFolderPicker
                                    pickingFolder=true;
                                    try {
                                        picker.Title=Ui("첨부파일 폴더 선택");
                                        picker.ButtonName=Ui("폴더 선택");
                                        string current=AttachmentFolder();
                                        picker.InitialFileName=Directory.Exists(current) && current.Length<255
                                            ? current.TrimEnd(Path.DirectorySeparatorChar)+Path.DirectorySeparatorChar : "";
                                        if (picker.Show()!=-1) return;
                                        string selected=picker.SelectedItems[1];
                                        if (!Directory.Exists(selected)) throw new DirectoryNotFoundException(selected);
                                        Directory.CreateDirectory(Path.GetDirectoryName(AttachmentConfig));
                                        File.WriteAllText(AttachmentConfig,selected);
                                    } finally { pickingFolder=false; Marshal.ReleaseComObject(picker); }
                                } else if (message=="attachments:clear") File.Delete(AttachmentConfig);
                                core.PostWebMessageAsJson(new JavaScriptSerializer().Serialize(new {kind="attachment-path",path=AttachmentFolder()}));
                            } catch (Exception ex) {
                                core.PostWebMessageAsJson(new JavaScriptSerializer().Serialize(new {kind="attachment-error",message=ex.Message}));
                            }
                        }));
                        return;
                    }
                    if (message!="interface:en:dark" && message!="interface:en:light" &&
                        message!="interface:ko:dark" && message!="interface:ko:light") return;
                    english=message.StartsWith("interface:en:");
                    darkTheme=message.EndsWith(":dark");
                    UpdateButtons(darkTheme);
                };
                partial.Click += (_,args)=>ApplySelection(core,true);
                insert.Click += (_,args)=>ApplySelection(core,false,true);
                apply.Click += (_,args) => ApplySelection(core);
                core.NavigationCompleted += (_,args) => read.Enabled=apply.Enabled=insert.Enabled=args.IsSuccess;
                // Do not replace Word snapshots until the user accepts the switch.
                read.Click += (_,args) => {
                    if(applying || core.Source!=EditorUrl) return;
                    pendingRead=Guid.NewGuid().ToString("N");
                    core.PostWebMessageAsJson(new JavaScriptSerializer().Serialize(new {kind="before-read",id=pendingRead}));
                };
                core.SetVirtualHostNameToFolderMapping("editor.oiw.invalid",folder,CoreWebView2HostResourceAccessKind.DenyCors);
                core.NavigationStarting += (_,args) => { if (!Uri.TryCreate(args.Uri,UriKind.Absolute,out var uri) || uri.GetLeftPart(UriPartial.Authority)!="https://editor.oiw.invalid") args.Cancel=true; };
                core.NewWindowRequested += (_,args) => args.Handled=true;
                core.Navigate(EditorUrl);
            }
            catch (Exception error) {
#if TEST_HIDDEN
                testStatus="failed "+error.ToString();
#endif
                if (!IsDisposed) { var label = new Label {Dock=DockStyle.Fill,Text=Ui("편집기를 열 수 없습니다. ")+error.Message}; Controls.Add(label); label.BringToFront(); } }
        }
    }
}
