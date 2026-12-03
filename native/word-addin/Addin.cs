using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Office.Core;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using ObsidianInWord.Launcher;

namespace ObsidianInWord.NativePane
{
    [ComVisible(true), Guid("B25E7D3B-3658-44AB-9502-71BBD0FBC878"), InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonActions { [DispId(1)] void OpenEditor(IRibbonControl control); }

    [ComVisible(true), Guid("EA0FD484-E7CD-4CBE-BA43-C3379B613B9C"), ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(IRibbonActions))]
    public sealed class Addin : IOfficeConnection, IRibbonExtensibility, ICustomTaskPaneConsumer, IRibbonActions
    {
        private ICTPFactory factory;
        private CustomTaskPane pane;
        public void CTPFactoryAvailable(ICTPFactory value) { factory = value; }
        public string GetCustomUI(string ribbonId) => "<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui'><ribbon><tabs><tab idMso='TabHome'><group id='OiwNative' label='Markdown'><button id='OiwNativeEditor' label='네이티브 편집기' imageMso='FileOpen' onAction='OpenEditor'/></group></tab></tabs></ribbon></customUI>";
        public void OpenEditor(IRibbonControl control)
        {
            if (factory == null) return;
            if (pane != null)
            {
                try { pane.Visible = true; return; }
                catch (COMException) { pane = null; }
            }
            pane = factory.CreateCTP("ObsidianInWord.NativeEditorControl","Obsidian in Word",(object)control.Context);
            pane.Width = 380;
            pane.Visible = true;
        }
        public void OnConnection(object app,int mode,object instance,ref Array custom) {}
        public void OnStartupComplete(ref Array custom) {}
        public void OnAddInsUpdate(ref Array custom) {}
        public void OnBeginShutdown(ref Array custom) { pane=null; factory=null; }
        public void OnDisconnection(int mode,ref Array custom) { pane=null; factory=null; }
    }

    [ProgId("ObsidianInWord.NativeEditorControl"), ComVisible(true), Guid("76BB8C3A-746A-4C5D-A9EC-6066B73F4C8A"), ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class EditorControl : UserControl
    {
        private bool started;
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
                await web.EnsureCoreWebView2Async();
                if (IsDisposed || web.IsDisposed) return;
                var core = web.CoreWebView2;
                core.Settings.AreHostObjectsAllowed=false;
                core.Settings.IsWebMessageEnabled=false;
                core.SetVirtualHostNameToFolderMapping("editor.oiw.invalid",folder,CoreWebView2HostResourceAccessKind.DenyCors);
                core.NavigationStarting += (_,args) => { if (!Uri.TryCreate(args.Uri,UriKind.Absolute,out var uri) || uri.GetLeftPart(UriPartial.Authority)!="https://editor.oiw.invalid") args.Cancel=true; };
                core.NewWindowRequested += (_,args) => args.Handled=true;
                core.Navigate("https://editor.oiw.invalid/index.html");
            }
            catch (Exception error) { if (!IsDisposed) { var label = new Label {Dock=DockStyle.Fill,Text="편집기를 열 수 없습니다. "+error.Message}; Controls.Add(label); label.BringToFront(); } }
        }
    }
}



