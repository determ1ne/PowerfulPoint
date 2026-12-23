using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Windows.Forms.Integration;
using System.Windows.Threading;
using Microsoft.Office.Tools;
using P=Microsoft.Office.Interop.PowerPoint;
using O=Microsoft.Office.Core;

namespace PowerfulPoint
{
    public partial class ThisAddIn
    {
        sealed class WindowPane
        {
            public CustomTaskPane Task;
            public Pane View;
            public Session Session;
            public UserControl Host;
            public ObjectPreview Preview;
            bool initialWidthSet;
            public int InitialWidth(int frame)
            {
                var scale=System.Windows.Media.VisualTreeHelper.GetDpi(View).DpiScaleX;
                return frame+(int)Math.Ceiling(GroupPanel.InitialPaneWidth*scale);
            }
            public void FitInitialWidth()
            {
                if(initialWidthSet || Host.IsDisposed || !Task.Visible || !View.IsLoaded || Host.ClientSize.Width<=0)return;
                var side=Task.DockPosition;
                if(side!=O.MsoCTPDockPosition.msoCTPDockPositionLeft &&
                    side!=O.MsoCTPDockPosition.msoCTPDockPositionRight)return;
                // WinForms DeviceDpi may still be 96 in Office. Measure the actual
                // Office frame separately from the WPF surface on the first display.
                int width=Task.Width;
                int target=InitialWidth(Math.Max(0,width-Host.ClientSize.Width));
                initialWidthSet=true;
                if(target!=width)Task.Width=target;
            }
            public void PreviewObject(Snapshot state,int index)
            {
                if(state==null){Preview.Hide();return;}
                try
                {
                    if(!Host.IsDisposed && Task.Visible && Session.TryPreview(state,index,out var rect))
                        Preview.Show(rect,state.Items[index].Angle,index+1);
                    else Preview.Hide();
                }
                catch(Exception ex)
                {
                    Preview.Hide();
                    System.Diagnostics.Trace.WriteLine("Object preview: "+ex.Message);
                }
            }
            public void Read()
            {
                if(!Session.Busy && !Host.IsDisposed && Task.Visible)
                    View.Update(Session.Inspect(),Session.Order.Unknown);
            }
            public void Layout()
            {
                var side=Task.DockPosition;
                View.SetDock(side==O.MsoCTPDockPosition.msoCTPDockPositionTop ||
                    side==O.MsoCTPDockPosition.msoCTPDockPositionBottom);
            }
        }
        readonly Dictionary<int,WindowPane> windows=new Dictionary<int,WindowPane>();
        readonly Ribbon ribbon=new Ribbon();
        readonly Confirmations confirmations=new Confirmations();
        readonly StyleLibrary styles=new StyleLibrary();
        OfficeIcons icons;
        Dispatcher dispatcher;
        Timer timer;
        bool pending,stopped,creating,executing;
        protected override O.IRibbonExtensibility CreateRibbonExtensibilityObject()=>ribbon;

        P.DocumentWindow ActiveDocumentWindow()
        {
            if(Application.Windows.Count==0)return null;
            try{return Application.ActiveWindow;}
            // PowerPoint has no active DocumentWindow when Protected View is in front.
            catch(COMException e) when(e.ErrorCode==unchecked((int)0x80048240)){return null;}
        }

        private void ThisAddIn_Startup(object sender,EventArgs e)
        {
            dispatcher=Dispatcher.CurrentDispatcher;
            icons=new OfficeIcons((id,size)=>Application.CommandBars.GetImageMso(id,size,size));
            ribbon.Visible=()=>{
                try
                {
                    var window=ActiveDocumentWindow();
                    return window!=null && windows.TryGetValue(window.HWND,out var pane) && pane.Task.Visible;
                }
                catch(COMException){return false;}
            };
            ribbon.Toggle=visible=>{
                try
                {
                    var window=ActiveDocumentWindow();
                    if(window==null)return;
                    var pane=GetPane(window);
                    if(visible)pane.View.ShowTools();
                    pane.Task.Visible=visible;
                    pane.Read();
                }
                catch(Exception ex){MessageBox.Show("无法切换设计工具。"+ex.Message,"PowerfulPoint");}
            };
            ribbon.Settings=()=>{
                try
                {
                    var window=ActiveDocumentWindow();
                    if(window==null)return;
                    var pane=GetPane(window);
                    pane.Task.Visible=true;
                    pane.Read();
                    pane.View.ShowSettings();
                    ribbon.Sync();
                }
                catch(Exception ex){MessageBox.Show("无法打开设置。"+ex.Message,"PowerfulPoint");}
            };
            Application.WindowSelectionChange+=SelectionChanged;
            Application.WindowActivate+=Activated;
            Application.WindowDeactivate+=Deactivated;
            Application.PresentationClose+=Closed;
            timer=new Timer{Interval=1000};
            timer.Tick+=Tick;timer.Start();
            Queue();
        }
        [DllImport("user32.dll")]
        static extern IntPtr GetAncestor(IntPtr hwnd,uint flags);

        WindowPane GetPane(P.DocumentWindow w)
        {
            int hwnd=w.HWND;
            if(windows.TryGetValue(hwnd,out var found))return found;
            creating=true;
            var host=new UserControl{AutoScaleMode=AutoScaleMode.Dpi};
            var view=new Pane(icons);
            var session=new Session(Application,w){StyleBook=styles};
            view.StyleBook=styles;
            try
            {
                var bridge=new ElementHost{Dock=DockStyle.Fill,Child=view};
                host.Controls.Add(bridge);
                var task=CustomTaskPanes.Add(host,"设计工具",w);
                var pane=new WindowPane{Host=host,Task=task,Session=session,View=view,Preview=new ObjectPreview(hwnd)};
                // DocumentWindow.HWND can be a child. Only its top-level frame
                // can own a modal dialog or receive foreground activation.
                const uint GA_ROOT=2;
                view.OwnerHandle=GetAncestor(new IntPtr(hwnd),GA_ROOT);
                view.PreviewObject=pane.PreviewObject;
                host.Disposed+=(o,e)=>{view.Dispose();pane.Preview.Dispose();};
                view.Refresh=pane.Read;
                view.ResetConfirmations=confirmations.Reset;
                view.Execute=(key,id,value,style)=>{
                    if(executing)return;
                    executing=true;
                    try
                    {
                        bool saveFailed=false;
                        var result=session.Run(key,id,prompt=>confirmations.Ask(id,
                            ()=>ConfirmationDialog.Show(new IntPtr(hwnd),Tool.Find(id).Name,prompt),
                            ()=>saveFailed=true),value,style);
                        pane.Read();
                        view.Feedback(saveFailed?result+" · 未能保存提示设置":result);
                    }
                    finally{executing=false;Queue();}
                };
                view.Reorder=(index,dest)=>{
                    if(index>=0 && index<session.Order.Ids.Count && dest>=0 && dest<session.Order.Ids.Count)
                        session.Order.Move(index,dest);
                    pane.Read();
                };
                view.SetReference=page=>{session.PageMode=page;pane.Read();Queue();};
                windows.Add(hwnd,pane);
                // Let PowerPoint own the floating window and its draggable caption.
                task.DockPositionRestrict=O.MsoCTPDockPositionRestrict.msoCTPDockPositionRestrictNone;
                task.DockPosition=O.MsoCTPDockPosition.msoCTPDockPositionRight;
                view.PlacePane=position=>{
                    try
                    {
                        task.DockPosition=position==PanePlacement.Floating?O.MsoCTPDockPosition.msoCTPDockPositionFloating:
                            position==PanePlacement.Left?O.MsoCTPDockPosition.msoCTPDockPositionLeft:
                            O.MsoCTPDockPosition.msoCTPDockPositionRight;
                        view.ShowTools();
                    }
                    catch(COMException){view.Feedback("PowerPoint 暂时无法切换停靠位置");}
                };
                // Reserve the usual Office frame on the first paint, then measure it once.
                task.Width=pane.InitialWidth(16);
                view.Loaded+=(o,e)=>Queue();
                task.VisibleChanged+=(o,e)=>{view.EndPreview();if(!task.Visible)view.CloseStyleTools();ribbon.Sync();Queue();};
                task.DockPositionChanged+=(o,e)=>{view.EndPreview();pane.Layout();Queue();};
                host.Resize+=(o,e)=>Queue();
                task.Visible=view.Launch;
                pane.Layout();
                return pane;
            }
            catch
            {
                if(windows.TryGetValue(hwnd,out var p)){windows.Remove(hwnd);CustomTaskPanes.Remove(p.Task);}
                view.Dispose();host.Dispose();throw;
            }
            finally{creating=false;}
        }
        void Queue()
        {
            if(pending || stopped || executing || creating)return;
            pending=true;
            dispatcher.BeginInvoke(DispatcherPriority.Background,new Action(()=>{
                pending=false;
                if(stopped || executing || creating)return;
                try
                {
                    var live=new HashSet<int>();
                    for(int i=1;i<=Application.Windows.Count;i++)
                    {
                        var w=Application.Windows[i];
                        live.Add(w.HWND);
                        GetPane(w);
                    }
                    foreach(int id in windows.Keys.Except(live).ToArray())
                    {
                        var p=windows[id];windows.Remove(id);
                        try{CustomTaskPanes.Remove(p.Task);}catch(COMException){}catch(ArgumentException){}
                        p.Host.Dispose();
                    }
                    var window=ActiveDocumentWindow();
                    if(window!=null && windows.TryGetValue(window.HWND,out var active))
                    {
                        active.FitInitialWidth();
                        active.Read();
                    }
                }
                catch(COMException){ /* The next activation or timer tick will read the host again. */ }
                catch(Exception ex){System.Diagnostics.Trace.WriteLine(ex.GetType().Name);}
            }));
        }
        void SelectionChanged(P.Selection selection)
        {
            if(executing || creating || stopped)return;
            try
            {
                var window=ActiveDocumentWindow();
                if(window!=null && windows.TryGetValue(window.HWND,out var pane))
                {
                    pane.View.EndPreview();
                    pane.Session.Remember(selection);
                }
            }
            catch(COMException){ /* The deferred read also handles incomplete selections. */ }
            Queue();
        }
        void Activated(P.Presentation p,P.DocumentWindow w){ribbon.Sync();Queue();}
        void Deactivated(P.Presentation p,P.DocumentWindow w)
        {
            try{if(windows.TryGetValue(w.HWND,out var pane))pane.View.EndPreview();}
            catch(COMException){ /* The window can already be closing. */ }
            Queue();
        }
        void Closed(P.Presentation p)=>Queue();
        void Tick(object sender,EventArgs e)=>Queue();

        private void ThisAddIn_Shutdown(object sender,EventArgs e)
        {
            stopped=true;
            timer?.Dispose();
            Application.WindowSelectionChange-=SelectionChanged;
            Application.WindowActivate-=Activated;
            Application.WindowDeactivate-=Deactivated;
            Application.PresentationClose-=Closed;
            foreach(var pane in windows.Values)
            {
                pane.View.EndPreview();
                pane.View.CloseStyleTools();
                pane.Preview.Dispose();
            }
            windows.Clear();
        }

        private void InternalStartup()
        {
            Startup+=ThisAddIn_Startup;
            Shutdown+=ThisAddIn_Shutdown;
        }
    }
}
