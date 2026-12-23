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
        OfficeIcons icons;
        Dispatcher dispatcher;
        Timer timer;
        bool pending,stopped,creating,executing;
        protected override O.IRibbonExtensibility CreateRibbonExtensibilityObject()=>ribbon;

        private void ThisAddIn_Startup(object sender,EventArgs e)
        {
            dispatcher=Dispatcher.CurrentDispatcher;
            icons=new OfficeIcons((id,size)=>Application.CommandBars.GetImageMso(id,size,size));
            ribbon.Visible=()=>{
                try{return Application.Windows.Count>0 && windows.TryGetValue(Application.ActiveWindow.HWND,out var pane) && pane.Task.Visible;}
                catch(COMException){return false;}
            };
            ribbon.Toggle=visible=>{
                try
                {
                    if(Application.Windows.Count==0)return;
                    var pane=GetPane(Application.ActiveWindow);
                    if(visible)pane.View.ShowTools();
                    pane.Task.Visible=visible;
                    pane.Read();
                }
                catch(Exception ex){MessageBox.Show("无法切换设计工具。"+ex.Message,"PowerfulPoint");}
            };
            ribbon.Settings=()=>{
                try
                {
                    if(Application.Windows.Count==0)return;
                    var pane=GetPane(Application.ActiveWindow);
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
        WindowPane GetPane(P.DocumentWindow w)
        {
            int hwnd=w.HWND;
            if(windows.TryGetValue(hwnd,out var found))return found;
            creating=true;
            var host=new UserControl{AutoScaleMode=AutoScaleMode.Dpi};
            var view=new Pane(icons);
            var session=new Session(Application,w);
            try
            {
                var bridge=new ElementHost{Dock=DockStyle.Fill,Child=view};
                host.Controls.Add(bridge);
                var task=CustomTaskPanes.Add(host,"设计工具",w);
                var pane=new WindowPane{Host=host,Task=task,Session=session,View=view,Preview=new ObjectPreview(hwnd)};
                view.PreviewObject=pane.PreviewObject;
                host.Disposed+=(o,e)=>{view.Dispose();pane.Preview.Dispose();};
                view.Refresh=pane.Read;
                view.Execute=(key,id,value)=>{
                    if(executing)return;
                    executing=true;
                    try
                    {
                        var result=session.Run(key,id,prompt=>MessageBox.Show(host,prompt,"PowerfulPoint · 设计工具",
                            MessageBoxButtons.OKCancel,MessageBoxIcon.Warning,MessageBoxDefaultButton.Button2)==DialogResult.OK,value);
                        pane.Read();view.Feedback(result);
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
                task.Width=(int)Math.Round(264*host.DeviceDpi/96d);
                task.VisibleChanged+=(o,e)=>{view.EndPreview();ribbon.Sync();Queue();};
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
                    if(live.Count>0 && windows.TryGetValue(Application.ActiveWindow.HWND,out var active))active.Read();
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
                if(Application.Windows.Count>0 && windows.TryGetValue(Application.ActiveWindow.HWND,out var pane))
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
