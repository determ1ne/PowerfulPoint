using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using P=Microsoft.Office.Interop.PowerPoint;
using O=Microsoft.Office.Core;
using static Microsoft.Office.Core.MsoTriState;
using static Microsoft.Office.Core.MsoShapeType;
using static Microsoft.Office.Interop.PowerPoint.PpSelectionType;
using static Microsoft.Office.Interop.PowerPoint.PpViewType;

namespace PowerfulPoint
{
    // A Frame never leaves the current STA call. Only plain snapshots reach the view.
    internal sealed partial class Frame
    {
        public P.Presentation Doc;
        public P.Slide Slide;
        public P.ShapeRange Range;
        public P.Shape[] Shapes=Array.Empty<P.Shape>();
        public int[] Targets;
        public Snapshot State=new Snapshot();
        public static IEnumerable<P.Shape> All(P.Slide slide)
        {
            var shapes=slide.Shapes;
            int count=shapes.Count;
            for(int i=1;i<=count;i++) yield return shapes[i];
        }
        public static Box ReadBox(P.Shape s)=>new Box(s.Left,s.Top,s.Width,s.Height);
        public static double[] Margins(P.TextFrame2 f)=>new double[]{f.MarginLeft,f.MarginRight,f.MarginTop,f.MarginBottom};
        public static bool Locked(P.Shape s)
        {
            try{return s.Locked!=msoFalse;}
            catch(COMException e) when(e.ErrorCode==unchecked((int)0x80020003) || e.ErrorCode==unchecked((int)0x80004001)){return false;}
        }
        public static Item Describe(P.Shape s)
        {
            var type=s.Type;
            var item=new Item{Id=s.Id, Name=s.Name, Box=ReadBox(s), Angle=s.Rotation,Z=s.ZOrderPosition,
                Picture=type==msoPicture||type==msoLinkedPicture, Locked=Locked(s), Group=type==msoGroup,
                Auto=type==msoAutoShape, Free=type==msoFreeform, TextBox=type==msoTextBox,
                Placeholder=type==msoPlaceholder, CanGroup=type!=msoPlaceholder && type!=msoTable && type!=msoMedia};
            item.Vector=item.Free||item.Auto;
            if(type==msoLine || item.Auto)item.Segment=ReadSegment(s,type,item.Box,item.Angle);
            if(!item.Picture && !item.Group && type!=msoTable && type!=msoChart && s.HasTextFrame==msoTrue)
            {
                var f=s.TextFrame2;
                item.HasText=f.HasText==msoTrue;
                item.Fit=(int)f.AutoSize; item.Wrap=(int)f.WordWrap;
                item.Margins=Margins(f);
            }
            ReadStyle(s,item,type);
            return item;
        }
    }

    internal sealed partial class Session
    {
        // OfficeDev PowerPoint control list, checked on Office 16.0.17932 x64.
        const string FormatId="ObjectFormatDialog";
        const string PaneId="SelectionPane", PointerId="ObjectsSelect", FreeId="ShapeConvertToFreeform";
        readonly P.Application app;
        readonly P.DocumentWindow window;
        readonly P.Presentation document;
        readonly int handle;
        readonly string session=Guid.NewGuid().ToString("N");
        int version;
        public readonly Order Order=new Order();
        public bool PageMode;
        public bool Busy { get; private set; }
        public Session(P.Application application,P.DocumentWindow w)
        {
            app=application; window=w; document=w.Presentation; handle=w.HWND;
        }
        // ActiveProtectedViewWindow throws when a protected file is open in
        // the background. Validate the pane's own document window instead.
        bool IsCurrentWindow=>window.Active==msoTrue && window.HWND==handle && window.Presentation==document;
        bool Available(string id)
        {
            try{return app.CommandBars.GetVisibleMso(id) && app.CommandBars.GetEnabledMso(id);}
            catch(COMException){return false;}
        }
        void BuiltIn(string id)
        {
            if(!Available(id)) throw new InvalidOperationException("PowerPoint 当前无法执行该控件，请检查焦点和选区");
            app.CommandBars.ExecuteMso(id);
        }
        static Rails ReadGuides(Frame f)
        {
            var rails=new Rails();
            void Read(P.Guides guides)
            {
                for(int i=1;i<=guides.Count;i++)
                {
                    var g=guides[i];
                    (g.Orientation==P.PpGuideOrientation.ppVerticalGuide?rails.X:rails.Y).Add(g.Position);
                }
            }
            try
            {
                if(!int.TryParse(f.Doc.Application.Version.Split('.')[0],out int major) || major<16) rails.Error="需要 Office 2016 或更高版本的参考线接口";
                else { Read(f.Doc.Guides); Read(f.Slide.Master.Guides); Read(f.Slide.CustomLayout.Guides); }
            }
            catch(COMException){rails.Error="无法读取当前版式、母版或页面的参考线";}
            return rails;
        }
        public void Remember(P.Selection selection)
        {
            if(Busy || selection.Type!=ppSelectionShapes || selection.HasChildShapeRange || !IsCurrentWindow)return;
            var slide=window.View.Slide as P.Slide;
            if(slide==null)return;
            var range=selection.ShapeRange;
            var ids=Enumerable.Range(1,range.Count).Select(i=>range[i].Id).ToArray();
            if(Order.Ids.Count<2 || ids.Length<2 || !Order.Ids.Intersect(ids).Any())PageMode=ids.Length<2;
            Order.Update(session+"/"+handle+"/"+slide.SlideID+"/False",ids);
        }
        // Project the ordered item without selecting a shape or rebuilding the order.
        public bool TryPreview(Snapshot state,int index,out Box pixels)
        {
            pixels=default;
            if(Busy || state==null || state.Block!=null || state.Children || state.Editing || state.Sorter ||
                state.Count<2 || index<0 || index>=state.Count || Order.Ids.Count!=state.Count ||
                Order.Ids[index]!=state.Items[index].Id)return false;
            try
            {
                if(!IsCurrentWindow || app.SlideShowWindows.Count>0)return false;
                var view=window.ViewType;
                if(view!=ppViewNormal && view!=ppViewSlide)return false;
                var slide=window.View.Slide as P.Slide;
                if(slide==null || session+"/"+handle+"/"+slide.SlideID!=state.Scope)return false;
                var selection=window.Selection;
                if(selection.Type!=ppSelectionShapes || selection.HasChildShapeRange)return false;
                var range=selection.ShapeRange;
                if(range.Count!=state.Count)return false;
                var item=state.Items[index];
                // PowerPoint's 1-based range order can differ from the user's list order.
                if(item.SelectionIndex<1 || item.SelectionIndex>state.Count || range[item.SelectionIndex].Id!=item.Id)return false;
                var box=item.Box;
                double x=window.PointsToScreenPixelsX((float)box.X);
                double y=window.PointsToScreenPixelsY((float)box.Y);
                double right=window.PointsToScreenPixelsX((float)box.R);
                double bottom=window.PointsToScreenPixelsY((float)box.B);
                pixels=new Box(x,y,right-x,bottom-y);
                return pixels.W>=0 && pixels.H>=0;
            }
            catch(COMException){return false;}
            catch(InvalidComObjectException){return false;}
        }
        public Snapshot Inspect()
        {
            try{return Read().State;}
            catch(InvalidOperationException e){return new Snapshot{Block=e.Message};}
            catch(Exception){return new Snapshot{Block="PowerPoint 忙碌或无法读取选区，请返回普通编辑视图"};}
        }
        Frame Read()
        {
            if(!IsCurrentWindow)throw new InvalidOperationException("请切回此演示文稿的编辑窗口");
            if(document.ReadOnly!=msoFalse)throw new InvalidOperationException("当前演示文稿为只读");
            if(app.SlideShowWindows.Count>0)throw new InvalidOperationException("请先退出幻灯片放映");
            var view=window.ViewType;
            if(view!=ppViewNormal && view!=ppViewSlide && view!=ppViewSlideSorter && view!=ppViewThumbnails)
                throw new InvalidOperationException("请返回普通视图或幻灯片浏览视图");
            var f=new Frame{Doc=document};
            var state=f.State;
            state.Sorter=view==ppViewSlideSorter;
            var sel=window.Selection;
            var kind=sel.Type;
            var targets=new List<int>();
            if(kind==ppSelectionSlides)
            {
                var slides=sel.SlideRange;
                for(int i=1;i<=slides.Count;i++) targets.Add(slides[i].SlideID);
            }
            f.Slide=targets.Count>0?document.Slides.FindBySlideID(targets[0]):window.View.Slide as P.Slide;
            if(f.Slide==null) throw new InvalidOperationException("请先选择一张幻灯片");
            if(targets.Count==0) targets.Add(f.Slide.SlideID);
            f.Targets=targets.Distinct().ToArray();
            var list=new List<P.Shape>();
            state.Editing=kind==ppSelectionText;
            if(kind==ppSelectionShapes)
            {
                state.Children=sel.HasChildShapeRange;
                f.Range=state.Children?sel.ChildShapeRange:sel.ShapeRange;
                for(int i=1;i<=f.Range.Count;i++)list.Add(f.Range[i]);
            }
            else if(state.Editing)
            {
                var owner=sel.TextRange.Parent as P.TextFrame;
                var shape=owner?.Parent as P.Shape;
                if(shape==null || shape.Child==msoTrue || !Frame.All(f.Slide).Any(s=>s==shape))
                    throw new InvalidOperationException("无法确定文字所属的页面对象，请选中外框");
                list.Add(shape);
            }
            state.Scope=session+"/"+handle+"/"+f.Slide.SlideID;
            int old=Order.Ids.Count;
            var ids=list.Select(s=>s.Id).ToArray();
            Order.Update(state.Scope+"/"+state.Children,ids);
            if(old<2 || Order.Ids.Count<2) PageMode=Order.Ids.Count<2;
            state.PageMode=PageMode;
            var byId=ids.Select((id,index)=>(id,index)).ToDictionary(x=>x.id,x=>x.index);
            f.Shapes=Order.Ids.Select(id=>list[byId[id]]).ToArray();
            state.Items=f.Shapes.Select(Frame.Describe).ToArray();
            foreach(var item in state.Items)item.SelectionIndex=byId[item.Id]+1;
            state.Key=state.Scope+"/"+kind+"/"+view+"/"+state.Children+"/"+string.Join(",",Order.Ids)+"/"+string.Join(",",f.Targets);
            state.Version=++version;
            state.Page=new Box(0,0,document.PageSetup.SlideWidth,document.PageSetup.SlideHeight);
            if(list.Count>0 && !state.Editing)state.Rails=ReadGuides(f);
            state.Hidden=Frame.All(f.Slide).Any(s=>s.Visible==msoFalse);
            state.Pane=Available(PaneId); state.Pointer=Available(PointerId);
            state.CanFormat=list.Count>0 && Available(FormatId);
            state.CanFree=list.Count==1 && state.Items[0].Auto && Available(FreeId);
            state.ClipError=ValidClip?null:"请先原位复制，系统剪贴板更改后需要重新复制";
            return f;
        }
    }
}
