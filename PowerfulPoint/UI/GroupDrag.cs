using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Threading;

namespace PowerfulPoint
{
    internal sealed partial class Pane
    {
        int dragSource=-1, dropTarget=-1;
        Point pressPoint;
        bool dragging;
        DispatcherTimer edgeScroll;

        // Capture within the WPF pane. No OLE drag payload reaches the slide.
        void EnableDrag(Expander exp,int id)
        {
            ToggleButton Header()=>exp.Template.FindName("GroupToggle",exp) as ToggleButton;
            exp.PreviewMouseLeftButtonDown+=(o,e)=>{
                var header=Header();
                if(dragSource!=-1 || header==null || !header.IsMouseOver)return;
                header.Focus();
                if(!exp.CaptureMouse())return;
                StartGesture(id,e.GetPosition(scroll));
                e.Handled=true;
            };
            exp.PreviewMouseMove+=(o,e)=>{
                if(dragSource!=id)return;
                if(e.LeftButton!=MouseButtonState.Pressed){CancelDrag();return;}
                TrackGesture(e.GetPosition(scroll));
                e.Handled=true;
            };
            exp.PreviewMouseLeftButtonUp+=(o,e)=>{
                if(dragSource!=id)return;
                e.Handled=true;
                EndGesture(e.GetPosition(scroll));
            };
            exp.LostMouseCapture+=(o,e)=>{if(dragSource==id && !exp.IsMouseCaptured)CancelDrag();};
            exp.Unloaded+=(o,e)=>{if(dragSource==id)CancelDrag();};
        }

        void StartGesture(int id,Point point)
        {
            dragSource=id;
            pressPoint=point;
        }
        void TrackGesture(Point point)
        {
            if(!dragging)
            {
                var delta=point-pressPoint;
                if(Math.Abs(delta.X)<SystemParameters.MinimumHorizontalDragDistance &&
                   Math.Abs(delta.Y)<SystemParameters.MinimumVerticalDragDistance)return;
                dragging=true;
                var card=groups[dragSource];
                ((Expander)card.Child).Cursor=Cursors.SizeAll;
                card.Opacity=.55;
                edgeScroll=new DispatcherTimer{Interval=TimeSpan.FromMilliseconds(40)};
                edgeScroll.Tick+=ScrollDrag;
                edgeScroll.Start();
            }
            Highlight(GroupAt(point));
        }
        void EndGesture(Point point)
        {
            int id=dragSource;
            var exp=(Expander)groups[id].Child;
            var header=(ToggleButton)exp.Template.FindName("GroupToggle",exp);
            bool click=!dragging && new Rect(header.RenderSize).Contains(scroll.TranslatePoint(point,header));
            int target=dragging?GroupAt(point):-1;
            CancelDrag();
            if(click)exp.IsExpanded=!exp.IsExpanded;
            else if(target>=0 && target!=id)SwapGroups(id,target);
        }

        int GroupAt(Point point)
        {
            if(!new Rect(0,0,scroll.ViewportWidth,scroll.ViewportHeight).Contains(point))return -1;
            for(int i=0;i<groups.Length;i++)
            {
                var group=groups[i];
                if(group.Visibility!=Visibility.Visible)continue;
                var origin=group.TranslatePoint(new Point(),scroll);
                if(new Rect(origin,group.RenderSize).Contains(point))return i;
            }
            return -1;
        }
        void Highlight(int id)
        {
            if(id==dragSource)id=-1;
            if(id==dropTarget)return;
            if(dropTarget>=0)
            {
                groups[dropTarget].ClearValue(Border.BackgroundProperty);
                groups[dropTarget].ClearValue(Border.BorderBrushProperty);
            }
            dropTarget=id;
            if(id<0)return;
            groups[id].SetResourceReference(Border.BackgroundProperty,"Hover");
            groups[id].SetResourceReference(Border.BorderBrushProperty,"Accent");
        }
        void ScrollDrag(object sender,EventArgs e)
        {
            var point=Mouse.GetPosition(scroll);
            if(!new Rect(scroll.RenderSize).Contains(point)){Highlight(-1);return;}
            double Step(double pos,double limit)=>pos<20?-12:pos>limit-20?12:0;
            double x=Step(point.X,scroll.ViewportWidth),y=Step(point.Y,scroll.ViewportHeight);
            if(x!=0 && scroll.ScrollableWidth>0)scroll.ScrollToHorizontalOffset(scroll.HorizontalOffset+x);
            if(y!=0 && scroll.ScrollableHeight>0)scroll.ScrollToVerticalOffset(scroll.VerticalOffset+y);
            Highlight(GroupAt(point));
        }
        void CancelDrag()
        {
            if(dragSource<0)return;
            var card=groups[dragSource];
            dragSource=-1;
            dragging=false;
            if(edgeScroll!=null)
            {
                edgeScroll.Stop();
                edgeScroll.Tick-=ScrollDrag;
                edgeScroll=null;
            }
            Highlight(-1);
            card.ClearValue(OpacityProperty);
            var exp=(Expander)card.Child;
            exp.ClearValue(CursorProperty);
            if(exp.IsMouseCaptured)exp.ReleaseMouseCapture();
        }
        void SwapGroups(int first,int second)
        {
            if(first==second)return;
            var order=(int[])cards.Order.Clone();
            int a=Array.IndexOf(order,first),b=Array.IndexOf(order,second);
            if(a<0 || b<0)return;
            order[a]=second;
            order[b]=first;
            SetGroupOrder(order);
        }
        void SetGroupOrder(int[] order)
        {
            cards.ArrangeGroups(order);
            Options.GroupOrder=order;
            model.Save();
        }
    }
}
