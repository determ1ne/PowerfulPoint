using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media.Animation;

namespace PowerfulPoint
{
    // In a side pane each column has its own vertical cursor. Keep a group's
    // column stable during the whole expand/collapse transition.
    internal sealed class GroupPanel:Panel
    {
        const int FirstEditor=9;
        const double ColumnWidth=112;
        // Two columns, the always-visible scroll bar, and a little rounding headroom.
        internal const double InitialPaneWidth=2*ColumnWidth+8+8;
        bool sideways;
        int[] order=Preferences.DefaultOrder();
        public int[] Order=>order;
        public void ArrangeGroups(int[] value)
        {
            if(!Preferences.ValidOrder(value))throw new ArgumentException(nameof(value));
            order=value;
            for(int index=0;index<order.Length;index++)
                System.Windows.Input.KeyboardNavigation.SetTabIndex(InternalChildren[order[index]],index);
            InvalidateMeasure();
        }

        public void SetDock(bool horizontal)
        {
            if(sideways==horizontal)return;
            sideways=horizontal;
            InvalidateMeasure();
        }

        protected override Size MeasureOverride(Size available)=>Layout(available.Width,true);
        protected override Size ArrangeOverride(Size final)
        {
            Layout(final.Width,false);
            return final;
        }

        Size Layout(double width,bool measure)
        {
            if(double.IsInfinity(width))width=2*ColumnWidth;
            bool dual=!sideways && width>=2*ColumnWidth;
            double column=dual?Math.Floor(width/2):width;
            double left=0,right=0,x=0;
            double targetLeft=0,targetRight=0;
            int visible=0;
            foreach(int i in order)
            {
                var child=InternalChildren[i];
                if(child.Visibility==Visibility.Collapsed)continue;
                bool full=i>=FirstEditor;
                double w=sideways?(full?264:124):(full?width:column);
                if(measure)child.Measure(new Size(w,double.PositiveInfinity));
                double h=child.DesiredSize.Height;
                if(sideways)
                {
                    if(!measure)child.Arrange(new Rect(x,0,w,h));
                    x+=w;
                    left=Math.Max(left,h);
                }
                else if(!dual || full)
                {
                    double top=Math.Max(left,right);
                    if(!measure)child.Arrange(new Rect(0,top,w,h));
                    left=right=top+h;
                    targetLeft=targetRight=0;
                    visible=0;
                }
                else
                {
                    // Use final heights for placement, even mid-animation. Prefer
                    // the usual pair order unless it would leave a card-sized gap.
                    var expander=(Expander)((Border)child).Child;
                    var body=(GroupBody)expander.Content;
                    double header=h-body.DesiredSize.Height;
                    double expanded=header+body.Child.DesiredSize.Height;
                    double target=expander.IsExpanded?expanded:header;
                    // A click must never move its own header to the other side.
                    bool shorterFirst=visible==8 || Math.Abs(targetLeft-targetRight)>expanded;
                    bool second=shorterFirst?targetRight<targetLeft:visible%2==1;
                    // With nearly level columns, put the one-row clipboard
                    // on the taller side and the next two-row group opposite.
                    if(i==5 && visible==5 && Math.Abs(targetLeft-targetRight)<expanded/2+header/2)
                        second=targetRight>=targetLeft;
                    if(second)targetRight+=target;else targetLeft+=target;
                    if(!measure)child.Arrange(new Rect(second?width-column:0,second?right:left,w,h));
                    if(second)right+=h;else left+=h;
                    visible++;
                }
            }
            return new Size(sideways?x:width,Math.Max(left,right));
        }
    }

    // Measure at natural height and reveal a clipped portion, so the buttons
    // never scale or rewrap while their neighbours move up or down.
    internal sealed class GroupBody:Decorator
    {
        static readonly DependencyProperty FractionProperty=DependencyProperty.Register(
            "Fraction",typeof(double),typeof(GroupBody),
            new FrameworkPropertyMetadata(1d,FrameworkPropertyMetadataOptions.AffectsMeasure));

        public GroupBody(UIElement content,bool expanded)
        {
            Child=content;
            ClipToBounds=true;
            Show(expanded);
        }
        public void Show(bool expanded)
        {
            double from=(double)GetValue(FractionProperty),to=expanded?1:0;
            Child.IsEnabled=expanded;
            IsHitTestVisible=expanded;
            BeginAnimation(FractionProperty,null);
            SetValue(FractionProperty,to);
            if(!IsVisible || !SystemParameters.ClientAreaAnimation || from==to)return;
            var slide=new DoubleAnimation(from,to,TimeSpan.FromMilliseconds(150)){
                EasingFunction=new CubicEase{EasingMode=EasingMode.EaseOut},FillBehavior=FillBehavior.Stop};
            BeginAnimation(FractionProperty,slide);
        }
        protected override Size MeasureOverride(Size constraint)
        {
            Child.Measure(new Size(constraint.Width,double.PositiveInfinity));
            return new Size(Child.DesiredSize.Width,Child.DesiredSize.Height*(double)GetValue(FractionProperty));
        }
        protected override Size ArrangeOverride(Size size)
        {
            Child.Arrange(new Rect(0,0,size.Width,Child.DesiredSize.Height));
            return size;
        }
    }
}
