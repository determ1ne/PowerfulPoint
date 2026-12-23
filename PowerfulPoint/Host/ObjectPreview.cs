using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media;

namespace PowerfulPoint
{
    // One click-through, non-activating overlay per document window. No slide objects.
    internal sealed class ObjectPreview:IDisposable
    {
        const int Popup=unchecked((int)0x80000000), NoActivate=0x08000000, ToolWindow=0x80, Transparent=0x20;
        const int ShowWithoutActivation=0x10|0x40|0x200; // SWP_NOACTIVATE | SHOWWINDOW | NOOWNERZORDER
        [StructLayout(LayoutKind.Sequential)]
        struct Bounds {public int Left,Top,Right,Bottom;}
        [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr hwnd,out Bounds rect);
        [DllImport("user32.dll")] static extern bool SetWindowPos(IntPtr hwnd,IntPtr after,int x,int y,int w,int h,int flags);
        [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr hwnd,int command);

        readonly IntPtr owner;
        readonly DrawingVisual visual=new DrawingVisual();
        HwndSource source;
        bool visible;
        (Box box,double angle,int number,Bounds bounds,double dpi) last;
        public ObjectPreview(int handle){owner=new IntPtr(handle);}

        public void Show(Box box,double angle,int number)
        {
            if(!GetWindowRect(owner,out var bounds)){Hide();return;}
            double cx=box.X+box.W/2,cy=box.Y+box.H/2;
            if(source==null || source.IsDisposed)
            {
                visible=false;
                source=new HwndSource(new HwndSourceParameters("PowerfulPoint.ObjectPreview"){
                    ParentWindow=owner, WindowStyle=Popup, ExtendedWindowStyle=NoActivate|ToolWindow|Transparent,
                    UsesPerPixelOpacity=true, PositionX=(int)cx, PositionY=(int)cy, Width=1, Height=1
                });
                source.RootVisual=visual;
            }
            // Office returns screen pixels. Draw in that coordinate space even at fractional Windows scaling.
            var target=source.CompositionTarget;
            double dpi=target.TransformToDevice.M11;
            var next=(box,angle,number,bounds,dpi);
            if(visible && last.Equals(next))return;
            visual.Transform=new MatrixTransform(target.TransformFromDevice);
            double pad=4*dpi;
            var frame=new Rect(box.X-pad,box.Y-pad,box.W+2*pad,box.H+2*pad);
            var rotation=new RotateTransform(angle,cx,cy);
            var area=rotation.TransformBounds(frame);
            var label=new FormattedText(number.ToString(CultureInfo.InvariantCulture),CultureInfo.InvariantCulture,
                FlowDirection.LeftToRight,new Typeface("Microsoft YaHei UI"),12*dpi,Brushes.White,1);
            double radius=Math.Max(10*dpi,label.Width/2+4*dpi);
            // Anchor the label to the topmost corner, including on rotated shapes.
            double anchor=area.Right;
            foreach(var corner in new[]{frame.TopLeft,frame.TopRight,frame.BottomLeft,frame.BottomRight})
            {
                var p=rotation.Transform(corner);
                if(p.Y<=area.Top+1)anchor=Math.Min(anchor,p.X);
            }
            double badgeX=area.Width<2*radius?cx:Math.Max(area.Left+radius,Math.Min(anchor,area.Right-radius));
            var badge=new Point(badgeX,area.Top-radius-3*dpi);
            if(badge.Y-radius<bounds.Top)badge.Y=area.Top+radius;
            area.Union(new Rect(badge.X-radius,badge.Y-radius,2*radius,2*radius));
            area.Inflate(pad,pad);
            // A large shape at high zoom can extend far outside the visible window.
            int x=Math.Max(bounds.Left,(int)Math.Floor(area.Left)),y=Math.Max(bounds.Top,(int)Math.Floor(area.Top));
            int w=Math.Min(bounds.Right,(int)Math.Ceiling(area.Right))-x;
            int h=Math.Min(bounds.Bottom,(int)Math.Ceiling(area.Bottom))-y;
            if(w<=0 || h<=0){Hide();return;}
            var accent=new SolidColorBrush(Color.FromRgb(211,71,24));
            using(var dc=visual.RenderOpen())
            {
                dc.PushTransform(new TranslateTransform(-x,-y));
                dc.PushTransform(rotation);
                dc.DrawRoundedRectangle(new SolidColorBrush(Color.FromArgb(23,255,119,46)),new Pen(Brushes.White,4*dpi),frame,pad,pad);
                dc.DrawRoundedRectangle(null,new Pen(accent,2*dpi),frame,pad,pad);
                dc.Pop();
                dc.DrawEllipse(accent,new Pen(Brushes.White,1.5*dpi),badge,radius,radius);
                dc.DrawText(label,new Point(badge.X-label.Width/2,badge.Y-label.Height/2));
                dc.Pop();
            }
            if(SetWindowPos(source.Handle,IntPtr.Zero,x,y,w,h,ShowWithoutActivation))
            {
                visible=true;
                last=next;
            }
            else Hide();
        }
        public void Hide()
        {
            if(visible && source!=null && !source.IsDisposed)ShowWindow(source.Handle,0);
            visible=false;
        }
        public void Dispose()
        {
            Hide();
            source?.Dispose();
            source=null;
        }
    }
}
