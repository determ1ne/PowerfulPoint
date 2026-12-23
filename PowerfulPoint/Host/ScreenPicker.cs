using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace PowerfulPoint
{
    // A tap selects from a desktop snapshot. While dragging, Windows keeps
    // delivering the held button to its owner even over a different application.
    internal sealed class ScreenPicker:IDisposable,IWin32Window
    {
        readonly Action<int> preview;
        readonly Action<int?> finish;
        readonly List<Surface> surfaces=new List<Surface>();
        readonly Lens lens=new Lens();
        readonly Timer timer=new Timer{Interval=33};
        Bitmap liveTile;
        bool disposed;
        public IntPtr Handle {get;}
        public bool HasFocus=>surfaces.Any(s=>s.ContainsFocus);

        public ScreenPicker(IntPtr owner,Action<int> preview,Action<int?> finish)
        {
            Handle=owner;
            this.preview=preview;
            this.finish=finish;
        }

        public void Start(bool dragging)
        {
            if(dragging)
            {
                liveTile=new Bitmap(11,11,PixelFormat.Format32bppRgb);
                timer.Tick+=(o,e)=>SampleLive(false);
                timer.Start();
                SampleLive(false);
                return;
            }
            // Capture all screens before showing anything. Retain the images
            // only until this pick ends. Coordinates stay in device pixels.
            Point point=Cursor.Position;
            foreach(var screen in Screen.AllScreens.OrderBy(s=>s.Bounds.Contains(point)))
                surfaces.Add(new Surface(this,screen.Bounds));
            foreach(var surface in surfaces)surface.Show(this);
            var active=surfaces.Last();
            active.Preview(point);
            active.Activate();
            active.Focus();
        }

        void ShowSample(Point point,Bitmap image,Point local)
        {
            var color=image.GetPixel(local.X,local.Y);
            int code=ColorMath.Rgb(color.R,color.G,color.B);
            lens.Display(point,image,local,color);
            preview(code);
        }

        public void SampleLive(bool confirm)=>SampleAt(Cursor.Position,confirm);
        void SampleAt(Point point,bool confirm)
        {
            if(disposed)return;
            if(lens.IsHandleCreated && lens.Bounds.Contains(point))lens.Conceal();
            try
            {
                using(var g=Graphics.FromImage(liveTile))
                    g.CopyFromScreen(point.X-5,point.Y-5,0,0,liveTile.Size);
            }
            catch(ExternalException){finish(null);return;}
            if(!confirm){ShowSample(point,liveTile,new Point(5,5));return;}
            var color=liveTile.GetPixel(5,5);
            finish(ColorMath.Rgb(color.R,color.G,color.B));
        }

        public void Dispose()
        {
            if(disposed)return;
            disposed=true;
            timer.Stop();
            timer.Dispose();
            liveTile?.Dispose();
            lens.Dispose();
            foreach(var surface in surfaces)surface.Dispose();
        }

        sealed class Surface:Form
        {
            readonly ScreenPicker picker;
            readonly Bitmap image;
            readonly Rectangle screen;
            public Surface(ScreenPicker picker,Rectangle screen)
            {
                this.picker=picker;
                this.screen=screen;
                Text="PowerfulPoint 屏幕取色";
                StartPosition=FormStartPosition.Manual;
                FormBorderStyle=FormBorderStyle.None;
                AutoScaleMode=AutoScaleMode.None;
                ShowInTaskbar=false;
                TopMost=true;
                Cursor=Cursors.Cross;
                Bounds=screen;
                image=new Bitmap(screen.Width,screen.Height,PixelFormat.Format32bppRgb);
                try
                {
                    using(var g=Graphics.FromImage(image))g.CopyFromScreen(screen.Location,Point.Empty,screen.Size);
                }
                catch{image.Dispose();throw;}
                Shown+=(o,e)=>Bounds=screen;
                MouseMove+=(o,e)=>Preview(PointToScreen(e.Location));
                MouseUp+=(o,e)=>{
                    if(e.Button!=MouseButtons.Left){picker.finish(null);return;}
                    Point p=Local(PointToScreen(e.Location));
                    var c=image.GetPixel(p.X,p.Y);
                    picker.finish(ColorMath.Rgb(c.R,c.G,c.B));
                };
                KeyDown+=(o,e)=>{
                    if(e.KeyCode==Keys.Escape){e.Handled=true;picker.finish(null);}
                };
                FormClosing+=(o,e)=>{if(!picker.disposed)picker.finish(null);};
                Deactivate+=(o,e)=>{
                    if(picker.disposed || !IsHandleCreated)return;
                    BeginInvoke(new Action(()=>{
                        if(!picker.disposed && !picker.surfaces.Any(s=>s.ContainsFocus))picker.finish(null);
                    }));
                };
            }
            Point Local(Point p)=>new Point(Math.Max(0,Math.Min(image.Width-1,p.X-screen.Left)),
                Math.Max(0,Math.Min(image.Height-1,p.Y-screen.Top)));
            public void Preview(Point point)=>picker.ShowSample(point,image,Local(point));
            protected override void OnPaintBackground(PaintEventArgs e)=>e.Graphics.DrawImageUnscaled(image,0,0);
            protected override void Dispose(bool disposing)
            {
                if(disposing)image?.Dispose();
                base.Dispose(disposing);
            }
        }

        sealed class Lens:Form
        {
            readonly Bitmap tile=new Bitmap(11,11,PixelFormat.Format32bppRgb);
            Color color;
            public Lens()
            {
                FormBorderStyle=FormBorderStyle.None;
                AutoScaleMode=AutoScaleMode.None;
                ShowInTaskbar=false;
                TopMost=true;
                StartPosition=FormStartPosition.Manual;
                DoubleBuffered=true;
                ClientSize=new Size(202,92);
            }
            [DllImport("user32.dll")]
            static extern bool SetWindowPos(IntPtr hwnd,IntPtr after,int x,int y,int w,int h,int flags);
            public void Conceal()=>SetWindowPos(Handle,IntPtr.Zero,0,0,0,0,0x97); // Hide without activation
            protected override CreateParams CreateParams
            {
                get
                {
                    var cp=base.CreateParams;
                    cp.ExStyle|=0x08000000|0x80|0x20; // No activate, tool window, transparent
                    return cp;
                }
            }
            protected override void WndProc(ref Message m)
            {
                if(m.Msg==0x84){m.Result=new IntPtr(-1);return;} // HTTRANSPARENT
                base.WndProc(ref m);
            }
            public void Display(Point point,Bitmap image,Point local,Color sample)
            {
                color=sample;
                using(var g=Graphics.FromImage(tile))
                {
                    g.Clear(Color.DimGray);
                    var src=Rectangle.Intersect(new Rectangle(local.X-5,local.Y-5,11,11),
                        new Rectangle(Point.Empty,image.Size));
                    g.DrawImage(image,new Rectangle(src.X-local.X+5,src.Y-local.Y+5,src.Width,src.Height),
                        src,GraphicsUnit.Pixel);
                }
                var bounds=Screen.FromPoint(point).Bounds;
                int x=point.X+20,y=point.Y+20;
                if(x+Width>bounds.Right)x=point.X-Width-20;
                if(y+Height>bounds.Bottom)y=point.Y-Height-20;
                // Keep focus and capture with the picker, never the magnifier.
                SetWindowPos(Handle,new IntPtr(-1),x,y,Width,Height,0x50);
                Invalidate();
            }
            protected override void OnPaint(PaintEventArgs e)
            {
                var g=e.Graphics;
                g.Clear(Color.FromArgb(31,32,36));
                g.InterpolationMode=InterpolationMode.NearestNeighbor;
                g.PixelOffsetMode=PixelOffsetMode.Half;
                g.DrawImage(tile,new Rectangle(8,8,77,77),0,0,11,11,GraphicsUnit.Pixel);
                g.DrawRectangle(Pens.Black,41,41,10,10);
                g.DrawRectangle(Pens.White,42,42,8,8);
                using(var swatch=new SolidBrush(color))g.FillRectangle(swatch,94,8,99,19);
                using(var font=new Font("Microsoft YaHei UI",13,FontStyle.Regular,GraphicsUnit.Pixel))
                {
                    g.DrawString("#"+ColorMath.Hex(ColorMath.Rgb(color.R,color.G,color.B)),font,Brushes.White,92,28);
                    g.DrawString($"{color.R}  {color.G}  {color.B}",font,Brushes.White,92,47);
                    g.DrawString("Esc 取消",font,Brushes.LightGray,92,66);
                }
                g.DrawRectangle(Pens.Gray,0,0,Width-1,Height-1);
            }
            protected override void Dispose(bool disposing)
            {
                if(disposing)tile?.Dispose();
                base.Dispose(disposing);
            }
        }
    }
}
