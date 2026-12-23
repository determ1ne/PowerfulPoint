using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Windows.Interop;
using System.Windows.Threading;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Shapes;

namespace PowerfulPoint
{
    internal sealed partial class ColorWindow
    {
        string selection,reason;
        int count,rgb;
        int? current;
        double degrees,saturation,light,sv,value;
        enum ColorModel {RGB,HSL,OKLCH}
        ColorModel mode;
        double okLight,okChroma,okHue;
        bool syncing,picking,mapped,valid=true;

        static Color ColorOf(int code)=>Color.FromRgb((byte)(code>>16),(byte)(code>>8),(byte)code);
        internal static Brush Paint(int rgb)=>new SolidColorBrush(ColorOf(rgb));
        static Brush Gradient(Func<double,int> at,int steps)
        {
            var gradient=new LinearGradientBrush{StartPoint=new Point(0,.5),EndPoint=new Point(1,.5)};
            for(int i=0;i<=steps;i++)
            {
                double t=(double)i/steps;
                gradient.GradientStops.Add(new GradientStop(ColorOf(at(t)),t));
            }
            gradient.Freeze();
            return gradient;
        }

        // Office may repeat an identical snapshot during a drag or a partial HEX edit.
        public void Follow(Snapshot state)
        {
            var code=state.CommonStyle(Command);
            bool changed=selection!=state.Key || current!=code;
            selection=state.Key;
            current=code;
            count=state.Count;
            reason=state.Reason(Tool.Find(Command));
            if(changed)
            {
                if(picking || pressedPicker)EndPicking(null);
                if(!code.HasValue)original.SetResourceReference(Border.BackgroundProperty,"Line");
                else original.Background=code==ColorMath.None?NoColor:Paint(code.Value);
                original.ToolTip=Tip(!code.HasValue?"无统一纯色":code<0?"未设置颜色":"当前颜色 #"+ColorMath.Hex(code.Value));
                FromRgb(code>=0?code.Value:rgb);
                if(library.Active==null)GeneratePalette(rgb);
            }
            UpdateStatus();
        }

        void UpdateStatus()
        {
            useSeed.IsEnabled=valid && !picking;
            noneButton.IsEnabled=reason==null;
            applyButton.IsEnabled=reason==null && valid;
            string message=$"已选 {count} 个对象";
            if(!current.HasValue)message+=" · 无统一纯色";
            else if(current==ColorMath.None)message+=Command=="fillColor"?" · 无填充":" · 无轮廓";
            if(mapped && mode==ColorModel.OKLCH)message="超出 sRGB，已降低彩度";
            if(!valid)message="请检查颜色数值";
            if(reason!=null)message=reason;
            if(picking)message=pressedPicker?"松开取色，Esc 取消":"单击取色，Esc 取消";
            if(status.Text==message)return;
            status.Text=message;
            status.ToolTip=Tip(message);
        }
        void Commit(int color)
        {
            if(reason!=null)return;
            if(color>=0 && (rgb!=color || !valid))FromRgb(color);
            apply(selection,color);
            // A successful edit is reflected by the refreshed PowerPoint selection.
            if(current!=color || color<0 || reason!=null)return;
            recent.Remove(color);
            recent.Insert(0,color);
            if(recent.Count>12)recent.RemoveAt(12);
            RefreshRecent();
        }

        ScreenPicker screenPicker;
        bool pressedPicker;
        Point pressPoint;
        int beforePick;
        double beforeHue;

        void PressPicker(object sender,MouseButtonEventArgs e)
        {
            e.Handled=true;
            if(picking)return;
            ((Button)sender).Focus();
            pressPoint=e.GetPosition(this);
            pressedPicker=CaptureMouse();
        }

        void MovePicker(object sender,MouseEventArgs e)
        {
            if(!pressedPicker || picking || e.LeftButton!=MouseButtonState.Pressed)return;
            var delta=e.GetPosition(this)-pressPoint;
            if(Math.Abs(delta.X)>=SystemParameters.MinimumHorizontalDragDistance ||
                Math.Abs(delta.Y)>=SystemParameters.MinimumVerticalDragDistance)BeginPicking(true);
        }

        void ReleasePicker(object sender,MouseButtonEventArgs e)
        {
            if(!pressedPicker)return;
            e.Handled=true;
            if(picking)screenPicker.SampleLive(true);
            else
            {
                pressedPicker=false;
                ReleaseMouseCapture();
                BeginPicking(false);
            }
        }

        void BeginPicking(bool drag)
        {
            if(picking)return;
            focusDelay.Stop();
            beforePick=rgb;
            beforeHue=degrees;
            picking=true;
            Cursor=Cursors.Cross;
            ForceCursor=true;
            UpdateStatus();
            try
            {
                var handle=new System.Windows.Interop.WindowInteropHelper(this).Handle;
                screenPicker=new ScreenPicker(handle,code=>{if(rgb!=code)FromRgb(code);},EndPicking);
                screenPicker.Start(drag);
            }
            catch(Exception ex) when(ex is ArgumentException || ex is InvalidOperationException ||
                ex is System.Runtime.InteropServices.ExternalException || ex is OutOfMemoryException)
            {
                EndPicking(null);
                status.Text="无法读取屏幕颜色";
            }
        }
        void EndPicking(int? color)
        {
            bool restore=picking;
            bool returnToEditor=!color.HasValue && screenPicker?.HasFocus==true;
            pressedPicker=picking=false;
            ForceCursor=false;
            ClearValue(CursorProperty);
            if(IsMouseCaptured)ReleaseMouseCapture();
            screenPicker?.Dispose();
            screenPicker=null;
            if(!restore)return;
            degrees=beforeHue;
            FromRgb(color??beforePick);
            if(!color.HasValue)
            {
                if(returnToEditor && IsVisible)Activate();
                return;
            }
            GeneratePalette(rgb);
            // Wait until WinForms has finished releasing the mouse and closing
            // the sampling surfaces before returning focus to the document.
            if(new WindowInteropHelper(this).Owner==IntPtr.Zero)return;
            foregroundAtPick=GetForegroundWindow();
            focusDelay.Start();
        }

        IntPtr foregroundAtPick;
        readonly DispatcherTimer focusDelay=new DispatcherTimer{Interval=TimeSpan.FromMilliseconds(130)};
        [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr hwnd);
        [DllImport("user32.dll")] static extern bool IsIconic(IntPtr hwnd);
        [DllImport("user32.dll")] static extern bool IsWindowEnabled(IntPtr hwnd);

        void RestoreOwnerFocus(object sender,EventArgs e)
        {
            focusDelay.Stop();
            if(!IsVisible || picking || pressedPicker)return;
            var window=new WindowInteropHelper(this);
            var foreground=GetForegroundWindow();
            // A new window activated by the user takes precedence.
            var owner=window.Owner;
            if(foreground==owner || (foreground!=IntPtr.Zero && foreground!=window.Handle && foreground!=foregroundAtPick))return;
            if(IsWindowEnabled(owner) && !IsIconic(owner))SetForegroundWindow(owner);
        }

        static void TrackMouse(FrameworkElement control,Action<Point> update)
        {
            control.PreviewMouseLeftButtonDown+=(o,e)=>{
                control.Focus();
                control.CaptureMouse();
                update(e.GetPosition(control));
                e.Handled=true;
            };
            control.MouseMove+=(o,e)=>{
                if(control.IsMouseCaptured && e.LeftButton==MouseButtonState.Pressed)update(e.GetPosition(control));
            };
            control.PreviewMouseLeftButtonUp+=(o,e)=>{
                if(!control.IsMouseCaptured)return;
                control.ReleaseMouseCapture();
                e.Handled=true;
            };
        }
        static double Fraction(double n)=>Math.Max(0,Math.Min(1,n));
        Slider Slider(string name,int maximum)
        {
            var slider=new Slider{Style=(Style)Resources["ColorSlider"],Minimum=0,Maximum=maximum,
                TickFrequency=1,IsSnapToTickEnabled=true,SmallChange=1,LargeChange=10,Cursor=Cursors.Hand};
            AutomationProperties.SetName(slider,name);
            TrackMouse(slider,p=>{
                double raw=slider.Maximum*Fraction((p.X-7.5)/Math.Max(1,slider.ActualWidth-15));
                slider.Value=Math.Round(raw/slider.TickFrequency)*slider.TickFrequency;
            });
            return slider;
        }
        void BuildField()
        {
            field.Children.Add(new Border{Background=new LinearGradientBrush(Colors.White,Color.FromArgb(0,255,255,255),0)});
            field.Children.Add(new Border{Background=new LinearGradientBrush(Color.FromArgb(0,0,0,0),Colors.Black,90)});
            marker.Children.Add(new Ellipse{Stroke=Brushes.Black,Opacity=.65,StrokeThickness=4});
            marker.Children.Add(new Ellipse{Stroke=Brushes.White,StrokeThickness=2,Margin=new Thickness(1)});
            marker.RenderTransform=position;
            marker.VerticalAlignment=VerticalAlignment.Top;
            marker.HorizontalAlignment=HorizontalAlignment.Left;
            field.Children.Add(marker);
            field.SizeChanged+=(o,e)=>MoveMarker();
            TrackMouse(field,p=>FromField(degrees,Fraction(p.X/field.ActualWidth),1-Fraction(p.Y/field.ActualHeight)));
        }
        void MoveMarker()
        {
            position.X=sv*field.ActualWidth-marker.Width/2;
            position.Y=(1-value)*field.ActualHeight-marker.Height/2;
        }

        void Mode(ColorModel model)
        {
            mode=model;
            bool ok=mode==ColorModel.OKLCH;
            rgbButton.SetResourceReference(BackgroundProperty,mode==ColorModel.RGB?"Choice":"Surface");
            hslButton.SetResourceReference(BackgroundProperty,mode==ColorModel.HSL?"Choice":"Surface");
            oklchButton.SetResourceReference(BackgroundProperty,ok?"Choice":"Surface");
            string[] names=ok?new[]{"感知明度 (%)","彩度","色相 (°)"}:
                mode==ColorModel.HSL?new[]{"色相 (°)","饱和度 (%)","亮度 (%)"}:new[]{"红","绿","蓝"};
            string[] captions=ok?new[]{"L%","C","H°"}:mode==ColorModel.HSL?new[]{"H","S","L"}:new[]{"R","G","B"};
            double[] limits=ok?new[]{100,.4,360}:mode==ColorModel.HSL?new[]{360d,100,100}:new[]{255d,255,255};
            syncing=true;
            for(int i=0;i<3;i++)
            {
                labels[i].Text=captions[i];
                labels[i].Width=ok?25:19;
                numbers[i].MaxLength=ok?5:3;
                var ch=channels[i];
                ch.Maximum=limits[i];
                ch.SmallChange=ch.TickFrequency=ok?(i==1?.001:.1):1;
                ch.LargeChange=ok?(i==1?.01:1):10;
                string help=names[i]+"   0–"+limits[i].ToString(CultureInfo.InvariantCulture);
                numbers[i].ToolTip=Tip(help);
                AutomationProperties.SetName(numbers[i],help);
                AutomationProperties.SetName(ch,help);
            }
            syncing=false;
            Render();
        }

        bool ReadChannel(string text,int index,out double number)
        {
            number=0;
            if(mode!=ColorModel.OKLCH)
            {
                if(!int.TryParse(text,out int integer))return false;
                number=integer;
            }
            else
            {
                string value=text.Replace(',','.');
                int dot=value.IndexOf('.');
                if(dot>=0 && value.Length-dot-1>(index==1?3:1))return false;
                if(!double.TryParse(value,NumberStyles.AllowDecimalPoint,CultureInfo.InvariantCulture,out number))return false;
            }
            return number>=0 && number<=channels[index].Maximum;
        }

        void Edit(TextBox box,int index)
        {
            if(syncing)return;
            if(index<0)
            {
                if(ColorMath.Parse(box.Text,out int color)){FromRgb(color,box);GeneratePalette(rgb);return;}
            }
            else if(ReadChannel(box.Text,index,out double n))
            {
                ChangeChannel(index,n,box);
                return;
            }
            valid=false;
            UpdateStatus();
        }

        void SyncOklch()
        {
            (okLight,okChroma,okHue)=Oklch.Coordinates(rgb,okHue);
            mapped=false;
        }
        void FromRgb(int color,TextBox editing=null)
        {
            rgb=color;
            (degrees,saturation,light,sv,value)=ColorMath.Components(rgb,degrees);
            SyncOklch();
            Render(editing);
        }
        // Retain the control coordinates at black, white and grey, where a
        // trip through an 8-bit RGB value would discard hue or saturation.
        void FromField(double h,double s,double v)
        {
            degrees=h;sv=s;value=v;
            rgb=ColorMath.Hsv(h,s,v);
            light=v*(1-s/2);
            saturation=light==0 || light==1?0:(v-light)/Math.Min(light,1-light);
            SyncOklch();
            Render();
            GeneratePalette(rgb);
        }
        int WithChannel(int i,int n)
        {
            int offset=(2-i)*8;
            return (rgb&~(255<<offset))|(n<<offset);
        }
        void ChangeChannel(int index,double n,TextBox editing)
        {
            if(mode==ColorModel.RGB)
            {
                FromRgb(WithChannel(index,(int)Math.Round(n)),editing);
            }
            else if(mode==ColorModel.HSL)
            {
                if(index==0)degrees=n;
                if(index==1)saturation=n/100d;
                if(index==2)light=n/100d;
                rgb=ColorMath.Hsl(degrees,saturation,light);
                value=light+saturation*Math.Min(light,1-light);
                sv=value==0?0:2*(1-light/value);
                SyncOklch();
                Render(editing);
            }
            else
            {
                // Keep the requested coordinates while dragging through grey
                // or an out-of-gamut color. Only the preview is mapped to sRGB.
                if(index==0)okLight=n/100;
                if(index==1)okChroma=n;
                if(index==2)okHue=n;
                rgb=Oklch.Tone(okLight,okChroma,okHue,out mapped);
                (degrees,saturation,light,sv,value)=ColorMath.Components(rgb,degrees);
                Render(editing);
            }
            GeneratePalette(rgb);
        }

        (double number,Brush track) Channel(int i)
        {
            if(mode==ColorModel.RGB)
                return (ColorMath.Channel(rgb,i),Gradient(t=>WithChannel(i,(int)(t*255)),1));
            if(mode==ColorModel.HSL)
            {
                if(i==0)return (degrees,Rainbow);
                if(i==1)return (saturation*100,Gradient(t=>ColorMath.Hsl(degrees,t,light),1));
                return (light*100,Gradient(t=>ColorMath.Hsl(degrees,saturation,t),2));
            }
            if(i==0)return (okLight*100,Gradient(t=>Oklch.Tone(t,okChroma,okHue),16));
            if(i==1)return (okChroma,Gradient(t=>Oklch.Tone(okLight,t*.4,okHue),12));
            return (okHue,Gradient(t=>Oklch.Tone(okLight,okChroma,t*360),24));
        }

        void Render(TextBox editing=null)
        {
            syncing=true;
            try
            {
                valid=true;
                if(editing!=hex)hex.Text="#"+ColorMath.Hex(rgb);
                sample.Background=Paint(rgb);
                field.Background=Paint(ColorMath.Hsv(degrees,1,1));
                hue.Value=Math.Round(degrees);
                MoveMarker();
                for(int i=0;i<3;i++)
                {
                    var (number,track)=Channel(i);
                    int precision=mode==ColorModel.OKLCH?(i==1?3:1):0;
                    double rounded=Math.Round(number,precision);
                    if(editing!=numbers[i])numbers[i].Text=rounded.ToString("F"+precision,CultureInfo.InvariantCulture);
                    channels[i].Value=rounded;
                    channels[i].Background=track;
                }
                UpdateStatus();
            }
            finally{syncing=false;}
        }
    }
}
