using System;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Effects;

namespace PowerfulPoint
{
    // A single, modeless editor belongs to the presentation window that opened it.
    internal sealed partial class ColorWindow:Window
    {
        public string Command {get;}
        readonly Action<string,int> apply;
        readonly TextBox hex=new TextBox();
        readonly TextBox[] numbers=new TextBox[3];
        readonly TextBlock[] labels=new TextBlock[3];
        readonly Slider[] channels=new Slider[3];
        readonly Border original=new Border(),sample=new Border();
        readonly Grid field=new Grid{Height=100,ClipToBounds=true,Cursor=Cursors.Cross};
        readonly Grid marker=new Grid{Width=14,Height=14,IsHitTestVisible=false};
        readonly TranslateTransform position=new TranslateTransform();
        readonly TextBlock status=new TextBlock{VerticalAlignment=VerticalAlignment.Center,TextTrimming=TextTrimming.CharacterEllipsis};
        readonly Button rgbButton,hslButton,oklchButton,applyButton,noneButton;
        readonly Slider hue;
        readonly UniformGrid history=new UniformGrid{Columns=12,Rows=1,Height=22};
        static readonly List<int> recent=new List<int>();
        static readonly Brush Rainbow=Gradient(t=>ColorMath.Hsv(t*360,1,1),6);
        internal static readonly Brush NoColor=new LinearGradientBrush(
            new GradientStopCollection{new GradientStop(Colors.White,.44),new GradientStop(Colors.Crimson,.45),
                new GradientStop(Colors.Crimson,.55),new GradientStop(Colors.White,.56)},45);

        public ColorWindow(ResourceDictionary resources,string command,Action<string,int> apply,PaletteLibrary palettes)
        {
            Resources.MergedDictionaries.Add(resources);
            library=palettes;
            Command=command;
            this.apply=apply;
            Title=Tool.Find(command).Name;
            Width=312;
            SizeToContent=SizeToContent.Height;
            WindowStyle=WindowStyle.None;
            AllowsTransparency=true;
            ResizeMode=ResizeMode.NoResize;
            ShowInTaskbar=false;
            Background=Brushes.Transparent;
            FontFamily=new FontFamily("Microsoft YaHei UI");
            FontSize=12;
            UseLayoutRounding=true;
            TextOptions.SetTextFormattingMode(this,TextFormattingMode.Display);
            SetResourceReference(ForegroundProperty,"Ink");
            var body=new StackPanel{Margin=new Thickness(14,0,14,12)};
            var scroll=new ScrollViewer{VerticalScrollBarVisibility=ScrollBarVisibility.Auto,
                Template=(ControlTemplate)Resources["PaneScroll"],Content=body};
            var surface=new Grid();
            var shadow=new Border{CornerRadius=new CornerRadius(9),Margin=new Thickness(1),
                Effect=new DropShadowEffect{BlurRadius=16,ShadowDepth=2,Opacity=.22}};
            shadow.SetResourceReference(Border.BackgroundProperty,"Card");
            surface.Children.Add(shadow);
            scroll.Background=Brushes.Transparent;
            surface.Children.Add(scroll);
            var card=new Border{Margin=new Thickness(10),BorderThickness=new Thickness(1),CornerRadius=new CornerRadius(10),
                Child=surface};
            card.SetResourceReference(Border.BackgroundProperty,"Card");
            card.SetResourceReference(Border.BorderBrushProperty,"Rule");
            Content=card;
            var header=new DockPanel{Height=38,Background=Brushes.Transparent};
            var close=Button("×","关闭",Close);
            close.FontSize=18;
            DockPanel.SetDock(close,Dock.Right);
            header.Children.Add(close);
            var title=Label(Title);
            title.FontSize=14;
            header.Children.Add(title);
            header.MouseLeftButtonDown+=(o,e)=>{if(e.LeftButton==MouseButtonState.Pressed)DragMove();};
            body.Children.Add(header);

            var preview=new DockPanel{Height=32};
            var chips=new UniformGrid{Columns=2,Width=62,Margin=new Thickness(0,1,8,1)};
            original.CornerRadius=new CornerRadius(5,0,0,5);
            sample.CornerRadius=new CornerRadius(0,5,5,0);
            original.ToolTip=Tip("当前颜色");
            sample.ToolTip=Tip("待应用颜色");
            foreach(var chip in new[]{original,sample})
            {
                chip.BorderBrush=new SolidColorBrush(Color.FromArgb(50,100,100,100));
                chip.BorderThickness=new Thickness(1);
                chips.Children.Add(chip);
            }
            preview.Children.Add(chips);
            string none=command=="fillColor"?"无填充":"无轮廓";
            noneButton=Button(none,none,()=>Commit(ColorMath.None));
            noneButton.Width=62;
            noneButton.Margin=new Thickness(8,0,0,0);
            noneButton.SetResourceReference(BackgroundProperty,"ToolFace");
            DockPanel.SetDock(noneButton,Dock.Right);
            preview.Children.Add(noneButton);
            var picker=Button(Icons.Draw("eyedropper"),"屏幕取色 · 单击后选点，或按住拖动实时取色，Esc 取消",()=>BeginPicking(false));
            picker.Width=26;
            picker.Margin=new Thickness(4,0,0,0);
            DockPanel.SetDock(picker,Dock.Right);
            preview.Children.Add(picker);
            picker.PreviewMouseLeftButtonDown+=PressPicker;
            PreviewMouseMove+=MovePicker;
            PreviewMouseLeftButtonUp+=ReleasePicker;
            PreviewMouseRightButtonDown+=(o,e)=>{if(pressedPicker){EndPicking(null);e.Handled=true;}};
            LostMouseCapture+=(o,e)=>{if(pressedPicker && !IsMouseCaptured)EndPicking(null);};
            focusDelay.Tick+=RestoreOwnerFocus;
            PreviewMouseDown+=(o,e)=>focusDelay.Stop();
            PreviewKeyDown+=(o,e)=>focusDelay.Stop();
            Closed+=(o,e)=>{focusDelay.Stop();EndPicking(null);};
            hex.MaxLength=7;
            hex.CharacterCasing=CharacterCasing.Upper;
            preview.Children.Add(Input(hex,"十六进制颜色"));
            hex.TextChanged+=(o,e)=>Edit(hex,-1);
            body.Children.Add(preview);

            var recentBar=new DockPanel{Height=32,Margin=new Thickness(0,4,0,0)};
            var clear=Button("清空","清空最近使用的颜色",()=>{recent.Clear();RefreshRecent();});
            clear.Width=36;
            clear.SetResourceReference(ForegroundProperty,"Muted");
            DockPanel.SetDock(clear,Dock.Right);
            recentBar.Children.Add(clear);
            recentBar.Children.Add(Label("最近使用"));
            body.Children.Add(recentBar);
            body.Children.Add(history);
            Activated+=(o,e)=>RefreshRecent();
            RefreshRecent();
            var swatches=new UniformGrid{Rows=5,Columns=12};
            foreach(int grey in new[]{255,242,222,200,175,150,122,96,74,50,27,0})
                swatches.Children.Add(Swatch(ColorMath.Rgb(grey,grey,grey)));
            foreach(double light in new[]{.87,.66,.48,.31})
                foreach(int angle in new[]{0,21,41,53,84,142,172,192,210,233,271,324})
                    swatches.Children.Add(Swatch(ColorMath.Hsl(angle,.78,light)));
            BuildPalettes(body,swatches);
            body.Children.Add(Label("自定义",32));
            BuildField();
            body.Children.Add(field);
            hue=Slider("色相",360);
            hue.Margin=new Thickness(0,3,0,1);
            hue.Background=Rainbow;
            hue.ValueChanged+=(o,e)=>{if(!syncing)FromField(hue.Value,sv,value);};
            body.Children.Add(hue);

            var modes=new UniformGrid{Columns=3,Height=28,
                Margin=new Thickness(0,3,0,3)};
            rgbButton=Button("RGB","红、绿、蓝",()=>Mode(ColorModel.RGB));
            hslButton=Button("HSL","色相、饱和度、亮度",()=>Mode(ColorModel.HSL));
            oklchButton=Button("OKLCH","感知明度、彩度、色相",()=>Mode(ColorModel.OKLCH));
            modes.Children.Add(rgbButton);modes.Children.Add(hslButton);modes.Children.Add(oklchButton);
            body.Children.Add(modes);
            for(int i=0;i<3;i++)
            {
                int index=i;
                var row=new DockPanel{Height=31};
                labels[i]=Label("");
                labels[i].Width=19;
                row.Children.Add(labels[i]);
                var number=numbers[i]=new TextBox();
                var box=Input(number,"");
                box.Height=27;box.Width=56;box.Margin=new Thickness(6,0,0,0);
                DockPanel.SetDock(box,Dock.Right);
                row.Children.Add(box);
                number.TextChanged+=(o,e)=>Edit(number,index);
                var slider=channels[i]=Slider("",255);
                slider.ValueChanged+=(o,e)=>{if(!syncing)ChangeChannel(index,slider.Value,null);};
                row.Children.Add(slider);
                body.Children.Add(row);
            }
            var footer=new DockPanel{Margin=new Thickness(0,10,0,0),Height=32};
            applyButton=Button("应用","应用到选中对象",()=>Commit(rgb));
            applyButton.Width=80;
            applyButton.FontWeight=FontWeights.SemiBold;
            applyButton.Style=(Style)Resources["ApplyColor"];
            DockPanel.SetDock(applyButton,Dock.Right);
            footer.Children.Add(applyButton);
            status.SetResourceReference(TextBlock.ForegroundProperty,"Muted");
            footer.Children.Add(status);
            body.Children.Add(footer);
            PreviewKeyDown+=(o,e)=>{
                if(e.Key==Key.Escape)
                {
                    if(picking || pressedPicker)EndPicking(null);
                    else if(paletteEdit.Visibility==Visibility.Visible)ShowPalettePage(palettePage);
                    else Close();
                    e.Handled=true;
                }
                else if(e.Key==Key.Enter && e.OriginalSource==paletteName){ConfirmPalette();e.Handled=true;}
                else if(e.Key==Key.Enter && e.OriginalSource is TextBox)
                {
                    if(applyButton.IsEnabled)Commit(rgb);
                    e.Handled=true;
                }
            };
            Mode(ColorModel.RGB);
            FromRgb(library.Active?.Seed??0xc44822);
            DisplayPalette(library.Active??new Palette(rgb));
        }

        ToolTip Tip(string text)=>new ToolTip{Content=text,Style=(Style)Resources["PaneTip"]};
        static TextBlock Label(string text,double height=double.NaN)=>new TextBlock{
            Text=text,VerticalAlignment=VerticalAlignment.Center,Height=height,
            Padding=new Thickness(0,double.IsNaN(height)?0:7,0,0),FontWeight=FontWeights.SemiBold};

        Button Button(object content,string name,Action click)
        {
            var b=new Button{Content=content,ToolTip=Tip(name),Style=(Style)Resources[typeof(Button)]};
            AutomationProperties.SetName(b,name);
            if(click!=null)b.Click+=(o,e)=>click();
            return b;
        }
        Border Input(TextBox input,string name)
        {
            AutomationProperties.SetName(input,name);
            input.SetResourceReference(ForegroundProperty,"Ink");
            input.SetResourceReference(TextBox.CaretBrushProperty,"Ink");
            input.FontSize=13;
            input.TextAlignment=TextAlignment.Center;
            input.PreviewMouseLeftButtonDown+=(o,e)=>{
                if(!input.IsKeyboardFocusWithin){input.Focus();e.Handled=true;}
            };
            input.GotKeyboardFocus+=(o,e)=>input.SelectAll();
            if(input!=paletteName)input.LostKeyboardFocus+=(o,e)=>{if(!syncing && valid)Render();};
            var border=new Border{BorderThickness=new Thickness(1),CornerRadius=new CornerRadius(5),Child=input};
            border.SetResourceReference(Border.BorderBrushProperty,"Rule");
            border.SetResourceReference(Border.BackgroundProperty,"Surface");
            return border;
        }

        Button Swatch(int color,bool derived=false)
        {
            var outline=new SolidColorBrush(Color.FromArgb(32,80,80,80));
            var chip=new Border{Background=Paint(color),CornerRadius=new CornerRadius(2),
                BorderBrush=outline,BorderThickness=new Thickness(.5)};
            var b=Button(chip,"#"+ColorMath.Hex(color),null);
            b.Tag=color;
            b.Click+=(o,e)=>{
                int code=(int)b.Tag;
                if(!derived)GeneratePalette(code);
                Commit(code);
            };
            b.MinWidth=b.MinHeight=0;
            b.Cursor=Cursors.Hand;
            b.SizeChanged+=(o,e)=>{chip.Width=Math.Max(0,b.ActualWidth-3);chip.Height=Math.Max(0,b.ActualHeight-3);};
            b.MouseEnter+=(o,e)=>chip.SetResourceReference(Border.BorderBrushProperty,"Ink");
            b.MouseLeave+=(o,e)=>chip.BorderBrush=outline;
            return b;
        }
        void RefreshRecent()
        {
            history.Children.Clear();
            foreach(int color in recent)
            {
                var b=Swatch(color);
                string tip="#"+ColorMath.Hex(color)+" · 右键移除";
                b.ToolTip=Tip(tip);
                AutomationProperties.SetHelpText(b,"右键或按 Delete 从最近使用中移除");
                void Remove()
                {
                    if(recent.Remove(color))RefreshRecent();
                }
                b.MouseRightButtonUp+=(o,e)=>{e.Handled=true;Remove();};
                b.PreviewKeyDown+=(o,e)=>{
                    if(e.Key==Key.Delete){e.Handled=true;Remove();}
                };
                history.Children.Add(b);
            }
            for(int i=recent.Count;i<12;i++)
            {
                var empty=new Border{CornerRadius=new CornerRadius(3),Margin=new Thickness(1.5)};
                empty.SetResourceReference(Border.BackgroundProperty,"ToolFace");
                history.Children.Add(empty);
            }
        }

        public void PlaceNear(FrameworkElement pane,FrameworkElement source)
        {
            var point=source.PointToScreen(new Point());
            var corner=pane.PointToScreen(new Point());
            var bounds=System.Windows.Forms.Screen.FromPoint(new System.Drawing.Point((int)point.X,(int)point.Y)).WorkingArea;
            var dpi=VisualTreeHelper.GetDpi(source);
            MaxHeight=bounds.Height/dpi.DpiScaleY;
            ((FrameworkElement)Content).Measure(new Size(Width,MaxHeight));
            double h=((FrameworkElement)Content).DesiredSize.Height;
            double x=corner.X/dpi.DpiScaleX-Width;
            if(x<bounds.Left/dpi.DpiScaleX)x=corner.X/dpi.DpiScaleX+pane.ActualWidth;
            Left=Math.Max(bounds.Left/dpi.DpiScaleX,Math.Min(x,bounds.Right/dpi.DpiScaleX-Width));
            double bottom=Math.Min(corner.Y/dpi.DpiScaleY+pane.ActualHeight,bounds.Bottom/dpi.DpiScaleY);
            Top=Math.Max(bounds.Top/dpi.DpiScaleY,Math.Min(point.Y/dpi.DpiScaleY-h*.5,bottom-h));
        }
    }
}
