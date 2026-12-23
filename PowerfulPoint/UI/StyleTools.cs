using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;

namespace PowerfulPoint
{
    internal sealed partial class Pane
    {
        public IntPtr OwnerHandle;
        readonly Dictionary<string,Border> indicators=new Dictionary<string,Border>();
        Popup alignment;
        ColorWindow palette;
        readonly PaletteLibrary palettes=new PaletteLibrary();
        public StyleLibrary StyleBook;

        void MakeStyleTools(StackPanel body)
        {
            var grid=new UniformGrid{Columns=4,MaxWidth=300};
            var transfer=new UniformGrid{Columns=3,MaxWidth=300};
            var labels=new[]{"格式","对齐","填充","轮廓"};
            foreach(var tool in Tool.All.Where(t=>t.Group==Tool.StyleGroup))
            {
                string id=tool.Id;
                var row=new StackPanel{Orientation=Orientation.Horizontal};
                var icon=new StackPanel{VerticalAlignment=VerticalAlignment.Center};
                icon.Children.Add(Icons.Draw(id));
                if(id=="fillColor" || id=="lineColor")
                {
                    var strip=new Border{Height=3,Width=14,CornerRadius=new CornerRadius(1),Margin=new Thickness(0,1,0,0)};
                    indicators.Add(id,strip);
                    icon.Children.Add(strip);
                }
                row.Children.Add(icon);
                bool second=tool.Index>=labels.Length;
                row.Children.Add(new TextBlock{Text=second?tool.Name:labels[tool.Index],Margin=new Thickness(3,0,0,0),
                    FontSize=second?11:12,
                    VerticalAlignment=VerticalAlignment.Center});
                var button=Button(row,tool.Name,()=>{
                    if(id=="textAlign")OpenAlignment();
                    else if(id=="copyStyle" || id=="styleLibrary")OpenStyles(id);
                    else if(id=="shapeFormat" || id=="pasteStyle")Run(id);
                    else OpenColor(id);
                });
                button.MinHeight=32;
                button.Style=(Style)Resources["ToolButton"];
                controls[id]=button;
                (second?transfer:grid).Children.Add(button);
            }
            body.Children.Add(grid);
            body.Children.Add(transfer);
        }

        void UpdateStyle(bool changed)
        {
            if(changed || !controls["textAlign"].IsEnabled)CloseAlignment();
            foreach(var pair in indicators)
            {
                int? rgb=State.CommonStyle(pair.Key);
                var strip=pair.Value;
                if(Equals(strip.Tag,rgb) && strip.Background!=null)continue;
                strip.Tag=rgb;
                if(!rgb.HasValue)strip.SetResourceReference(Border.BackgroundProperty,"Line");
                else
                {
                    strip.Background=rgb==ColorMath.None?ColorWindow.NoColor:ColorWindow.Paint(rgb.Value);
                }
            }
            palette?.Follow(State);
        }
        void CloseAlignment()
        {
            if(alignment!=null)alignment.IsOpen=false;
        }
        public void CloseStyleTools()
        {
            CloseAlignment();
            palette?.Close();
        }

        void OpenAlignment()
        {
            if(alignment!=null){CloseAlignment();return;}
            var target=controls["textAlign"];
            var key=State.Key;
            int? active=State.CommonStyle("textAlign");
            var grid=new UniformGrid{Columns=3,Rows=3};
            var card=new Border{Child=grid,BorderThickness=new Thickness(1),Padding=new Thickness(5),
                CornerRadius=new CornerRadius(7),Margin=new Thickness(3)};
            card.Resources.MergedDictionaries.Add(Resources);
            card.SetResourceReference(Border.BackgroundProperty,"Card");
            card.SetResourceReference(Border.BorderBrushProperty,"Rule");
            var popup=new Popup{PlacementTarget=target,Placement=PlacementMode.Bottom,Child=card,
                AllowsTransparency=true,StaysOpen=false};
            for(int index=0;index<9;index++)
            {
                int code=index,row=code/3,col=code%3;
                var lines=new StackPanel{HorizontalAlignment=(HorizontalAlignment)col,VerticalAlignment=(VerticalAlignment)row};
                foreach(int length in new[]{16,10,13})
                {
                    var line=new Border{Height=1.5,Width=length,Margin=new Thickness(0,1,0,1),
                        HorizontalAlignment=(HorizontalAlignment)col,CornerRadius=new CornerRadius(.7)};
                    line.SetResourceReference(Border.BackgroundProperty,active==code?"Accent":"Ink");
                    lines.Children.Add(line);
                }
                var icon=new Border{Width=24,Height=24,BorderThickness=new Thickness(1),CornerRadius=new CornerRadius(3),
                    Padding=new Thickness(2),Child=lines};
                icon.SetResourceReference(Border.BorderBrushProperty,active==code?"Accent":"Line");
                string label=new[]{"顶部","垂直居中","底部"}[row]+" · "+new[]{"左对齐","水平居中","右对齐"}[col];
                var cell=Button(icon,label,()=>{popup.IsOpen=false;Run("textAlign",code,key);});
                cell.Width=40;cell.Height=38;
                if(active==code)cell.SetResourceReference(BackgroundProperty,"Choice");
                grid.Children.Add(cell);
            }
            KeyboardNavigation.SetTabNavigation(grid,KeyboardNavigationMode.Cycle);
            KeyboardNavigation.SetDirectionalNavigation(grid,KeyboardNavigationMode.Cycle);
            grid.PreviewKeyDown+=(o,e)=>{
                if(e.Key==Key.Escape){popup.IsOpen=false;target.Focus();e.Handled=true;}
            };
            popup.Closed+=(o,e)=>{if(alignment==popup)alignment=null;};
            popup.Opened+=(o,e)=>grid.Children[active??4].Focus();
            alignment=popup;
            popup.IsOpen=true;
        }

        void OpenColor(string id)
        {
            if(palette!=null && palette.Command==id){palette.Activate();return;}
            var previous=palette;
            var window=new ColorWindow(Resources,id,(key,color)=>Run(id,color,key),palettes);
            if(OwnerHandle!=IntPtr.Zero)new WindowInteropHelper(window).Owner=OwnerHandle;
            window.Closed+=(o,e)=>{if(palette==window)palette=null;};
            if(previous!=null)
            {
                window.MaxHeight=previous.MaxHeight;
                window.Left=previous.Left;
                window.Top=previous.Top;
                previous.Close();
            }
            else window.PlaceNear(this,controls[id]);
            palette=window;
            window.Follow(State);
            window.Show();
        }
    }
}
