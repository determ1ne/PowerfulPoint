using System;
using System.Linq;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Media;

namespace PowerfulPoint
{
    internal sealed partial class ColorWindow
    {
        readonly PaletteLibrary library;
        readonly Button[] paletteTabs=new Button[3];
        readonly FrameworkElement[] pages=new FrameworkElement[3];
        readonly Button[] tones=new Button[Palette.Rows*Palette.Columns];
        readonly TextBlock[] families=new TextBlock[Palette.Rows];
        readonly Border seedChip=new Border{Width=14,Height=14,CornerRadius=new CornerRadius(3),
            Margin=new Thickness(2,0,5,0),BorderThickness=new Thickness(.5)};
        readonly TextBlock paletteTitle=new TextBlock{VerticalAlignment=VerticalAlignment.Center,
            TextTrimming=TextTrimming.CharacterEllipsis};
        readonly StackPanel savedList=new StackPanel(),paletteEdit=new StackPanel();
        readonly TextBox paletteName=new TextBox{MaxLength=32};
        readonly TextBlock prompt=Label("");
        readonly TextBlock paletteError=new TextBlock{Height=22,VerticalAlignment=VerticalAlignment.Center};
        Button useSeed,savePalette,confirmPalette;
        Border nameBox;
        int palettePage;
        Palette editingPalette;
        bool deleting;

        void BuildPalettes(StackPanel body,UniformGrid standard)
        {
            var tabs=new UniformGrid{Columns=3,Height=28,Margin=new Thickness(0,9,0,4)};
            string[] names={"智能配色","标准色","已保存"};
            for(int i=0;i<names.Length;i++)
            {
                int index=i;
                tabs.Children.Add(paletteTabs[i]=Button(names[i],names[i],()=>ShowPalettePage(index)));
            }
            body.Children.Add(tabs);
            var content=new Grid{Height=123};
            var generated=new DockPanel();
            var bar=new DockPanel{Height=31};
            savePalette=Button("保存","将当前四行颜色一起保存到本机",()=>EditPalette(library.Active,false));
            savePalette.Width=43;
            savePalette.Margin=new Thickness(4,2,0,2);
            savePalette.SetResourceReference(BackgroundProperty,"ToolFace");
            DockPanel.SetDock(savePalette,Dock.Right);
            bar.Children.Add(savePalette);
            useSeed=Button("设为主色","用上方预览的颜色重新生成色板",()=>GeneratePalette(rgb));
            useSeed.Width=64;
            DockPanel.SetDock(useSeed,Dock.Right);
            bar.Children.Add(useSeed);
            seedChip.SetResourceReference(Border.BorderBrushProperty,"Rule");
            bar.Children.Add(seedChip);
            bar.Children.Add(paletteTitle);
            DockPanel.SetDock(bar,Dock.Top);
            generated.Children.Add(bar);

            var rows=new UniformGrid{Rows=Palette.Rows,Columns=1};
            for(int i=0;i<Palette.Rows;i++)
            {
                var line=new DockPanel();
                families[i]=Label("");
                families[i].Width=37;
                families[i].FontWeight=FontWeights.Normal;
                families[i].SetResourceReference(TextBlock.ForegroundProperty,"Muted");
                line.Children.Add(families[i]);
                var chips=new UniformGrid{Columns=Palette.Columns};
                for(int k=0;k<Palette.Columns;k++)
                    chips.Children.Add(tones[i*Palette.Columns+k]=Swatch(0,true));
                line.Children.Add(chips);
                rows.Children.Add(line);
            }
            generated.Children.Add(rows);
            pages[0]=generated;
            pages[1]=standard;
            pages[2]=new ScrollViewer{VerticalScrollBarVisibility=ScrollBarVisibility.Auto,
                HorizontalScrollBarVisibility=ScrollBarVisibility.Disabled,Content=savedList,
                Template=(ControlTemplate)Resources["PaneScroll"]};
            foreach(var page in pages)content.Children.Add(page);
            prompt.Height=27;
            prompt.TextTrimming=TextTrimming.CharacterEllipsis;
            paletteEdit.Children.Add(prompt);
            nameBox=Input(paletteName,"色板名称");
            nameBox.Height=30;
            paletteEdit.Children.Add(nameBox);
            paletteError.SetResourceReference(TextBlock.ForegroundProperty,"Accent");
            paletteEdit.Children.Add(paletteError);
            var actions=new UniformGrid{Columns=2,Height=29};
            actions.Children.Add(Button("取消","取消",()=>ShowPalettePage(palettePage)));
            confirmPalette=Button("保存","保存色板",ConfirmPalette);
            confirmPalette.Style=(Style)Resources["ApplyColor"];
            actions.Children.Add(confirmPalette);
            paletteEdit.Children.Add(actions);
            content.Children.Add(paletteEdit);
            body.Children.Add(content);
            ShowPalettePage(0);
            Activated+=(o,e)=>{
                if(palettePage==2 && editingPalette==null)ReadSaved();
            };
        }

        void ShowPalettePage(int index)
        {
            palettePage=index;
            editingPalette=null;
            paletteEdit.Visibility=Visibility.Collapsed;
            for(int i=0;i<pages.Length;i++)
            {
                bool active=index==i;
                paletteTabs[i].SetResourceReference(BackgroundProperty,active?"Choice":"Surface");
                paletteTabs[i].FontWeight=active?FontWeights.SemiBold:FontWeights.Normal;
                pages[i].Visibility=active?Visibility.Visible:Visibility.Collapsed;
            }
            if(index==2)
            {
                ReadSaved();
                ((ScrollViewer)pages[2]).ScrollToTop();
            }
        }

        // Shape selection changes and clicks on generated swatches update the
        // editor without feeding the result back into the palette generator.
        void GeneratePalette(int code)
        {
            if(library.Active?.Seed==code)return;
            library.Active=new Palette(code);
            DisplayPalette(library.Active);
        }
        void DisplayPalette(Palette palette)
        {
            string hexCode="#"+ColorMath.Hex(palette.Seed);
            seedChip.Background=Paint(palette.Seed);
            paletteTitle.Text=palette.Name??hexCode;
            paletteTitle.ToolTip=Tip((palette.Name==null?"":palette.Name+" · ")+"主色 "+hexCode);
            savePalette.Content=palette.Name==null?"保存":"另存";
            string[] groups=palette.Neutral?new[]{"演示","灰阶","冷灰","暖灰"}:new[]{"演示","同色","邻近","互补"};
            string[] roles={"背景","辅助色","主色","强调色","正文"};
            for(int i=0;i<families.Length;i++)families[i].Text=groups[i];
            for(int i=0;i<tones.Length;i++)
            {
                var button=tones[i];
                int color=palette.Colors[i];
                button.Tag=color;
                ((Border)button.Content).Background=Paint(color);
                string label=(i<Palette.Columns?roles[i]:groups[i/Palette.Columns])+" · #"+ColorMath.Hex(color);
                ((ToolTip)button.ToolTip).Content=label;
                AutomationProperties.SetName(button,label);
            }
        }

        void ReadSaved()
        {
            savedList.Children.Clear();
            try
            {
                var saved=library.Read();
                if(saved.Count==0)
                {
                    savedList.Children.Add(new TextBlock{Text="还没有保存的色板",TextAlignment=TextAlignment.Center,
                        Margin=new Thickness(0,24,0,8)});
                    savedList.Children.Add(Button("前往智能配色","生成并保存色板",()=>ShowPalettePage(0)));
                }
                foreach(var palette in saved)
                {
                    var row=new DockPanel{Height=30};
                    var delete=Button(Icons.Draw("clear"),"删除色板 "+palette.Name,()=>EditPalette(palette,true));
                    DockPanel.SetDock(delete,Dock.Right);
                    row.Children.Add(delete);
                    var label=new DockPanel{Width=218};
                    var strip=new UniformGrid{Columns=Palette.Columns,Height=18,Width=90};
                    foreach(var c in palette.Colors.Take(Palette.Columns))
                        strip.Children.Add(new Border{Background=Paint(c),CornerRadius=new CornerRadius(2),Margin=new Thickness(1)});
                    DockPanel.SetDock(strip,Dock.Right);
                    label.Children.Add(strip);
                    label.Children.Add(new TextBlock{Text=palette.Name,TextTrimming=TextTrimming.CharacterEllipsis,
                        VerticalAlignment=VerticalAlignment.Center,Margin=new Thickness(0,0,6,0)});
                    var open=Button(label,palette.Name+" · 主色 #"+ColorMath.Hex(palette.Seed),()=>{
                        library.Active=palette;
                        DisplayPalette(palette);
                        FromRgb(palette.Seed);
                        ShowPalettePage(0);
                    });
                    row.Children.Add(open);
                    savedList.Children.Add(row);
                }
            }
            catch(InvalidOperationException e)
            {
                savedList.Children.Add(new TextBlock{Text=e.Message,TextWrapping=TextWrapping.Wrap});
            }
        }

        void EditPalette(Palette palette,bool remove)
        {
            if(palette==null)return;
            editingPalette=palette;
            deleting=remove;
            pages[palettePage].Visibility=Visibility.Collapsed;
            paletteEdit.Visibility=Visibility.Visible;
            prompt.Text=remove?"删除「"+palette.Name+"」？":"保存色板 · #"+ColorMath.Hex(palette.Seed);
            prompt.ToolTip=Tip(prompt.Text);
            paletteError.Text="";
            paletteName.Text=remove?palette.Name:"#"+ColorMath.Hex(palette.Seed);
            nameBox.Visibility=remove?Visibility.Collapsed:Visibility.Visible;
            confirmPalette.Content=remove?"删除":"保存";
            string action=remove?"确认删除色板":"保存色板";
            AutomationProperties.SetName(confirmPalette,action);
            confirmPalette.ToolTip=Tip(action);
            if(!remove){paletteName.Focus();paletteName.SelectAll();}
        }
        void ConfirmPalette()
        {
            if(editingPalette==null)return;
            try
            {
                if(deleting)library.Delete(editingPalette);
                else library.Save(paletteName.Text,editingPalette);
                DisplayPalette(library.Active);
                ShowPalettePage(palettePage);
            }
            catch(InvalidOperationException e){paletteError.Text=e.Message;}
        }
    }
}
