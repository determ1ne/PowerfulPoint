using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using static PowerfulPoint.StyleParts;

namespace PowerfulPoint
{
    internal sealed partial class Pane
    {
        void OpenStyles(string id)
        {
            var target=State;
            try
            {
                var dialog=new StyleDialog(Resources,StyleBook,target,id=="styleLibrary");
                if(OwnerHandle!=IntPtr.Zero)new WindowInteropHelper(dialog).Owner=OwnerHandle;
                if(dialog.ShowDialog()==true)
                    Run(dialog.Applying?"pasteStyle":"copyStyle",key:target.Key,style:dialog.Result);
            }
            catch(InvalidOperationException e){Feedback(e.Message);}
        }
    }

    internal sealed class StyleDialog:Window
    {
        static readonly Dictionary<StyleParts,string> Fields=new Dictionary<StyleParts,string>{
            {Fill,"填充"},{Line,"轮廓"},{Shadow,"阴影"},{Font,"字体与字色"},
            {Paragraph,"对齐与段落间距"},{Margins,"文本框边距"},{Fit,"换行与自动适应"}
        };
        public static string Describe(StyleParts parts)
        {
            if(parts==Native)return "完整样式 · 包含文字和自动适应";
            if(parts==Appearance)return "仅外观 · 填充、轮廓、阴影";
            return string.Join("、",Fields.Where(p=>(parts&p.Key)!=0).Select(p=>p.Value));
        }

        readonly StyleLibrary library;
        readonly Snapshot selection;
        readonly StackPanel body=new StackPanel{Margin=new Thickness(18,8,18,18)};
        readonly TextBlock heading=new TextBlock{FontSize=15,FontWeight=FontWeights.SemiBold,VerticalAlignment=VerticalAlignment.Center};
        public StyleEntry Result {get;private set;}
        public bool Applying {get;private set;}

        public StyleDialog(ResourceDictionary resources,StyleLibrary book,Snapshot state,bool browse)
        {
            library=book;
            selection=state;
            Resources.MergedDictionaries.Add(resources);
            WindowStartupLocation=WindowStartupLocation.CenterOwner;
            ShowInTaskbar=false;
            ResizeMode=ResizeMode.NoResize;
            WindowStyle=WindowStyle.None;
            SizeToContent=SizeToContent.Height;
            Width=370;
            MaxHeight=Math.Max(240,SystemParameters.WorkArea.Height-40);
            FontFamily=new FontFamily("Microsoft YaHei UI");
            FontSize=12;
            UseLayoutRounding=true;
            TextOptions.SetTextFormattingMode(this,TextFormattingMode.Display);
            SetResourceReference(BackgroundProperty,"Card");
            SetResourceReference(ForegroundProperty,"Ink");
            var panel=new DockPanel();
            var header=new DockPanel{Height=44,Margin=new Thickness(18,0,10,0),Background=Brushes.Transparent};
            var close=ActionButton("×","关闭",Close);
            close.FontSize=18;
            close.Width=30;
            DockPanel.SetDock(close,Dock.Right);
            header.Children.Add(close);
            header.Children.Add(heading);
            header.MouseLeftButtonDown+=(o,e)=>{if(e.LeftButton==MouseButtonState.Pressed)DragMove();};
            DockPanel.SetDock(header,Dock.Top);
            panel.Children.Add(header);
            panel.Children.Add(new ScrollViewer{Content=body,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,
                Template=(ControlTemplate)Resources["PaneScroll"]});
            Content=FrameBox(panel,"Card",0);
            // Keep the dialog centred as the library switches to the taller
            // save form, including on small high-DPI displays.
            SizeChanged+=(o,e)=>{
                if(e.PreviousSize.Height>0 && e.HeightChanged && !double.IsNaN(Top))
                    Top+=(e.PreviousSize.Height-e.NewSize.Height)/2;
            };
            PreviewKeyDown+=(o,e)=>{if(e.Key==Key.Escape){e.Handled=true;Close();}};
            if(browse)Browse();else Options(null);
        }

        Border FrameBox(UIElement child,string color,double radius=6)
        {
            var border=new Border{Child=child,BorderThickness=new Thickness(1),CornerRadius=new CornerRadius(radius)};
            border.SetResourceReference(Border.BorderBrushProperty,"Rule");
            border.SetResourceReference(Border.BackgroundProperty,color);
            return border;
        }
        TextBlock Note(string message)
        {
            var note=new TextBlock{Text=message,TextWrapping=TextWrapping.Wrap,VerticalAlignment=VerticalAlignment.Center};
            note.SetResourceReference(TextBlock.ForegroundProperty,"Muted");
            return note;
        }
        Button ActionButton(object content,string title,Action action,bool primary=false)
        {
            var button=new Button{Content=content,Height=30,
                ToolTip=new ToolTip{Content=title,Style=(Style)Resources["PaneTip"]}};
            if(primary)button.Style=(Style)Resources["ApplyColor"];
            AutomationProperties.SetName(button,title);
            ToolTipService.SetShowOnDisabled(button,true);
            button.Click+=(o,e)=>action();
            return button;
        }
        void Finish(StyleEntry entry,bool apply)
        {
            Result=entry;
            Applying=apply;
            DialogResult=true;
        }

        void Options(List<StyleEntry> entries)
        {
            bool saving=entries!=null;
            heading.Text=Title=saving?"保存样式":"复制样式";
            body.Children.Clear();
            var name=new TextBox{MaxLength=32,Height=30};
            if(saving)
            {
                name.SetResourceReference(ForegroundProperty,"Ink");
                AutomationProperties.SetName(name,"样式名称");
                var label=new TextBlock{Text="样式名称",VerticalAlignment=VerticalAlignment.Center,Margin=new Thickness(0,0,12,0)};
                var line=new DockPanel{Margin=new Thickness(0,0,0,14)};
                line.Children.Add(label);
                line.Children.Add(FrameBox(name,"Surface"));
                body.Children.Add(line);
                name.Loaded+=(o,e)=>name.Focus();
            }
            var choices=new UniformGrid{Rows=1,Margin=new Thickness(0,0,0,10)};
            RadioButton Choice(string title)
            {
                var radio=new RadioButton{Content=title,Height=26,GroupName="StyleScope"};
                radio.SetResourceReference(ForegroundProperty,"Ink");
                choices.Children.Add(radio);
                return radio;
            }
            var appearance=Choice("仅外观");
            var full=Choice("完整样式");
            var custom=Choice("自定义");
            body.Children.Add(choices);
            var grid=new UniformGrid{Columns=2,Margin=new Thickness(12,7,8,7)};
            var checks=new Dictionary<StyleParts,CheckBox>();
            foreach(var item in Fields)
            {
                var check=new CheckBox{Content=item.Value,Height=30};
                check.SetResourceReference(ForegroundProperty,"Ink");
                checks.Add(item.Key,check);
                grid.Children.Add(check);
            }
            body.Children.Add(FrameBox(grid,"Surface"));
            var hint=Note("");
            hint.MinHeight=40;
            hint.Margin=new Thickness(0,10,0,14);
            body.Children.Add(hint);
            var actions=new StackPanel{Orientation=Orientation.Horizontal,HorizontalAlignment=HorizontalAlignment.Right};
            var cancel=ActionButton(saving?"返回":"取消",saving?"返回样式库":"取消",()=>{if(saving)Browse();else Close();});
            cancel.Width=72;
            cancel.SetResourceReference(BackgroundProperty,"ToolFace");
            actions.Children.Add(cancel);
            StyleParts Selected()=>full.IsChecked==true?Native:
                checks.Where(p=>p.Value.IsChecked==true).Aggregate((StyleParts)0,(parts,p)=>parts|p.Key);
            var ok=ActionButton(saving?"保存":"复制",Title,()=>Finish(new StyleEntry(Selected(),saving?name.Text:null),false),true);
            ok.IsDefault=true;
            ok.Width=80;
            ok.Margin=new Thickness(8,0,0,0);
            actions.Children.Add(ok);
            body.Children.Add(actions);

            void Update()
            {
                var parts=Selected();
                string error=parts==0?"请至少勾选一项属性。":
                    saving && string.IsNullOrWhiteSpace(name.Text)?"请输入样式名称。":
                    saving && entries.Any(s=>string.Equals(s.Name,name.Text.Trim(),StringComparison.OrdinalIgnoreCase))?
                        "已有同名样式，请换一个名称。":null;
                ok.IsEnabled=error==null;
                string message=parts==Native?"使用 PowerPoint 格式刷。可能覆盖局部文字格式，自动适应可能改变对象尺寸。":
                    parts==Appearance?"只改变填充、轮廓和阴影，保留文字格式和文本框设置。":
                    (parts&(Font|Paragraph|Fit|Margins))!=0?
                        ((parts&Font)!=0?"字体取自首字符。":"")+((parts&Paragraph)!=0?"段落格式取自首段。":"")+
                        "所选的文字设置会应用到整个文本框，可能改变排版。":
                    "仅应用勾选的外观属性。";
                hint.Text=error??message;
                hint.SetResourceReference(TextBlock.ForegroundProperty,error==null?"Muted":"Accent");
            }
            void Preset(StyleParts parts)
            {
                foreach(var pair in checks)pair.Value.IsChecked=(parts&pair.Key)!=0;
                Update();
            }
            appearance.Checked+=(o,e)=>Preset(Appearance);
            full.Checked+=(o,e)=>Preset(AllFields);
            custom.Checked+=(o,e)=>Update();
            foreach(var check in checks.Values)check.Click+=(o,e)=>{custom.IsChecked=true;Update();};
            name.TextChanged+=(o,e)=>Update();
            appearance.IsChecked=true;
        }

        void Browse()
        {
            heading.Text=Title="样式库";
            body.Children.Clear();
            var entries=library.Read(out int skipped);
            var saveError=selection.Reason(Tool.Find("copyStyle"));
            var applyError=selection.Reason(Tool.Find("pasteStyle"));
            var save=ActionButton("＋  保存当前样式",saveError??"保存当前样式",()=>Options(entries),true);
            save.IsEnabled=saveError==null;
            body.Children.Add(save);
            var status=Note(applyError??(entries.Count==0?"还没有保存样式。选中一个对象即可保存。":
                $"点击样式，应用到已选的 {selection.Count} 个对象。"));
            if(skipped>0)status.Text+=$" 已跳过 {skipped} 个损坏的样式文件。";
            status.Margin=new Thickness(0,12,0,8);
            body.Children.Add(status);
            var list=new StackPanel();
            body.Children.Add(new ScrollViewer{Content=list,MaxHeight=322,VerticalScrollBarVisibility=ScrollBarVisibility.Auto,
                Template=(ControlTemplate)Resources["PaneScroll"]});
            foreach(var entry in entries)
            {
                var row=new DockPanel();
                var remove=ActionButton("删除","删除「"+entry.Name+"」",()=>ConfirmDelete(entry));
                remove.Width=44;
                DockPanel.SetDock(remove,Dock.Right);
                row.Children.Add(remove);
                var info=new DockPanel{Width=247};
                var preview=new Border{Width=28,Height=28,Margin=new Thickness(0,0,10,0),
                    CornerRadius=new CornerRadius(4),BorderThickness=new Thickness(1)};
                preview.SetResourceReference(Border.BorderBrushProperty,"Rule");
                if(entry.Swatch.HasValue)
                    preview.Background=entry.Swatch.Value<0?ColorWindow.NoColor:ColorWindow.Paint(entry.Swatch.Value);
                else preview.Child=Icons.Draw("styleLibrary");
                info.Children.Add(preview);
                var labels=new StackPanel{VerticalAlignment=VerticalAlignment.Center};
                labels.Children.Add(new TextBlock{Text=entry.Name,FontWeight=FontWeights.SemiBold,
                    TextTrimming=TextTrimming.CharacterEllipsis});
                string description=Describe(entry.Parts);
                var desc=Note(description);
                desc.TextWrapping=TextWrapping.NoWrap;
                desc.TextTrimming=TextTrimming.CharacterEllipsis;
                desc.FontSize=11;
                labels.Children.Add(desc);
                info.Children.Add(labels);
                var apply=ActionButton(info,applyError??("应用「"+entry.Name+"」\n"+description),()=>Finish(entry,true));
                apply.Height=50;
                apply.IsEnabled=applyError==null;
                row.Children.Add(apply);
                var card=FrameBox(row,"Surface");
                card.Margin=new Thickness(0,0,0,6);
                list.Children.Add(card);
            }
        }

        void ConfirmDelete(StyleEntry entry)
        {
            body.Children.Clear();
            heading.Text=Title="删除样式";
            var question=Note("确定从本机样式库中删除「"+entry.Name+"」吗？");
            question.Margin=new Thickness(0,0,0,18);
            body.Children.Add(question);
            var actions=new StackPanel{Orientation=Orientation.Horizontal,HorizontalAlignment=HorizontalAlignment.Right};
            var back=ActionButton("取消","取消删除",Browse);
            back.Width=72;
            back.SetResourceReference(BackgroundProperty,"ToolFace");
            actions.Children.Add(back);
            var delete=ActionButton("删除","确认删除",()=>{
                try{library.Delete(entry);Browse();}
                catch(InvalidOperationException e){question.Text=e.Message;}
            },true);
            delete.Width=72;
            delete.Margin=new Thickness(8,0,0,0);
            actions.Children.Add(delete);
            body.Children.Add(actions);
        }
    }
}
