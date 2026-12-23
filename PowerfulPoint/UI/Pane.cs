using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Markup;
using System.Windows.Media;

namespace PowerfulPoint
{
    internal enum PanePlacement {Left,Right,Floating}

    internal sealed partial class Pane:UserControl,IDisposable
    {
        readonly PaneModel model;
        Preferences Options=>model.Options;
        Snapshot State=>model.State;
        readonly Theme theme;
        readonly OfficeIcons office;
        readonly Dictionary<Button,string> iconButtons=new Dictionary<Button,string>();
        readonly GroupPanel cards=new GroupPanel();
        readonly ScrollViewer scroll=new ScrollViewer{VerticalScrollBarVisibility=ScrollBarVisibility.Visible};
        readonly Border[] groups=new Border[Tool.Titles.Length];
        readonly Dictionary<string,Control> controls=new Dictionary<string,Control>();
        readonly ComboBox reference=new ComboBox{ItemsSource=new[]{"选中对象","幻灯片"},Width=77,Margin=new Thickness(0,0,4,0)};
        readonly ComboBox order=new ComboBox{MinWidth=36};
        readonly DockPanel sequence=new DockPanel{Height=25,Margin=new Thickness(9,1,5,7)};
        readonly StackPanel settings=new StackPanel{Margin=new Thickness(8)};
        readonly TextBlock summary=new TextBlock{VerticalAlignment=VerticalAlignment.Center,TextTrimming=TextTrimming.CharacterEllipsis,Margin=new Thickness(6,0,3,0)};
        readonly Style actionStyle;
        bool refreshing;
        public Action<string,string,double?,StyleEntry> Execute;
        public Action<bool> SetReference;
        public Action<int,int> Reorder;
        public Action Refresh;
        public Action<Snapshot,int> PreviewObject;
        ComboBoxItem hovered;
        public Action<PanePlacement> PlacePane;
        public Action ResetConfirmations;
        public bool Launch=>Options.Launch;
        public Pane(OfficeIcons icons):this(Preferences.Load(),null,icons){}
        public Pane(Preferences preferences,Action save):this(preferences,save,null){}
        Pane(Preferences preferences,Action save,OfficeIcons icons)
        {
            office=icons;
            model=new PaneModel(preferences,save);
            DataContext=model;
            FontFamily=new FontFamily("Microsoft YaHei UI");
            FontSize=12;
            UseLayoutRounding=true;
            SnapsToDevicePixels=true;
            TextOptions.SetTextFormattingMode(this,TextFormattingMode.Display);
            TextOptions.SetTextRenderingMode(this,TextRenderingMode.ClearType);
            theme=new Theme(this,Options,office);
            SetResourceReference(BackgroundProperty,"Canvas");
            SetResourceReference(ForegroundProperty,"Ink");
            using(var stream=typeof(Pane).Assembly.GetManifestResourceStream("PowerfulPoint.UI.Fluent.xaml"))
                Resources.MergedDictionaries.Add((ResourceDictionary)XamlReader.Load(stream));
            actionStyle=(Style)Resources[typeof(Button)];
            scroll.Template=(ControlTemplate)Resources["PaneScroll"];
            var root=new DockPanel();
            var bar=new DockPanel{Height=30,Margin=new Thickness(4,1,6,0)};
            var gear=Button(Icons.Draw("settings"),"设置",ToggleSettings);
            gear.Template=(ControlTemplate)Resources["SettingsButton"];
            gear.SetResourceReference(ForegroundProperty,"SettingsInk");
            DockPanel.SetDock(gear,Dock.Right);bar.Children.Add(gear);
            var mode=Button(null,"切换工具显示模式",()=>{Options.Context=!Options.Context;Save();});
            mode.MinWidth=69;
            mode.FontWeight=FontWeights.SemiBold;
            controls["mode"]=mode;
            bar.Children.Add(mode);
            summary.SetResourceReference(TextBlock.ForegroundProperty,"Muted");
            summary.SetBinding(TextBlock.TextProperty,"Status");
            var details=Tip(""); details.SetBinding(ContentProperty,new System.Windows.Data.Binding("Status"){Source=model});
            summary.ToolTip=details;
            bar.Children.Add(summary);
            DockPanel.SetDock(bar,Dock.Top);root.Children.Add(bar);
            reference.ToolTip=Tip("对齐参照 · 以选中对象或幻灯片为基准");
            ToolTipService.SetShowOnDisabled(reference,true);
            AutomationProperties.SetName(reference,"对齐参照");
            sequence.Children.Add(reference);
            foreach(var b in new[]{IconButton("down","推后一位",()=>Move(order.SelectedIndex+1)),
                IconButton("up","提前一位",()=>Move(order.SelectedIndex-1)),IconButton("first","将选中项设为首项",()=>Move(0))})
            {
                b.MinWidth=23;
                DockPanel.SetDock(b,Dock.Right);sequence.Children.Add(b);
            }
            AutomationProperties.SetName(order,"对象顺序与基准");
            order.ToolTip=Tip("");
            ToolTipService.SetShowOnDisabled(order,true);
            // ComboBoxItem handles pointer events before style handlers run.
            var option=new Style(typeof(ComboBoxItem),(Style)Resources[typeof(ComboBoxItem)]);
            option.Setters.Add(new EventSetter(MouseEnterEvent,new MouseEventHandler(OrderEnter)){HandledEventsToo=true});
            option.Setters.Add(new EventSetter(MouseLeaveEvent,new MouseEventHandler(OrderLeave)){HandledEventsToo=true});
            order.ItemContainerStyle=option;
            order.DropDownClosed+=(o,e)=>EndPreview();
            order.Unloaded+=(o,e)=>EndPreview();
            sequence.Children.Add(order);
            DockPanel.SetDock(sequence,Dock.Top);root.Children.Add(sequence);
            var rule=new Border{Height=1,Margin=new Thickness(9,0,9,2)};
            rule.SetResourceReference(Border.BackgroundProperty,"Rule");
            DockPanel.SetDock(rule,Dock.Top);root.Children.Add(rule);
            for(int i=0;i<groups.Length;i++)MakeGroup(i);
            cards.ArrangeGroups(Options.GroupOrder);
            reference.SelectionChanged+=(o,e)=>{if(!refreshing)SetReference?.Invoke(reference.SelectedIndex==1);};
            scroll.Content=cards;root.Children.Add(scroll);Content=root;
            Loaded+=(o,e)=>{RefreshIcons();Refresh?.Invoke();};
            theme.Applied+=RefreshIcons;
            GotKeyboardFocus+=(o,e)=>{if(!refreshing)Refresh?.Invoke();};
            PreviewKeyDown+=(o,e)=>{
                if(e.Key==Key.Escape && dragSource>=0){CancelDrag();e.Handled=true;return;}
                if(e.Key==Key.Enter && e.OriginalSource is ToggleButton toggle)
                {
                    if(toggle is CheckBox || toggle is RadioButton)
                    {
                        toggle.IsChecked=toggle is RadioButton || toggle.IsChecked!=true;
                        toggle.RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent));
                    }
                    else toggle.IsChecked=toggle.IsChecked!=true;
                    e.Handled=true;
                }
            };
            Update(State,false);
        }

        ToolTip Tip(string text)=>new ToolTip{Content=text,Style=(Style)Resources["PaneTip"]};
        Button Button(object content,string name,Action click)
        {
            var b=new Button{Content=content,Style=actionStyle,ToolTip=Tip(name)};
            AutomationProperties.SetName(b,name);ToolTipService.SetShowOnDisabled(b,true);
            b.Click+=(o,e)=>click();
            return b;
        }
        Button IconButton(string id,string name,Action click)
        {
            var button=Button(Icons.Draw(id),name,click);
            iconButtons.Add(button,id);
            button.Style=(Style)Resources["ToolButton"];
            return button;
        }
        protected override void OnDpiChanged(DpiScale oldDpi,DpiScale newDpi)
        {
            base.OnDpiChanged(oldDpi,newDpi);
            RefreshIcons();
        }
        void RefreshIcons()
        {
            if(office==null || !IsLoaded)return;
            int pixels=Math.Max(16,Math.Min(128,(int)Math.Round(Icons.Size*VisualTreeHelper.GetDpi(this).DpiScaleX)));
            foreach(var pair in iconButtons)
            {
                var source=office.Get(pair.Value,pixels,theme.Dark);
                if(source==null)
                {
                    if(pair.Key.Content is Image)pair.Key.Content=Icons.Draw(pair.Value);
                    continue;
                }
                pair.Key.Content=new Image{Source=source,Width=Icons.Size,Height=Icons.Size,
                    SnapsToDevicePixels=true,Stretch=Stretch.Uniform};
                RenderOptions.SetBitmapScalingMode((Image)pair.Key.Content,BitmapScalingMode.HighQuality);
            }
        }
        void MakeGroup(int i)
        {
            var header=new TextBlock{Text=Tool.Titles[i],FontWeight=FontWeights.SemiBold,VerticalAlignment=VerticalAlignment.Center};
            header.SetResourceReference(TextBlock.ForegroundProperty,"Heading");
            FrameworkElement actions=null;
            var body=new StackPanel();
            if(i==9)actions=Fit(body);
            else if(i==10)actions=Margins(body);
            else if(i==Tool.StyleGroup)MakeStyleTools(body);
            else if(i==Tool.LineGroup)
            {
                var grid=new UniformGrid{Columns=4,MaxWidth=300};
                var labels=new[]{"左端","右端","上端","下端"};
                foreach(var tool in Tool.All.Where(t=>t.Group==i))
                {
                    var row=new StackPanel{Orientation=Orientation.Horizontal};
                    row.Children.Add(Icons.Draw(tool.Id));
                    row.Children.Add(new TextBlock{Text=labels[tool.Index],VerticalAlignment=VerticalAlignment.Center,
                        Margin=new Thickness(3,0,0,0)});
                    var button=Button(row,tool.Name,()=>Run(tool.Id));
                    button.MinHeight=30;
                    button.Style=(Style)Resources["ToolButton"];
                    controls[tool.Id]=button;
                    grid.Children.Add(button);
                }
                body.Children.Add(grid);
            }
            else
            {
                int columns=i==7?4:i>=5?2:3;
                var grid=new UniformGrid{Columns=columns};
                var tray=new Grid{MaxWidth=columns==4?128:108};
                // Two-button rows share the first two tracks of the three-button rows.
                if(columns==2)
                {
                    tray.ColumnDefinitions.Add(new ColumnDefinition{Width=new GridLength(2,GridUnitType.Star)});
                    tray.ColumnDefinitions.Add(new ColumnDefinition{Width=new GridLength(1,GridUnitType.Star)});
                }
                tray.Children.Add(grid);
                foreach(var tool in Tool.All.Where(t=>t.Group==i && t.Id!="show" && t.Id!="swapXY"))
                {
                    var b=IconButton(tool.Id,tool.Name,()=>Run(tool.Id=="hide" && State.Hidden && (State.Count==0 || recover)?"show":tool.Id));
                    // Two single-row groups share the height of the three-row vector group.
                    b.MinHeight=i==5 || i==7?25:28;
                    controls[tool.Id]=b;
                    if(tool.Id=="swap" || tool.Id=="hide")
                    {
                        var menu=new ContextMenu{Style=(Style)Resources["PaneMenu"]};
                        foreach(string cmd in tool.Id=="swap"?new[]{"swap","swapXY"}:new[]{"hide","show"})
                        {
                            var entry=new MenuItem{Style=(Style)Resources["PaneOption"],Header=Tool.Find(cmd).Name};
                            entry.Click+=(o,e)=>Run(cmd);
                            menu.Items.Add(entry);
                            menu.Opened+=(o,e)=>entry.IsEnabled=State.Reason(Tool.Find(cmd))==null;
                        }
                        b.ContextMenu=menu;
                        if(tool.Id=="swap")
                        {
                            b.PreviewMouseRightButtonUp+=(o,e)=>{e.Handled=true;Run("swapXY");};
                            b.ContextMenuOpening+=(o,e)=>{if(e.CursorLeft>=0)e.Handled=true;};
                        }
                    }
                    grid.Children.Add(b);
                }
                body.Children.Add(tray);
            }
            bool expanded=(Options.Collapsed&(1<<i))==0;
            body.Margin=new Thickness(0,0,0,4);
            var reveal=new GroupBody(body,expanded);
            var exp=new Expander{Header=header,Tag=actions,Content=reveal,IsExpanded=expanded,
                HorizontalContentAlignment=HorizontalAlignment.Stretch};
            exp.SetResourceReference(ForegroundProperty,"Ink");
            exp.Expanded+=(o,e)=>{reveal.Show(true);Options.Collapsed&=~(1<<i);model.Save();};
            exp.Collapsed+=(o,e)=>{reveal.Show(false);Options.Collapsed|=1<<i;model.Save();};
            EnableDrag(exp,i);
            var card=new Border{Child=exp,Padding=new Thickness(4,0,4,0),CornerRadius=new CornerRadius(4),
                BorderThickness=new Thickness(1),VerticalAlignment=VerticalAlignment.Top};
            groups[i]=card;cards.Children.Add(card);
        }

        void OrderEnter(object sender,MouseEventArgs e)
        {
            hovered=(ComboBoxItem)sender;
            RefreshPreview();
        }
        void RefreshPreview()
        {
            if(hovered==null)return;
            int index=order.ItemContainerGenerator.IndexFromContainer(hovered);
            if(order.IsDropDownOpen && sequence.IsEnabled && index>=0 && index<State.Count)
                PreviewObject?.Invoke(State,index);
            else EndPreview();
        }
        void OrderLeave(object sender,MouseEventArgs e)
        {
            if(sender==hovered)EndPreview();
        }
        public void EndPreview()
        {
            if(hovered==null)return;
            hovered=null;
            PreviewObject?.Invoke(null,-1);
        }

        void Move(int dest)
        {
            if(order.SelectedIndex<0 || dest<0 || dest>=State.Count)return;
            Reorder?.Invoke(order.SelectedIndex,dest);
            order.SelectedIndex=dest;
        }
        public void SetDock(bool sideways)
        {
            CancelDrag();
            cards.SetDock(sideways);
            scroll.HorizontalScrollBarVisibility=sideways?ScrollBarVisibility.Auto:ScrollBarVisibility.Disabled;
        }
        void Save(){model.Save();Update(State,unknown);}
        void Run(string id,double? value=null,string key=null,StyleEntry style=null)
        {

            Execute?.Invoke(key??State.Key,id,value,style);
            if(id=="hide" || id=="show"){recover=State.Hidden;Update(State,unknown);}
        }
        public void Feedback(string text)=>model.Status=text;
        bool unknown,recover;
        public void Update(Snapshot snapshot,bool ambiguous)
        {
            if(refreshing)return;
            refreshing=true;
            try
            {
                var old=State;
                if(unknown!=ambiguous)
                {
                    if(ambiguous)order.SetResourceReference(ForegroundProperty,"Accent");
                    else order.ClearValue(ForegroundProperty);
                    unknown=ambiguous;
                }
                bool changed=model.Update(snapshot,ambiguous);
                if(changed && State.Scope!=old.Scope)recover=false;
                ((Button)controls["mode"]).Content=Options.Context?"按选区 ▾":"全部工具 ▾";
                reference.SelectedIndex=State.PageMode?1:0;reference.IsEnabled=State.Count>1;
                sequence.Visibility=scroll.Content==cards?Visibility.Visible:Visibility.Collapsed;
                sequence.IsEnabled=State.Count>1 && !State.Editing && !State.Children;
                if(changed || order.ItemsSource==null)
                {
                    EndPreview();
                    order.IsDropDownOpen=false;
                    order.ItemsSource=State.Count==0?new[]{"对象顺序"}:State.Items.Select((s,i)=>(i+1)+". "+s.Name).ToArray();
                    order.SelectedIndex=0;
                }
                else RefreshPreview();
                ((ToolTip)order.ToolTip).Content=State.Count<2?"多选对象后可调整顺序":
                    "展开后悬停可定位对象\n"+(ambiguous?"框选顺序未知，请按需调整首项和顺序":"首项为大小、吸附及剪除的基准");
                for(int i=0;i<groups.Length;i++)
                {
                    groups[i].Visibility=model.Visible(i)?Visibility.Visible:Visibility.Collapsed;
                }
                foreach(var tool in Tool.All)
                {
                    if(!controls.TryGetValue(tool.Id,out var c))continue;
                    var t=tool;
                    if(t.Id=="hide")
                    {
                        if(State.Hidden && (State.Count==0 || recover))t=Tool.Find("show");
                        if((string)c.Tag!=t.Id){iconButtons[(Button)c]=t.Id;((Button)c).Content=Icons.Draw(t.Id);c.Tag=t.Id;AutomationProperties.SetName(c,t.Name);}
                    }
                    string reason=State.Reason(t);
                    if(t.Id=="pasteStyle" && StyleBook?.Copied==null && reason==null)reason="请先复制样式";
                    c.IsEnabled=reason==null;
                    var helpText=t.Name+" · "+t.Hint+(t.Id=="swap"?"\n右键仅互换位置，Shift+F10 可打开菜单":"")+(reason==null?"":"\n不可用 · "+reason);
                    if(t.Id=="pasteStyle" && StyleBook?.Copied!=null)helpText+="\n"+StyleDialog.Describe(StyleBook.Copied.Parts);
                    if(!(c.ToolTip is ToolTip tip))c.ToolTip=Tip(helpText);
                    else if(!Equals(tip.Content,helpText))tip.Content=helpText;
                    ToolTipService.SetShowOnDisabled(c,true);
                }
                UpdateText(changed);
                UpdateStyle(changed);
            }
            finally{refreshing=false;}
        }
        public void Dispose(){CloseStyleTools();EndPreview();CancelDrag();theme.Dispose();}
    }
}
