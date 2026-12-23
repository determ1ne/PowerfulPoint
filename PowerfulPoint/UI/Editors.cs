using System;
using System.Windows.Automation;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;

namespace PowerfulPoint
{
    internal sealed partial class Pane
    {
        readonly TextBox[] inputs=new TextBox[4];
        readonly bool[] dirty=new bool[4];
        readonly string[] keys=new string[4];
        readonly DockPanel[] rows=new DockPanel[4];
        readonly ComboBox unit=new ComboBox{MinHeight=22,Width=52,ItemsSource=Values.Units};
        FrameworkElement Fit(StackPanel host)
        {
            var choices=new UniformGrid{Columns=2,Margin=new Thickness(6,0,1,0)};
            foreach(var t in Tool.All.Where(t=>t.Group==9 && t.Index<4))
            {
                ToggleButton b=t.Index==3?(ToggleButton)new CheckBox():new RadioButton();
                b.MinHeight=26;
                b.VerticalContentAlignment=VerticalAlignment.Center;
                b.Content=t.Name;
                b.Click+=(o,e)=>Run(t.Id);
                b.SetResourceReference(ForegroundProperty,"Ink");
                controls[t.Id]=b;
                choices.Children.Add(b);
            }
            host.Children.Add(choices);
            return controls["resetFit"]=IconButton("resetFit",Tool.Find("resetFit").Name,()=>Run("resetFit"));
        }
        FrameworkElement Margins(StackPanel host)
        {
            var bar=new StackPanel{Orientation=Orientation.Horizontal};
            AutomationProperties.SetName(unit,"边距单位");
            unit.ToolTip=Tip("边距单位");
            unit.SelectedIndex=Options.Unit;
            unit.SelectionChanged+=(o,e)=>{
                if(refreshing)return;
                Options.Unit=unit.SelectedIndex;
                Array.Clear(dirty,0,4);Save();
            };
            bar.Children.Add(unit);
            foreach(string id in new[]{"clear","reset"})
            {
                var b=IconButton(id,Tool.Find(id).Name,()=>Run(id));
                controls[id]=b;
                bar.Children.Add(b);
            }
            var cells=new UniformGrid{Columns=2,MaxWidth=240};
            for(int i=0;i<4;i++)AddInput(cells,i);
            host.Children.Add(cells);
            return bar;
        }
        void AddInput(Panel cells,int i)
        {
            var row=rows[i]=new DockPanel{Margin=new Thickness(6,2,5,2)};
            var input=inputs[i]=new TextBox{MinHeight=24,VerticalContentAlignment=VerticalAlignment.Center,
                TextAlignment=TextAlignment.Left};
            input.SetResourceReference(ForegroundProperty,"Ink");
            var name=Tool.Find("m"+i).Name;
            AutomationProperties.SetName(input,name);
            var label=new TextBlock{Text=name.Substring(0,1),Width=18,VerticalAlignment=VerticalAlignment.Center};
            label.SetResourceReference(TextBlock.ForegroundProperty,"Heading");
            row.Children.Add(label);
            void Step(int delta)
            {
                double step=new[]{.05,.5,1,.01}[Options.Unit];
                double v=Common(i)??0;
                double next=Math.Max(0,v+delta*step*Values.Factor(Options.Unit));
                if(next>1584){Feedback("边距超出范围");return;}
                Run("m"+i,next);
            }
            var spinner=new DockPanel();
            var steps=new StackPanel();
            foreach(int delta in new[]{1,-1})
            {
                var caret=new System.Windows.Shapes.Path{Data=System.Windows.Media.Geometry.Parse(
                    delta>0?"M0,3 L3,0 L6,3":"M0,0 L3,3 L6,0"),StrokeThickness=1};
                caret.SetResourceReference(System.Windows.Shapes.Shape.StrokeProperty,"Ink");
                var stepButton=Button(caret,(delta>0?"增加":"减小")+name,()=>Step(delta));
                stepButton.MinWidth=22;stepButton.MinHeight=12;
                steps.Children.Add(stepButton);
            }
            DockPanel.SetDock(steps,Dock.Right);
            spinner.Children.Add(steps);
            spinner.Children.Add(input);
            var box=new Border{Child=spinner,CornerRadius=new CornerRadius(4),BorderThickness=new Thickness(1)};
            box.SetResourceReference(Border.BorderBrushProperty,"Line");
            box.SetResourceReference(Border.BackgroundProperty,"Surface");
            row.Children.Add(box);
            cells.Children.Add(row);controls["m"+i]=input;
            input.TextChanged+=(o,e)=>{if(!refreshing && input.IsKeyboardFocused){dirty[i]=true;keys[i]=State.Key;}};
            void Commit()
            {
                if(!dirty[i])return;
                dirty[i]=false;
                try{Run("m"+i,Values.Parse(input.Text,Options.Unit),keys[i]);}
                catch(InvalidOperationException ex){Update(State,unknown);Feedback(ex.Message);}
            }
            input.LostKeyboardFocus+=(o,e)=>Commit();
            input.PreviewKeyDown+=(o,e)=>{
                switch(e.Key)
                {
                    case Key.Enter:Commit();break;
                    case Key.Escape:dirty[i]=false;Update(State,unknown);break;
                    case Key.Up:Step(1);break;
                    case Key.Down:Step(-1);break;
                    default:return;
                }
                e.Handled=true;
            };
        }
        double? Common(int i)
        {
            if(!State.Text)return null;
            double v=State.Items[0].Margins[i];
            return State.Items.All(s=>Math.Abs(s.Margins[i]-v)<.0001)?v:(double?)null;
        }
        void UpdateText(bool changed)
        {
            for(int i=0;i<3;i++)((RadioButton)controls["fit"+i]).IsChecked=State.Text && State.Items.All(s=>s.Fit==i);
            var wrap=(CheckBox)controls["wrap"];
            wrap.IsChecked=!State.Text?false:State.Items.All(s=>s.Wrap==-1)?true:State.Items.All(s=>s.Wrap==0)?false:(bool?)null;
            for(int i=0;i<4;i++)
            {
                if(changed)dirty[i]=false;
                rows[i].IsEnabled=State.Reason(Tool.Find("m"+i))==null;
                if(!dirty[i])inputs[i].Text=(Common(i)/Values.Factor(Options.Unit))?.ToString("F2")??"—";
            }
        }
        double offset;
        void ToggleSettings()
        {
            if(scroll.Content==settings)ShowTools();else ShowSettings();
        }
        public void ShowTools()
        {
            if(scroll.Content==cards)return;
            scroll.Content=cards;scroll.ScrollToVerticalOffset(offset);Update(State,unknown);
        }
        public void ShowSettings()
        {
            CloseStyleTools();
            CancelDrag();
            if(scroll.Content==cards)offset=scroll.VerticalOffset;
            Options.Launch=Options.SavedLaunch=Preferences.Load().Launch;
            settings.Children.Clear();
            void Check(Panel panel,string title,bool initial,Action<bool> apply)
            {
                var box=new CheckBox{Content=title,IsChecked=initial,MinHeight=28,MinWidth=46,
                    VerticalContentAlignment=VerticalAlignment.Center,Margin=new Thickness(3,0,3,0)};
                box.SetResourceReference(ForegroundProperty,"Ink");
                box.Click+=(o,e)=>{apply(box.IsChecked==true);Save();};
                panel.Children.Add(box);
            }
            void Section(string title)
            {
                settings.Children.Add(new TextBlock{Text=title,FontWeight=FontWeights.SemiBold,
                    FontSize=13,Margin=new Thickness(3,12,3,5)});
            }
            settings.Children.Add(Button("‹  返回设计工具","返回设计工具",ShowTools));
            Section("启动与显示");
            Check(settings,"打开演示文稿时默认显示设计工具",Options.Launch,b=>Options.Launch=b);
            Check(settings,"按选区显示相关工具组",Options.Context,b=>{Options.Context=b;ShowSettings();});
            if(ResetConfirmations!=null)
            {
                Button restore=null;
                restore=Button("恢复操作确认提示","重新显示所有勾选过“不再提示”的操作确认框",()=>{
                    try{ResetConfirmations();restore.Content="已恢复操作确认提示";}
                    catch(Exception){restore.Content="恢复失败，请重试";}
                });
                settings.Children.Add(restore);
            }
            if(PlacePane!=null)
            {
                Section("窗格位置");
                var dock=new UniformGrid{Columns=3};
                void LocationButton(string title,PanePlacement position)=>
                    dock.Children.Add(Button(title,title+" · 也可以直接拖动设计工具标题栏",()=>PlacePane(position)));
                LocationButton("停靠左侧",PanePlacement.Left);
                LocationButton("停靠右侧",PanePlacement.Right);
                LocationButton("浮动",PanePlacement.Floating);
                settings.Children.Add(dock);
            }
            Section("外观和单位");
            var themeList=new ComboBox{ItemsSource=new[]{"自动 · 跟随 PowerPoint","浅色","深色","跟随 Windows"},SelectedIndex=Options.Theme,MinHeight=29};
            themeList.SelectionChanged+=(o,e)=>{Options.Theme=themeList.SelectedIndex;theme.Apply();Save();};
            settings.Children.Add(themeList);
            var units=new ComboBox{ItemsSource=Values.Units.Select(u=>"边距单位 · "+u),SelectedIndex=Options.Unit,
                MinHeight=29,Margin=new Thickness(0,5,0,0)};
            units.SelectionChanged+=(o,e)=>unit.SelectedIndex=units.SelectedIndex;
            settings.Children.Add(units);
            Section(Options.Context?"工具组 · 固定后始终显示":"工具组");
            settings.Children.Add(Button("恢复默认分组顺序","只恢复顺序，保留显示和折叠设置",()=>{
                SetGroupOrder(Preferences.DefaultOrder());
                ShowSettings();
            }));
            foreach(int i in cards.Order)
            {
                int bit=1<<i;
                var row=new WrapPanel();
                row.Children.Add(new TextBlock{Text=Tool.Titles[i],Width=68,VerticalAlignment=VerticalAlignment.Center});
                Check(row,"显示",(Options.Hidden&bit)==0,b=>Options.Hidden^=bit);
                if(Options.Context)Check(row,"固定",(Options.Pins&bit)!=0,b=>Options.Pins^=bit);
                var exp=(Expander)groups[i].Child;
                Check(row,"折叠",!exp.IsExpanded,b=>exp.IsExpanded=!b);
                settings.Children.Add(row);
            }
#if DEBUG
            settings.Children.Add(Button("记录前值","记录选区白名单属性",()=>{Refresh?.Invoke();model.Record();}));
            settings.Children.Add(Button("比较当前","比较同页选区",()=>{Refresh?.Invoke();MessageBox.Show(model.Compare(),"选区属性差异");}));
#endif
            sequence.Visibility=Visibility.Collapsed;scroll.Content=settings;scroll.ScrollToTop();
        }
    }
}
