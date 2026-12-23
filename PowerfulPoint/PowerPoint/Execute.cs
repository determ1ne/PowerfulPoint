using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using P=Microsoft.Office.Interop.PowerPoint;
using O=Microsoft.Office.Core;
using static Microsoft.Office.Core.MsoTriState;

namespace PowerfulPoint
{
    internal sealed partial class Session
    {
        int completed, current;
        bool writing;
        void Begin()
        {
            if(writing)return;
            app.StartNewUndoEntry(); writing=true;
        }
        public string Run(string key, string id, Func<string,bool> confirm, double? value=null, StyleEntry style=null)
        {
            if(Busy)return "上一条命令尚未完成";
            Busy=true;
            completed=current=0; writing=false;
            try
            {
                var t=Tool.Find(id);
                Frame Check()
                {
                    var frame=Read();
                    if(frame.State.Key!=key) throw new InvalidOperationException("选区已改变，本次操作已取消");
                    string reason=frame.State.Reason(t);
                    if(reason!=null)throw new InvalidOperationException(reason);
                    return frame;
                }
                var f=Check();
                var s=f.State;
                string warning=null;
                if(t.Group==Tool.LineGroup)
                {
                    int links=s.Items.Count(i=>i.Segment.Value.Align(id).Disconnect);
                    if(links>0)warning=$"需要移动的端点中有 {links} 个已连接到形状。对齐会断开这些端点的连接，固定端和形状保持原位。继续吗？";
                }
                if(t.Group==4 || t.Group==8)
                {
                    if(id=="crop" && s.Items.All(i=>Inside(i.Box,s.Page)))return "所有对象均在页内";
                    warning=(id=="crop"?$"将清除 {s.Items.Count(i=>Outside(i.Box,s.Page))} 个完全在页外的对象。":"")
                        +(id=="outline"?"字形转换后文字将不可编辑。":"")
                        +(id=="release"?"内孔也会成为独立的填充路径。":"")
                        +"转换会替换原对象，可能影响格式、动画和连接关系。继续吗？";
                }
                if((t.Group==1 || t.Group==2) && s.Items.Any(i=>i.Picture) && id!="swapXY"
                    && (t.Group==1 || t.Index>=6))warning="强制改变尺寸可能改变图片比例。继续吗？";
                if(id=="group" || id=="ungroup")warning="组合或解组可能影响动画和连接关系。继续吗？";
                if(warning!=null)
                {
                    if(!confirm(warning))return "已取消";
                    f=Check();
                    if(!f.State.Items.Select(i=>i.Box).SequenceEqual(s.Items.Select(i=>i.Box)))
                        return "位置或尺寸已变化，请重新操作";
                    if(t.Group==Tool.LineGroup && !f.State.Items.Select(i=>i.Segment).SequenceEqual(s.Items.Select(i=>i.Segment)))
                        return "线段方向或连接已变化，请重新操作";
                }
                switch(t.Group)
                {
                    case 0: case 1: case 2: case 6: Arrange(f,t); break;
                    case 3: Layers(f,id); break;
                    case 4: case 8: Replace(f,t); break;
                    case 5: return id=="copy"?Copy(f):Paste(f);
                    case Tool.LineGroup: AlignLines(f,id);break;
                    case Tool.StyleGroup:
                        if(id=="shapeFormat"){BuiltIn(FormatId);return "设置形状格式";}
                        if(id=="copyStyle")return CaptureStyle(f,style);
                        if(id=="pasteStyle"){PasteStyle(f,style??StyleBook.Copied);break;}
                        ApplyStyle(f,id,value);
                        break;
                    case 7:
                        Begin();
                        foreach(var shape in f.Shapes)
                        {
                            current=shape.Id;
                            if(t.Index<2)shape.IncrementRotation(t.Index==0?-90:90);
                            else shape.Flip(t.Index==2?O.MsoFlipCmd.msoFlipHorizontal:O.MsoFlipCmd.msoFlipVertical);
                            completed++;
                        }
                        break;
                    default: TextSettings(f,t,value);break;
                }
                return t.Name+(writing?" · 已执行":t.Group==3?"":" · 无需更改");
            }
            catch(Exception e)
            {
                #if OFFICE
                if(e is COMException)Console.WriteLine(e.ToString());
#endif
                string reason=e is COMException ? $"PowerPoint 拒绝操作（{e.HResult:X8}）":e.Message;
                return !writing?reason:$"{reason}。已完成 {completed} 项"+(current==0?"":$"，对象 #{current}")+"。请检查结果，必要时按 Ctrl+Z。";
            }
            finally{Busy=false;}
        }
        static void Place(P.Shape shape,Box target)
        {
            var b=Frame.ReadBox(shape);
            if(Math.Abs(b.W-target.W)>.001 || Math.Abs(b.H-target.H)>.001)
            {
                var original=shape.LockAspectRatio;
                try
                {
                    if(original!=msoFalse)shape.LockAspectRatio=msoFalse;
                    if(Math.Abs(b.W-target.W)>.001)shape.Width=(float)target.W;
                    if(Math.Abs(b.H-target.H)>.001)shape.Height=(float)target.H;
                }
                finally{if(original!=msoFalse)shape.LockAspectRatio=original;}
            }
            if(Math.Abs(shape.Left-target.X)>.001)shape.Left=(float)target.X;
            if(Math.Abs(shape.Top-target.Y)>.001)shape.Top=(float)target.Y;
            if(!Frame.ReadBox(shape).Near(target))throw new InvalidOperationException("实际位置或尺寸不符，请检查自动适应和锁定状态");
        }
        void Arrange(Frame f,Tool t)
        {
            var s=f.State;
            var plan=s.Plan(t.Id);
            var original=s.Items.Select(i=>i.Box).ToArray();
            if(plan.Zip(original,(a,b)=>a.Near(b,.001)).All(v=>v))return;
            for(int i=0;i<plan.Length;i++)
            {
                var a=plan[i]; var b=original[i];
                if((a.W!=b.W || a.H!=b.H) && (a.W<=0 || a.H<=0 || a.W>4032 || a.H>4032
                    || s.Items[i].Fit==1 || f.Shapes[i].LockAspectRatio==msoTriStateMixed))
                    throw new InvalidOperationException("无法安全调整尺寸，请检查零宽高、尺寸上限、混合锁定或根据文字调整设置");
            }
            Begin();
            try
            {
                if(t.Group==0)
                {
                    var relative=s.PageMode?msoTrue:msoFalse;
                    try
                    {
                        if(t.Index<6)f.Range.Align((O.MsoAlignCmd)t.Index,relative);
                        else f.Range.Distribute((O.MsoDistributeCmd)(t.Index-6),relative);
                    }
                    catch(COMException){ /* Some hosts reject single-shape align. Use the computed plan. */ }
                }
                for(int i=0;i<plan.Length;i++)
                {
                    current=s.Items[i].Id;
                    Place(f.Shapes[i],plan[i]); completed++;
                }
            }
            catch
            {
                for(int i=0;i<plan.Length;i++)
                    try{Place(f.Shapes[i],original[i]);}catch(COMException){}catch(InvalidOperationException){}
                throw;
            }
        }
        void Layers(Frame f,string id)
        {
            if(id=="pane"||id=="pointer"){BuiltIn(id=="pane"?PaneId:PointerId);return;}
            if(id=="group"){Begin(); f.Range.Group().Select(); return;}
            if(id=="ungroup"){Begin(); f.Range.Ungroup().Select(); return;}
            if(id=="hide" || id=="show")
            {
                var list=id=="hide"?f.Shapes:Frame.All(f.Slide).Where(x=>x.Visible==msoFalse).ToArray();
                if(list.Any(Frame.Locked))throw new InvalidOperationException("请先解锁对象");
                foreach(var x in list)
                {
                    current=x.Id;Begin();x.Visible=id=="show"?msoTrue:msoFalse;completed++;
                }
                if(id=="hide")window.Selection.Unselect();
                return;
            }
            bool up=id=="front"||id=="forward", end=id=="front"||id=="back";
            var order=Frame.All(f.Slide).OrderBy(x=>x.ZOrderPosition).Select(x=>x.Id).ToList();
            var selected=new HashSet<int>(f.Shapes.Select(x=>x.Id));
            var sorted=f.Shapes.OrderBy(x=>x.ZOrderPosition).ToArray();
            if(up!=end) Array.Reverse(sorted);
            var desired=up?order.Where(i=>!selected.Contains(i)).Concat(order.Where(selected.Contains)):
                order.Where(selected.Contains).Concat(order.Where(i=>!selected.Contains(i)));
            if(end && order.SequenceEqual(desired))return;
            foreach(var x in sorted)
            {
                current=x.Id;
                int adjacent=order.IndexOf(current)+(up?1:-1);
                if(!end && (adjacent<0 || adjacent>=order.Count || selected.Contains(order[adjacent])))continue;
                Begin();
                x.ZOrder(up?(end?O.MsoZOrderCmd.msoBringToFront:O.MsoZOrderCmd.msoBringForward):
                    (end?O.MsoZOrderCmd.msoSendToBack:O.MsoZOrderCmd.msoSendBackward));
                order.Remove(current); order.Insert(x.ZOrderPosition-1,current); completed++;
            }
        }

        [DllImport("user32.dll")] static extern uint GetClipboardSequenceNumber();
        sealed class Record
        {
            public uint Serial;
            public string Source;
            public Box Bounds;
            public Box[] Relative;
        }
        static Record clip;
        static bool ValidClip=>clip!=null && clip.Serial!=0 && clip.Serial==GetClipboardSequenceNumber();
        string Copy(Frame f)
        {
            clip=null;
            var b=Box.Bounds(f.State.Items.Select(i=>i.Box));
            f.Range.Copy();
            clip=new Record{Serial=GetClipboardSequenceNumber(),Source=f.State.Scope,Bounds=b,
                Relative=f.State.Items.Select(i=>i.Box.Move(-b.X,-b.Y)).ToArray()};
            return ValidClip?"已原位复制 "+f.Shapes.Length+" 个对象":"无法验证剪贴板，请重新复制";
        }
        string Paste(Frame f)
        {
            var ok=new List<int>();var bad=new List<string>();
            foreach(int id in f.Targets)
            {
                P.ShapeRange pasted=null;
                string label="ID "+id;
                try
                {
                    var slide=document.Slides.FindBySlideID(id);
                    label=slide.SlideIndex.ToString();
                    if(!ValidClip)throw new InvalidOperationException("剪贴板已改变");
                    Begin(); pasted=slide.Shapes.Paste();
                    var members=Enumerable.Range(1,pasted.Count).Select(i=>pasted[i]).ToArray();
                    var b=Box.Bounds(members.Select(Frame.ReadBox));
                    var remaining=clip.Relative.ToList();
                    foreach(var member in members)
                    {
                        var r=Frame.ReadBox(member).Move(-b.X,-b.Y);
                        int k=remaining.FindIndex(other=>other.Near(r));
                        if(k<0)throw new InvalidOperationException("粘贴后布局改变");
                        remaining.RemoveAt(k);
                        Place(member,r.Move(clip.Bounds.X,clip.Bounds.Y));
                    }
                    if(remaining.Count!=0)throw new InvalidOperationException("对象数不符");
                    ok.Add(slide.SlideIndex);
                }
                catch(Exception e)
                {
                    try{pasted?.Delete();}catch(COMException){label+="（请检查残留）";}
                    bad.Add(label+(e is InvalidOperationException?" "+e.Message:""));
                }
            }
            return "成功页 "+(ok.Count==0?"无":string.Join("、",ok))+(bad.Count==0?"":"，失败页 "+string.Join("、",bad)+"。请仅重试失败页");
        }
    }
}
