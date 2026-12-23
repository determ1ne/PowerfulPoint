using System;
using System.Collections.Generic;
using System.Linq;

namespace PowerfulPoint
{
    internal sealed class Tool
    {
        public string Id, Name, Hint;
        public int Group, Index;
        public static readonly string[] Titles={"对齐","大小","参考线布局","选择","矢量","剪贴板","吸附","旋转","拆合","文本框","文本框边距"};
        public static readonly List<Tool> All=new List<Tool>();
        static Tool()
        {
            Add(0,"left center right top middle bottom distX distY","左对齐 水平居中 右对齐 顶对齐 垂直居中 底对齐 水平分布 垂直分布","相对当前参照排列，分布按净间距等分");
            Add(1,"width height size extendL extendR extendT extendB swap swapXY","等宽 等高 等大小 向左延伸 向右延伸 向上延伸 向下延伸 位置与大小互换 只互换位置","按首项匹配尺寸，延伸至选区边界，互换仅限两项");
            Add(2,"guideL guideC guideR guideT guideM guideB guideW guideH guideFill","贴左线 区域水平居中 贴右线 贴上线 区域垂直居中 贴下线 扩至区域宽度 扩至区域高度 填满区域","以选区中心附近的现有参考线为界");
            Add(3,"group ungroup pane front forward back backward hide pointer show","组合 取消组合 选择窗格 置顶 上移一层 置底 下移一层 隐藏所选 选择对象 显示全部","对当前页操作，显示全部包含此前手动隐藏的对象");
            Add(4,"union combine fragment intersect subtract outline free release crop","联合 布尔组合 拆分 相交 剪除 文字矢量化 转自由形状 取消复合路径 裁至幻灯片范围","以首项为主形状，剪除从首项减去其余项，裁剪按页面边界");
            Add(5,"copy paste","原位复制 原位粘贴","按源页绝对坐标复制或粘贴到当前页或选中的多页");
            Add(6,"snapL snapR snapT snapB","贴到左侧 贴到右侧 贴到上方 贴到下方","首项固定，后项依次紧贴前项的");
            Add(7,"ccw cw flipH flipV","逆时针90° 顺时针90° 水平翻转 垂直翻转","各选中对象绕自身中心处理");
            Add(8,"splitChar mergeChar splitPara mergePara","按字拆分 合并文字 按段拆分 合并段落","拆分单个横排文本框，合并按来源或阅读顺序");
            Add(9,"fit0 fit1 fit2 wrap resetFit","自由调整 根据文字 溢出缩排 自动换行 重置文字适配","应用到所有选中文本容器，重置为自由调整并换行");
            Add(10,"m0 m1 m2 m3 clear reset","左边距 右边距 上边距 下边距 清空 重置","应用到所有选中文本容器，重置按同类新对象读取");
        }
        static void Add(int group,string ids,string names,string hint)
        {
            string[] labels=names.Split(' ');
            int i=0;
            foreach(var id in ids.Split(' '))
            {
                All.Add(new Tool{Id=id,Name=labels[i],Index=i,Group=group,Hint=hint+(group==6?new[]{"左边","右边","顶边","底边"}[i]:"")});
                i++;
            }
        }
        public static Tool Find(string id)=>All.First(t=>t.Id==id);
    }

    internal class Item
    {
        public int Id,Z,Fit,Wrap,SelectionIndex;
        public string Name;
        public Box Box;
        public double Angle;
        public bool Locked,Picture,CanGroup,Group,Vector,Free,TextBox,HasText,Auto,Placeholder;
        public double[] Margins;
        public override string ToString() => $"位置/尺寸 {Box}  旋转 {Angle:F1}°  层 {Z}"+
            (Margins==null?"":$"  边距 {string.Join("/",Margins.Select(n=>n.ToString("F3")))}  适配 {Fit} 换行 {Wrap}");
    }

    internal class Snapshot
    {
        public string Scope, Key, Block, ClipError;
        public int Version;
        public bool Editing, Children, Hidden, Pane, Pointer, CanFree, PageMode, Sorter;
        public Item[] Items=Array.Empty<Item>();
        public Box Page;
        public Rails Rails=new Rails();
        public int Count=>Items.Length;
        public bool Text=>Count>0 && Items.All(s=>s.Margins!=null);
        public Box[] Plan(string id)=>Layout.Plan(id,Items.Select(i=>i.Box).ToArray(),Page,PageMode,Rails);
        public string Reason(Tool t)
        {
            if(Block!=null) return Block;
            string id=t.Id;
            if(id=="pane" || id=="pointer") return (id=="pane"?Pane:Pointer)?null:"当前视图不支持此内置控件";
            if(id=="paste") return Editing||Children?"请退出文字或组内编辑":ClipError;
            if(id=="show") return Hidden&&!Sorter?null: "当前页没有可恢复的对象或处于浏览视图";
            if(Count==0) return "请先选择对象";
            if(Children) return "请退出组内编辑并选择整个对象";
            if(Editing && t.Group<9) return "请先选中文本框外框";
            if(Items.Any(i=>i.Locked)) return "请先解锁所有选中对象";
            if(t.Group>=9)
            {
                if(!Text) return "所有对象都必须支持文本设置";
                if(id=="reset" && Items.Any(i=>!i.TextBox && !i.Auto)) return "无法确定占位符或特殊对象的默认边距";
                return null;
            }
            bool rotated=Items.Any(s=>Math.Abs(s.Angle)>.001);
            switch(t.Group)
            {
                case 0:
                    if(t.Index>=6 && Count<(PageMode?2:3)) return PageMode?"至少选择两个对象":"至少选择三个对象";
                    if(!PageMode && Count<2) return "请选择幻灯片参照";
                    break;
                case 1: case 6:
                    if(id.StartsWith("swap") && Count!=2) return "需要恰好两个对象";
                    if(Count<2) return "至少选择两个对象";
                    if(rotated && id!="swapXY" && id!="swap") return "请先还原旋转";
                    break;
                case 2:
                    if(rotated) return "请先还原旋转再使用参考线";
                    try{Plan(id);}catch(InvalidOperationException e){return e.Message;}
                    break;
                case 3:
                    if(id=="group" && (Count<2 || Items.Any(i=>!i.CanGroup))) return "请选择至少两个可组合的对象";
                    if(id=="ungroup" && !Items.All(i=>i.Group)) return "仅适用于组合";
                    break;
                case 4:
                    if(rotated) return "请先还原旋转";
                    if(id=="outline") return Count==1 && Items[0].TextBox && Items[0].HasText?null:"请选择一个有文字的文本框";
                    if(id=="free") return Count==1 && Items[0].Auto && CanFree?null:"请选择可转换的预设图形";
                    if(id=="release") return Count==1 && Items[0].Free?null:"请选择一个复合自由形状";
                    if(!Items.All(i=>i.Vector && !i.HasText) || (id!="crop" && Count<2)) return "需要可运算的无文字图形，布尔运算至少两个";
                    break;
                case 8:
                    if(!Items.All(i=>i.TextBox) || rotated) return "仅支持未旋转的横排文本框";
                    if(id.StartsWith("split") ? Count!=1 || !Items[0].HasText : Count<2) return "拆分需要一个非空文本框，合并至少两个";
                    break;
            }
            return null;
        }
    }
}
