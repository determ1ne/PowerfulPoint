using System;
using System.Collections.Generic;
using System.Linq;

namespace PowerfulPoint
{
    internal struct Box
    {
        public double X, Y, W, H;
        public double R => X + W;
        public double B => Y + H;
        public Box(double x, double y, double w, double h) { X=x; Y=y; W=w; H=h; }
        public Box Move(double dx, double dy) => new Box(X+dx,Y+dy,W,H);
        public static Box Bounds(IEnumerable<Box> items)
        {
            var a = items.ToArray();
            double x=a.Min(b=>b.X), y=a.Min(b=>b.Y);
            return new Box(x,y,a.Max(b=>b.R)-x,a.Max(b=>b.B)-y);
        }
        public bool Near(Box b, double epsilon=.1) => Math.Abs(X-b.X)<=epsilon && Math.Abs(Y-b.Y)<=epsilon
            && Math.Abs(W-b.W)<=epsilon && Math.Abs(H-b.H)<=epsilon;
        public override string ToString() => $"{X:F2}, {Y:F2}, {W:F2}, {H:F2}";
    }

    internal class Rails
    {
        public List<double> X=new List<double>(), Y=new List<double>();
        public string Error;
        public static (double? start, double? end) Interval(IEnumerable<double> lines, double center)
        {
            var a=lines.Distinct().OrderBy(x=>x).ToArray();
            if (a.Length==0) return (null,null);
            if (center<a[0]) return (null,a[0]);
            if (center>a.Last()) return (a.Last(),null);
            if (a.Length==1) return (center,center);
            int k=Math.Min(a.Length-2, Array.FindLastIndex(a,x=>x<=center));
            return (a[k],a[k+1]);
        }
    }

    internal static class Layout
    {
        public static Box[] Plan(string id, Box[] source, Box page, bool relative, Rails guides=null)
        {
            var result=(Box[])source.Clone();
            var bounds=Box.Bounds(source);
            var target=relative ? page : bounds;
            if (id=="distX" || id=="distY")
            {
                bool x=id=="distX";
                int n=source.Length;
                if (n<(relative?2:3)) throw new InvalidOperationException("对象数量不足");
                double gap=((x?target.W:target.H)-source.Sum(b=>x?b.W:b.H))/(relative?n+1:n-1);
                double pos=(x?target.X:target.Y)+(relative?gap:0);
                foreach (int i in Enumerable.Range(0,n).OrderBy(i=>x?source[i].X:source[i].Y))
                {
                    if (x) result[i].X=pos; else result[i].Y=pos;
                    pos+=gap+(x?source[i].W:source[i].H);
                }
                return result;
            }
            if (id.StartsWith("guide"))
            {
                if (guides.Error!=null) throw new InvalidOperationException(guides.Error);
                var h=Rails.Interval(guides.X,bounds.X+bounds.W/2);
                var v=Rails.Interval(guides.Y,bounds.Y+bounds.H/2);
                double? dx=0,dy=0,w=bounds.W,t=bounds.H;
                switch(id)
                {
                    case "guideL": dx=h.start-bounds.X; break;
                    case "guideR": dx=h.end-bounds.R; break;
                    case "guideC": dx=(h.start+h.end-bounds.W)/2-bounds.X; break;
                    case "guideT": dy=v.start-bounds.Y; break;
                    case "guideB": dy=v.end-bounds.B; break;
                    case "guideM": dy=(v.start+v.end-bounds.H)/2-bounds.Y; break;
                    case "guideW": case "guideH": case "guideFill":
                        if(id!="guideH"){dx=h.start-bounds.X; w=h.end-h.start;}
                        if(id!="guideW"){dy=v.start-bounds.Y; t=v.end-v.start;}
                        break;
                    default: throw new ArgumentException(id);
                }
                if((id=="guideC" && h.start==h.end) || (id=="guideM" && v.start==v.end))
                    throw new InvalidOperationException("居中需要两条不同的参考线");
                if(dx==null || dy==null || w==null || t==null)
                    throw new InvalidOperationException("中心附近缺少所需方向的参考线");
                if((id=="guideW" || id=="guideFill") && (w<=0 || bounds.W<=0))
                    throw new InvalidOperationException("水平区间宽度为零");
                if((id=="guideH" || id=="guideFill") && (t<=0 || bounds.H<=0))
                    throw new InvalidOperationException("垂直区间高度为零");
                double sx=w==bounds.W?1:w.Value/bounds.W, sy=t==bounds.H?1:t.Value/bounds.H;
                return source.Select(b=>new Box(bounds.X+dx.Value+(b.X-bounds.X)*sx,
                    bounds.Y+dy.Value+(b.Y-bounds.Y)*sy,b.W*sx,b.H*sy)).ToArray();
            }
            for(int i=0;i<source.Length;i++)
            {
                var b=source[i];
                var a=source[0];
                var prev=result[Math.Max(i-1,0)];
                switch(id)
                {
                    case "left": b.X=target.X; break;
                    case "center": b.X=target.X+(target.W-b.W)/2; break;
                    case "right": b.X=target.R-b.W; break;
                    case "top": b.Y=target.Y; break;
                    case "middle": b.Y=target.Y+(target.H-b.H)/2; break;
                    case "bottom": b.Y=target.B-b.H; break;
                    case "width": b.W=a.W; break;
                    case "height": b.H=a.H; break;
                    case "size": b.W=a.W; b.H=a.H; break;
                    case "extendL": b.W=b.R-bounds.X; b.X=bounds.X; break;
                    case "extendT": b.H=b.B-bounds.Y; b.Y=bounds.Y; break;
                    case "extendR": b.W=bounds.R-b.X; break;
                    case "extendB": b.H=bounds.B-b.Y; break;
                    case "swap": b=source[1-i]; break;
                    case "swapXY": b.X=source[1-i].X; b.Y=source[1-i].Y; break;
                    case "snapL": if(i>0)b.X=prev.X-b.W; break;
                    case "snapR": if(i>0)b.X=prev.R; break;
                    case "snapT": if(i>0)b.Y=prev.Y-b.H; break;
                    case "snapB": if(i>0)b.Y=prev.B; break;
                    default: throw new ArgumentException(id);
                }
                result[i]=b;
            }
            return result;
        }
    }
}
