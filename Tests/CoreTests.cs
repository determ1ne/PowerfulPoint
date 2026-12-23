using System;
using System.Linq;
using System.Globalization;

namespace PowerfulPoint
{
    static partial class Tests
    {
        static int checks;
        static void Check(bool ok,string name)
        {
            if(!ok)throw new Exception(name);
            checks++;
        }
        static bool Equal(double a,double b)=>Math.Abs(a-b)<.001;
        [STAThread]
        static int Main(string[] args)
        {
            try
            {
                var page=new Box(0,0,960,540);
                var a=new Box(10,20,100,40); var b=new Box(210,80,60,50);
                var ab=new[]{a,b};
                var three=new[]{new Box(20,0,30,50),new Box(100,0,40,40),new Box(210,0,50,50)};
                Box[] Plan(string id)=>Layout.Plan(id,ab,page,false);
                Check(Layout.Plan("left",three,page,false).All(r=>r.X==20),"left");
                Check(Layout.Plan("center",three,page,false).All(r=>r.X+r.W/2==140),"center");
                var dist=Layout.Plan("distX",three,page,false);
                Check(dist[1].X-dist[0].R==60 && dist[2].X-dist[1].R==60,"gaps");
                dist=Layout.Plan("distY",ab,page,true);
                Check(dist[0].Y==150 && dist[1].Y==340,"page gaps");
                Check(Plan("swap")[0].Near(b) && Plan("swap")[1].Near(a),"swap");
                Check(Plan("swapXY")[0].Near(new Box(210,80,100,40)),"position");
                Check(Plan("width")[1].W==100 && Plan("extendL")[1].W==260,"size");
                Check(Plan("snapR")[1].X==110 && Plan("snapR")[1].Y==80,"snap");
                Check(Layout.Plan("snapR",new[]{a,b,a},page,false)[2].X==170,"chain");
                foreach(bool flipX in new[]{false,true})
                foreach(bool flipY in new[]{false,true})
                {
                    var segment=new LineSegment(a,0,flipX,flipY,1,2);
                    bool rising=flipX!=flipY;
                    var left=segment.Align("lineHorizontalLeft");
                    var right=segment.Align("lineHorizontalRight");
                    var top=segment.Align("lineVerticalTop");
                    var bottom=segment.Align("lineVerticalBottom");
                    Check(left.Target.Near(new Box(10,rising?60:20,100,0)) && right.Target.Near(new Box(10,rising?20:60,100,0)) &&
                        left.MoveBegin==flipX && right.MoveBegin!=flipX,"horizontal endpoints");
                    Check(top.Target.Near(new Box(rising?110:10,20,0,40)) && bottom.Target.Near(new Box(rising?10:110,20,0,40)) &&
                        top.MoveBegin==flipY && bottom.MoveBegin!=flipY,"vertical endpoints");
                }
                var clockwise=new LineSegment(new Box(10,40,100,0),90,false,false);
                Check(clockwise.Align("lineHorizontalRight").Degenerate && !clockwise.Align("lineVerticalTop").Changed,
                    "perpendicular and aligned lines");
                var g=new Rails{X={100,300},Y={50,250}};
                Box Guide(string id,Box r)=>Layout.Plan(id,new[]{r},page,false,g)[0];
                var start=new Box(120,80,40,20);
                Check(Guide("guideM",Guide("guideC",start)).Near(new Box(180,140,40,20)),"guide center");
                Check(Guide("guideFill",start).Near(new Box(100,50,200,200)),"fill");
                Check(Rails.Interval(new double[]{1,2,2,3},2).end==3 && Rails.Interval(g.X,300).start==100,"exact");
                g.X.Remove(300);
                try{Guide("guideW",start);throw new Exception("missing");}catch(InvalidOperationException){checks++;}
                Check(Values.Parts("设计 A😊",false).Count()==5 && Values.Parts("👩‍👩‍👧‍👦é🇨🇳",false).Count()==3,"graphemes");
                Check(Values.Parts("a\vb\r\rc",true).Count()==3,"paras");
                Check(Values.Reading(new[]{b,a}).First()==1,"reading");
                var order=new Order();
                order.Update("a",new[]{2});order.Update("a",new[]{1,2});
                Check(order.Ids.First()==2 && !order.Unknown,"incremental");
                order.Update("b",new[]{1,2});Check(order.Unknown,"marquee");
                var culture=CultureInfo.CurrentCulture;
                CultureInfo.CurrentCulture=new CultureInfo("de-DE");
                Check(Equal(Values.Parse("0,20",0),5.66929),"decimal");
                CultureInfo.CurrentCulture=culture;
                foreach(string v in new[]{"","-1","NaN","Infinity","1e300","abc"})
                    try{Values.Parse(v,0);throw new Exception("invalid value");}catch(InvalidOperationException){checks++;}
                Check(Tool.All.Select(t=>t.Id).Distinct().Count()==Tool.All.Count,"unique IDs");
                Check(ColorMath.Parse("#0ac1Ef",out int rgb) && ColorMath.Hex(rgb)=="0AC1EF" &&
                    ColorMath.SwapRedBlue(rgb)==0xefc10a,"RGB, HEX and Office color order");
                Check(!ColorMath.Parse("fg0101",out _) && !ColorMath.Parse("ffe",out _),"invalid HEX");
                Check(ColorMath.Hsl(120,1,.5)==0x00ff00 && ColorMath.Hsv(240,1,1)==0x0000ff &&
                    ColorMath.Hsl(360,1,.5)==0xff0000 && ColorMath.Components(0,53).hue==53,"hue");
                foreach(int color in new[]{0,0xffffff,0x808080,0x4d23da,0x14ef77,0xff5722,0xfeffff,0x010001})
                {
                    var c=ColorMath.Components(color);
                    Check(ColorMath.Hsl(c.hue,c.saturation,c.light)==color &&
                        ColorMath.Hsv(c.hue,c.sv,c.value)==color,"color round trip");
                }
                foreach(int seed in new[]{0,0xffffff,0x808080,0xffff00,0x1458da,0xff0000,0x00ff00,0x0000ff,0x0da473})
                {
                    var palette=new Palette(seed);
                    var colors=palette.Colors;
                    Check(colors.Length==20 && colors[2]==seed && colors.All(c=>c>=0 && c<=0xffffff) &&
                        colors.Skip(5).Take(5).Contains(seed),"seed preservation and gamut");
                    Check(colors.SequenceEqual(new Palette(seed).Colors),"repeatable palette");
                    Check(colors.Skip(5).Take(5).Distinct().Count()==5,"separate tonal steps");
                }
                var red=Oklch.Coordinates(0xff0000);
                Check(Equal(red.light,.627955) && Equal(red.chroma,.257683) && Equal(red.hue,29.234),"OKLCH red");
                Check(Oklch.Coordinates(0x777777,256).hue==256 && Oklch.Coordinates(0xffffff).chroma==0,
                    "neutral hue retention");
                bool roundTrip=true;
                for(int r=0;r<256;r+=17)
                for(int g0=0;g0<256;g0+=17)
                for(int b0=0;b0<256;b0+=17)
                {
                    int code=ColorMath.Rgb(r,g0,b0);
                    var c=Oklch.Coordinates(code);
                    if(Oklch.Tone(c.light,c.chroma,c.hue)!=code)roundTrip=false;
                }
                Check(roundTrip,"4096 sRGB colors through OKLCH");
                var mapped=Oklch.Coordinates(Oklch.Tone(.65,.4,150,out bool clipped));
                Check(clipped && Math.Abs(mapped.light-.65)<.003 && mapped.chroma<.4 &&
                    Math.Abs(mapped.hue-150)<1,"out-of-gamut OKLCH");
                var grey=new Palette(0x777777);
                Check(grey.Neutral && grey.Colors.Skip(5).Take(5).All(c=>c%0x010101==0),"neutral tonal steps");
                var blue=new Palette(0x1458da);
                Check(!blue.Neutral && blue.Colors[0]==0xeff5ff && blue.Colors[3]==0xc18c00 &&
                    blue.Colors[4]==0x172031,"blue slide roles");
                Console.WriteLine("Core PASS "+checks);
#if OFFICE
                Office(args.Contains("True"));
#endif
                return 0;
            }catch(Exception e){Console.Error.WriteLine(e);return 1;}
        }
    }
}
