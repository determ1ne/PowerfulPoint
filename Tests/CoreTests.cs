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
                Console.WriteLine("Core PASS "+checks);
#if OFFICE
                Office(args.Contains("True"));
#endif
                return 0;
            }catch(Exception e){Console.Error.WriteLine(e);return 1;}
        }
    }
}
