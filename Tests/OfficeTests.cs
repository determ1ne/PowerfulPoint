using System;
using System.Linq;
using P=Microsoft.Office.Interop.PowerPoint;
using O=Microsoft.Office.Core;
using static Microsoft.Office.Core.MsoTriState;

namespace PowerfulPoint
{
    static partial class Tests
    {
        static void Office(bool clipboard)
        {
            var app=(P.Application)Activator.CreateInstance(Type.GetTypeFromProgID("PowerPoint.Application"));
            var p=app.Presentations.Add(msoTrue);
            int failures=0;
            try
            {
                var w=app.ActiveWindow;
                var session=new Session(app,w);
                var slide=p.Slides.Add(1,P.PpSlideLayout.ppLayoutBlank);
                P.Shape Rect(float x,float y,float width,float height)=>slide.Shapes.AddShape(O.MsoAutoShapeType.msoShapeRectangle,x,y,width,height);
                P.Shape Text(string v)
                {
                    var t=slide.Shapes.AddTextbox(O.MsoTextOrientation.msoTextOrientationHorizontal,100,80,280,90);
                    t.TextFrame2.TextRange.Text=v;
                    return t;
                }
                void Select(params P.Shape[] shapes)
                {
                    for(int i=0;i<shapes.Length;i++){shapes[i].Select(i==0?msoTrue:msoFalse);session.Inspect();}
                }
                void Run(string id,double? val=null)
                {
                    var state=session.Inspect();
                    var msg=session.Run(state.Key,id,_=>true,val);
                    Check(msg.Contains("已执行") || msg.Contains("无需更改") || msg.Contains("已原位复制") || (msg.StartsWith("成功页")&&!msg.Contains("失败")),msg);
                }
                void Case(string name,Action test)
                {
                    try
                    {
                        slide=p.Slides.Add(p.Slides.Count+1,P.PpSlideLayout.ppLayoutBlank);
                        w.View.GotoSlide(slide.SlideIndex);
                        test(); Console.WriteLine("PASS "+name);
                    }
                    catch(Exception e){Console.WriteLine("FAIL "+name+" "+e.Message);failures++;}
                }
                Case("hover preview",()=>{
                    var a=Rect(20,20,30,20);var b=Rect(210,70,60,40);var c=Rect(220,210,20,20);
                    b.Name=a.Name;b.Rotation=35;
                    Select(a,b);
                    var old=session.Inspect();
                    session.Order.Move(1,0);
                    var state=session.Inspect();
                    Check(state.Items[0].Id==b.Id && !session.TryPreview(old,0,out _),"stale order");
                    Check(session.TryPreview(state,0,out var box) && box.W>0 && box.H>0,"missing highlight");
                    Check(Math.Abs(box.X-w.PointsToScreenPixelsX(b.Left))<2 && Math.Abs(box.Y-w.PointsToScreenPixelsY(b.Top))<2 &&
                        Math.Abs(box.W/box.H-1.5)<.1 && Equal(state.Items[0].Angle,35),"screen bounds");
                    Check(session.Inspect().Key==state.Key && slide.Shapes.Count==3 && Equal(b.Rotation,35),"preview changed selection");
                    a.Select();c.Select(msoFalse);
                    Check(!session.TryPreview(state,0,out _),"stale selection");
                });
                Case("A",()=>{
                    var a=Rect(20,20,30,20);var b=Rect(100,30,40,20);var c=Rect(210,40,50,20);
                    Select(a,b,c);Run("distX");Check(Equal(b.Left,110),"gap");
                    Run("center");Check(Equal(b.Left,120)&&Equal(c.Left,115),"center");
                    Run("left");Check(Equal(a.Left,c.Left),"left");
                });
                Case("SNR",()=>{
                    var a=Rect(10,20,100,40);var b=Rect(210,80,60,50);
                    Select(a,b);Run("swap");Check(Equal(a.Left,210)&&Equal(a.Width,60),"swap");Run("swap");
                    Run("swapXY");Check(Equal(a.Width,100),"swapXY");Run("swapXY");
                    Run("extendL");Check(Equal(b.Width,260),"extend");
                    Run("width");Run("snapR");Check(Equal(b.Left,110)&&Equal(b.Width,100),"snap");
                    for(int i=0;i<4;i++)Run("cw");
                    Run("flipH");Run("flipH");Check(Equal(a.Rotation,0)&&Equal(a.Left,10),"rotation");
                });
                Case("G",()=>{
                    p.Guides.Add(P.PpGuideOrientation.ppVerticalGuide,100);
                    slide.Master.Guides.Add(P.PpGuideOrientation.ppVerticalGuide,300);
                    slide.CustomLayout.Guides.Add(P.PpGuideOrientation.ppHorizontalGuide,50);
                    p.Guides.Add(P.PpGuideOrientation.ppHorizontalGuide,250);
                    var a=Rect(120,80,40,20);Select(a);Run("guideFill");
                    Check(Frame.ReadBox(a).Near(new Box(100,50,200,200)),"guide");
                });
                Case("L",()=>{
                    var a=Rect(0,0,30,30);var b=Rect(20,10,30,30);var c=Rect(30,30,30,30);
                    Select(a,b);Run("front");Check(a.ZOrderPosition<b.ZOrderPosition && c.ZOrderPosition==1,"layers");
                    Run("group");Run("ungroup");Run("hide");Run("show");
                    Check(Frame.All(slide).All(x=>x.Visible==msoTrue),"restore");
                });
                Case("T2",()=>{
                    var a=Text("a");var b=Text("b");a.TextFrame2.MarginLeft=0;
                    Select(a,b);Run("m0",5.66929);Check(Equal(a.TextFrame2.MarginLeft,5.66929),"margin");
                    Run("clear");Run("reset");Run("fit0");Run("fit1");Run("fit2");Run("wrap");
                    Select(a);var key=session.Inspect().Key;Select(b);
                    Check(session.Run(key,"clear",_=>true).Contains("取消"),"stale");
                });
                foreach(string kind in new[]{"Char","Para"})Case(kind,()=>{
                    var v=kind=="Char"?"设计 A😊":"第一\v行\r第二段";
                    var a=Text(v);Select(a);Run("split"+kind);Run("merge"+kind);
                    Check(slide.Shapes.Count==1 && slide.Shapes[1].TextFrame2.TextRange.Text==v,"round trip");
                });
                foreach(string cmd in new[]{"union","combine","fragment","intersect","subtract","free","crop","outline","release"})
                    Case(cmd,()=>{
                        if(cmd=="outline"){Select(Text("回O"));Run(cmd);return;}
                        var a=Rect(-10,10,100,80);
                        if(cmd=="free"||cmd=="crop"){Select(a);Run(cmd);return;}
                        var b=cmd=="release"?Rect(20,30,30,30):Rect(50,30,100,80);
                        a.Fill.ForeColor.RGB=255;b.Fill.ForeColor.RGB=65280;
                        Select(a,b);
                        if(cmd=="release")Run("combine");
                        Run(cmd);
                        if(cmd=="subtract")Check(Equal(slide.Shapes[1].Left,-10) && slide.Shapes[1].Fill.ForeColor.RGB==255,"primary");
                    });
                Case("picture",()=>{
                    var source=Rect(30,50,100,70);
                    string file=System.IO.Path.Combine(System.IO.Path.GetTempPath(),Guid.NewGuid()+".png");
                    try
                    {
                        source.Export(file,P.PpShapeFormat.ppShapeFormatPNG);
                        var pic=slide.Shapes.AddPicture(file,msoFalse,msoTrue,230,85,60,45);
                        pic.LockAspectRatio=msoTrue;
                        Select(source,pic);
                        Check(session.Inspect().Reason(Tool.Find("m0"))!=null,"mixed");
                        Run("width");
                        Check(pic.LockAspectRatio==msoTrue && Equal(pic.Width,100) && Equal(pic.Height,45),"aspect");
                        Select(pic);
                        var original=Frame.ReadBox(pic);
                        for(int i=0;i<4;i++)Run("ccw");
                        Run("flipV");Run("flipV");
                        Check(original.Near(Frame.ReadBox(pic)) && Equal(pic.Rotation,0) && pic.VerticalFlip==msoFalse,"picture");
                    }
                    finally{if(System.IO.File.Exists(file))System.IO.File.Delete(file);}
                });
                Case("locked",()=>{
                    var a=Rect(0,0,60,40);var b=Rect(80,80,30,30);Select(a,b);
                    b.Locked=msoTrue;
                    var state=session.Inspect();
                    Check(state.Reason(Tool.Find("width"))!=null && Equal(b.Width,30),"locked");
                });
                Case("rollback",()=>{
                    var a=Rect(30,20,20,20);var b=Rect(200,40,20,20);Select(a,b);
                    string msg=session.Run(session.Inspect().Key,"intersect",_=>true);
                    Check(slide.Shapes.Count==2 && a.Left==30 && b.Left==200 && !msg.Contains("已执行"),"originals");
                });
                Case("empty paragraphs",()=>{
                    Select(Text("甲\r\r乙"));Run("splitPara");Run("mergePara");
                    Check(slide.Shapes[1].TextFrame2.TextRange.Text=="甲\r\r乙","empty");
                });
                Case("curves",()=>{
                    Select(Text("回O"));Run("outline");Run("release");
                    Check(slide.Shapes.Count>=4,"paths");
                });
                Case("caret",()=>{
                    var a=Text("abc");a.TextFrame.TextRange.Characters(2,1).Select();
                    var state=session.Inspect();
                    Check(state.Editing && state.Text && state.Reason(Tool.Find("left"))!=null,state.Block??"no text");
                    Run("m0",6.25);
                });
                Case("defaultShape",()=>{
                    var a=Rect(10,10,20,20);Select(a);
                    Run("clear");Run("reset");
                    Check(a.TextFrame2.MarginLeft>0,"default");
                });
                Case("thumbnail",()=>{
                    w.ViewType=P.PpViewType.ppViewSlideSorter;
                    p.Slides.Range(new int[]{2,4,5}).Select();
                    var s=session.Inspect();
                    Check(s.Sorter && s.Key.EndsWith(string.Join(",",new[]{p.Slides[2].SlideID,p.Slides[4].SlideID,p.Slides[5].SlideID})),s.Block??"slide list");
                    w.ViewType=P.PpViewType.ppViewNormal;
                });
                if(clipboard)Case("copy",()=>{
                    Select(Rect(20,10,30,20),Rect(50,30,40,40));Run("copy");Run("paste");
                    Check(slide.Shapes.Count==4,"copy");
                    w.ViewType=P.PpViewType.ppViewSlideSorter;
                    var targets=new[]{2,4,5};var counts=targets.Select(i=>p.Slides[i].Shapes.Count).ToArray();
                    p.Slides.Range(targets).Select();Run("paste");
                    for(int i=0;i<targets.Length;i++)
                    {
                        var dest=p.Slides[targets[i]];
                        Check(dest.Shapes.Count==counts[i]+2 && Equal(dest.Shapes[counts[i]+1].Left,20),"page "+targets[i]);
                    }
                    p.Slides[2].Shapes[1].Copy();
                    Check(session.Inspect().ClipError!=null,"sequence");
                });
            }
            finally{p.Saved=msoTrue;p.Close();}
            Check(failures==0,failures+" Office cases failed");
        }
    }
}
