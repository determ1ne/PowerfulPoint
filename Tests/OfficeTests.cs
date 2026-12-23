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
                Case("editable window alongside Protected View",()=>{
                    var line=slide.Shapes.AddLine(30,60,210,67);
                    Select(line);
                    var key=session.Inspect().Key;
                    var path=System.IO.Path.Combine(System.IO.Path.GetTempPath(),Guid.NewGuid().ToString("N")+".pptx");
                    P.ProtectedViewWindow other=null;
                    try
                    {
                        p.SaveCopyAs(path,P.PpSaveAsFileType.ppSaveAsOpenXMLPresentation,msoFalse);
                        other=app.ProtectedViewWindows.Open(path,"",msoFalse);
                        for(int i=0;i<2;i++)
                        {
                            other.Activate();
                            Check(other.Active==msoTrue && session.Inspect().Block!=null,"inactive session");
                            var blocked=session.Run(key,"lineHorizontalLeft",_=>true);
                            Check(!blocked.Contains("已执行") && Equal(line.Height,7),"no writes from inactive pane");
                            w.Activate();
                            var state=session.Inspect();
                            Check(state.Block==null && state.Count==1 && state.Items[0].Id==line.Id,
                                state.Block??"lost normal selection");
                        }
                        Run("lineHorizontalLeft");
                        Check(Equal(line.Height,0) && other.Active==msoFalse,"edit with protected file still open");
                    }
                    finally
                    {
                        other?.Close();
                        System.IO.File.Delete(path);
                    }
                });
                Case("line anchors and arrows",()=>{
                    P.Shape Arrow(float x1,float y1,float x2,float y2)
                    {
                        var line=slide.Shapes.AddLine(x1,y1,x2,y2);
                        line.Line.EndArrowheadStyle=O.MsoArrowheadStyle.msoArrowheadTriangle;
                        return line;
                    }
                    var a=Arrow(300,45,70,50);
                    var b=Arrow(70,110,300,118);
                    int id=a.Id;
                    a.LockAspectRatio=msoTrue;
                    Select(a,b);Run("lineHorizontalLeft");
                    Check(a.Id==id && Equal(a.Height,0) && Equal(a.Top,50) && Equal(a.Width,230) &&
                        a.HorizontalFlip==msoTrue && a.Line.EndArrowheadStyle==O.MsoArrowheadStyle.msoArrowheadTriangle &&
                        a.LockAspectRatio==msoTrue && Equal(b.Top,110) && Equal(b.Height,0),"batch fixed left");
                    Check(session.Inspect().Reason(Tool.Find("lineVerticalTop"))!=null,"avoid collapse");
                    var c=Arrow(50,160,305,167);
                    Select(c);Run("lineHorizontalRight");
                    Check(Equal(c.Top,167) && Equal(c.Height,0) && Equal(c.Width,255),"fixed right");
                    var d=slide.Shapes.AddConnector(O.MsoConnectorType.msoConnectorStraight,380,330,375,70);
                    Select(d);Run("lineVerticalTop");
                    Check(Equal(d.Left,375) && Equal(d.Width,0) && Equal(d.Height,260) && d.VerticalFlip==msoTrue,"fixed top");
                    var e=Arrow(445,80,435,325);
                    Select(e);Run("lineVerticalBottom");
                    Check(Equal(e.Left,435) && Equal(e.Width,0) && Equal(e.Height,245),"fixed bottom");
                    var rotated=Arrow(500,150,600,150);
                    rotated.Rotation=120;
                    Select(rotated);Run("lineVerticalTop");
                    Check(Equal(rotated.Left,575) && Equal(rotated.Top,150-25*Math.Sqrt(3)) &&
                        Equal(rotated.Width,0) && Equal(rotated.Height,50*Math.Sqrt(3)) && rotated.VerticalFlip==msoFalse,
                        "rotation in slide coordinates");
                    var elbow=slide.Shapes.AddConnector(O.MsoConnectorType.msoConnectorElbow,20,20,100,80);
                    Select(a,elbow);
                    Check(session.Inspect().Reason(Tool.Find("lineHorizontalLeft"))!=null,"elbow in selection");
                });
                Case("connected line anchors",()=>{
                    var a=Rect(30,50,80,40);var b=Rect(360,64,80,40);
                    var line=slide.Shapes.AddLine(110,70,360,84);
                    var cf=line.ConnectorFormat;
                    cf.BeginConnect(a,4);cf.EndConnect(b,2);
                    Select(line);
                    var key=session.Inspect().Key;
                    var result=session.Run(key,"lineHorizontalRight",_=>false);
                    Check(result=="已取消" && cf.BeginConnected==msoTrue && cf.EndConnected==msoTrue &&
                        Equal(line.Height,14),"cancel before disconnect");
                    Run("lineHorizontalRight");
                    Check(cf.BeginConnected==msoFalse && cf.EndConnected==msoTrue && cf.EndConnectedShape.Id==b.Id &&
                        Equal(line.Top,84) && Equal(line.Height,0) && Equal(a.Top,50) && Equal(b.Top,64),"keep fixed connection");
                    var rising=slide.Shapes.AddLine(115,280,110,90);
                    rising.ConnectorFormat.BeginConnect(b,3);
                    Select(rising);
                    result=session.Run(session.Inspect().Key,"lineVerticalBottom",_=>false);
                    Check(result.Contains("已执行") && rising.ConnectorFormat.BeginConnected==msoTrue &&
                        Equal(rising.Left,400) && Equal(rising.Width,0),"fixed bottom connection without confirmation");
                });
                Case("shape styles",()=>{
                    var a=Rect(20,20,160,80);var b=Text("One\rTwo");
                    a.TextFrame.TextRange.Text="Three";
                    a.Line.Weight=3;
                    a.Fill.TwoColorGradient(O.MsoGradientStyle.msoGradientHorizontal,1);
                    Select(a,b);
                    Check(!session.Inspect().CommonStyle("fillColor").HasValue,"gradient shown as solid");
                    for(int i=0;i<9;i++)
                    {
                        Run("textAlign",i);
                        Check(session.Inspect().CommonStyle("textAlign")==i,"alignment "+i);
                    }
                    Check(a.TextFrame2.VerticalAnchor==O.MsoVerticalAnchor.msoAnchorBottom &&
                        b.TextFrame.TextRange.ParagraphFormat.Alignment==P.PpParagraphAlignment.ppAlignRight,"bottom right");
                    Run("fillColor",0xb51923);Run("lineColor",0x158ced);
                    Check(a.Fill.ForeColor.RGB==0x2319b5 && b.Line.ForeColor.RGB==0xed8c15 &&
                        Equal(a.Line.Weight,3) && session.Inspect().CommonStyle("fillColor")==0xb51923,"shape colors");
                    Run("fillColor",ColorMath.None);Run("lineColor",ColorMath.None);
                    Check(a.Fill.Visible==msoFalse && b.Line.Visible==msoFalse,"remove color");
                    Run("lineColor",0);Run("fillColor",0xffffff);
                    Check(session.Inspect().CommonStyle("lineColor")==0 &&
                        session.Inspect().CommonStyle("fillColor")==0xffffff,"restore black and white");
                });
                Case("selective styles and library",()=>{
                    var source=Rect(25,20,150,60);
                    var a=Text("Target");var b=Rect(250,140,140,80);
                    source.TextFrame.TextRange.Text="SecretText";
                    source.TextFrame.TextRange.Font.Size=25;
                    source.TextFrame.TextRange.Font.Bold=msoTrue;
                    source.TextFrame.TextRange.ParagraphFormat.Alignment=P.PpParagraphAlignment.ppAlignRight;
                    source.TextFrame2.VerticalAnchor=O.MsoVerticalAnchor.msoAnchorBottom;
                    source.TextFrame2.MarginLeft=19;
                    source.Fill.Solid();source.Fill.ForeColor.RGB=0x564C00;source.Fill.Transparency=.28f;
                    source.Line.Visible=msoTrue;source.Line.Weight=4;source.Line.ForeColor.RGB=0x8181AA;
                    source.Line.DashStyle=O.MsoLineDashStyle.msoLineDash;
                    source.Shadow.Visible=msoTrue;source.Shadow.OffsetX=6;
                    a.TextFrame2.AutoSize=O.MsoAutoSize.msoAutoSizeNone;
                    a.TextFrame2.MarginLeft=4;
                    a.TextFrame.TextRange.Font.Size=15;
                    a.TextFrame.TextRange.Characters(2,2).Font.Size=20;
                    var old=session.StyleBook;
                    var dir=System.IO.Path.Combine(System.IO.Path.GetTempPath(),"PowerfulPointStyles-"+Guid.NewGuid().ToString("N"));
                    var library=session.StyleBook=new StyleLibrary(dir);
                    string Capture(StyleParts parts,string name=null)
                    {
                        Select(source);
                        return session.Run(session.Inspect().Key,"copyStyle",_=>true,null,new StyleEntry(parts,name));
                    }
                    void Paste(StyleEntry entry=null)
                    {
                        var result=session.Run(session.Inspect().Key,"pasteStyle",_=>true,null,entry);
                        Check(result.Contains("已执行"),result);
                    }
                    try
                    {
                        var result=Capture(StyleParts.Appearance);
                        Check(result=="已复制样式",result);
                        source.Fill.ForeColor.RGB=0;
                        Select(a,b);Paste();
                        Check(a.Fill.ForeColor.RGB==0x564C00 && Equal(b.Fill.Transparency,.28) &&
                            Equal(a.Line.Weight,4) && b.Line.DashStyle==source.Line.DashStyle &&
                            Equal(b.Shadow.OffsetX,6) && Equal(a.TextFrame2.MarginLeft,4) &&
                            Equal(a.TextFrame.TextRange.Characters(2,2).Font.Size,20),"appearance only");
                        Check(session.Inspect().Reason(Tool.Find("copyStyle"))!=null,"multi source");
                        var original=library.Copied;
                        Check(!Capture(0).Contains("已复制") && library.Copied==original,"empty copy replaced last style");
                        var other=app.Presentations.Add(msoTrue);
                        try
                        {
                            var another=other.Slides.Add(1,P.PpSlideLayout.ppLayoutBlank);
                            var target=another.Shapes.AddShape(O.MsoAutoShapeType.msoShapeOval,20,20,140,80);
                            target.Select();
                            var receiver=new Session(app,app.ActiveWindow){StyleBook=library};
                            var state=receiver.Inspect();
                            result=receiver.Run(state.Key,"pasteStyle",_=>true);
                            Check(result.Contains("已执行") && target.Fill.ForeColor.RGB==0x564C00,"cross-document "+result);
                        }
                        finally{other.Saved=msoTrue;other.Close();w.Activate();}
                        var parts=StyleParts.Font|StyleParts.Margins;
                        result=Capture(parts,"Selected");
                        Check(result.Contains("已保存") && library.Copied==original,result);
                        Check(!Capture(parts,"selected").Contains("已保存"),"duplicate style");
                        var custom=new StyleLibrary(dir).Read(out var errors).Single();
                        Check(errors==0 && custom.Parts==parts,"persisted fields");
                        Select(a);Paste(custom);
                        Check(a.Fill.ForeColor.RGB==0x564C00 && Equal(a.TextFrame2.MarginLeft,19) &&
                            Equal(a.TextFrame.TextRange.Font.Size,25) && a.TextFrame.TextRange.Text=="Target","custom fields");
                        library.Delete(custom);
                        source.Fill.TwoColorGradient(O.MsoGradientStyle.msoGradientHorizontal,1);
                        source.Fill.GradientStops.Insert(0x586B84,.45f,.25f,2);
                        source.Fill.GradientAngle=35;
                        result=Capture(StyleParts.AllFields,"Gradient");
                        Check(result.Contains("已保存"),result);
                        var gradient=library.Read(out errors).Single();
                        Select(a);Paste(gradient);
                        Check(a.Fill.Type==O.MsoFillType.msoFillGradient && a.Fill.GradientStops.Count==3 &&
                            a.Fill.GradientStops[2].Color.RGB==0x586B84 && Equal(a.Fill.GradientStops[2].Transparency,.25) &&
                            Equal(a.Fill.GradientAngle,35) && a.TextFrame.TextRange.ParagraphFormat.Alignment==
                            P.PpParagraphAlignment.ppAlignRight,"all individual fields and gradient");
                        library.Delete(gradient);
                        int docs=app.Presentations.Count;
                        result=Capture(StyleParts.Native,"Full");
                        Check(result.Contains("已保存") && docs==app.Presentations.Count,result);
                        source.Delete();
                        var saved=new StyleLibrary(dir).Read(out errors).Single();
                        Select(a,b);Paste(saved);
                        Check(docs==app.Presentations.Count && b.Fill.Type==O.MsoFillType.msoFillGradient &&
                            Equal(b.TextFrame2.MarginLeft,19) && a.TextFrame.TextRange.Text=="Target" &&
                            Equal(b.TextFrame.TextRange.Font.Size,25),"native style from saved sample");
                        library.Delete(saved);
                        Check(library.Read(out errors).Count==0 && errors==0,"library clean");
                    }
                    finally
                    {
                        session.StyleBook=old;
                        if(System.IO.Directory.Exists(dir))System.IO.Directory.Delete(dir,true);
                    }
                });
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
