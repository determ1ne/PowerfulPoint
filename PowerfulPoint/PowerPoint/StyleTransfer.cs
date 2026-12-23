using System;
using System.IO;
using P=Microsoft.Office.Interop.PowerPoint;
using O=Microsoft.Office.Core;
using static Microsoft.Office.Core.MsoTriState;

namespace PowerfulPoint
{
    internal sealed partial class Session
    {
        public StyleLibrary StyleBook {get;set;}=new StyleLibrary();

        string CaptureStyle(Frame frame,StyleEntry request)
        {
            if(request==null || !StyleEntry.ValidParts(request.Parts))
                throw new InvalidOperationException("请至少选择一项样式属性");
            var entry=new StyleEntry(request.Parts,request.Name);
            var source=frame.Shapes[0];
            if(entry.Parts==StyleParts.Native || entry.Includes(StyleParts.Fill))
                entry.Swatch=frame.State.Items[0].FillColor;
            if(entry.Parts==StyleParts.Native)
            {
                if(source.Fill.Visible==msoTrue && (source.Fill.Type==O.MsoFillType.msoFillPicture ||
                    source.Fill.Type==O.MsoFillType.msoFillTextured))
                    throw new InvalidOperationException("暂不支持图片或纹理填充，请自定义并取消勾选填充");
                entry.Sample=MakeSample(source);
            }
            else entry.ReadFields(source);
            if(entry.Name!=null)
            {
                StyleBook.Save(entry);
                return "样式已保存 · "+entry.Name;
            }
            StyleBook.Copied=entry;
            return "已复制样式";
        }

        void PasteStyle(Frame frame,StyleEntry entry)
        {
            if(entry==null)throw new InvalidOperationException("请先复制样式");
            void Apply()
            {
                foreach(var shape in frame.Shapes)
                {
                    current=shape.Id;
                    Begin();
                    if(entry.Parts==StyleParts.Native)shape.Apply();
                    else entry.WriteFields(shape);
                    completed++;
                }
            }
            if(entry.Parts!=StyleParts.Native){Apply();return;}
            // PowerPoint loses some text attributes if the source is closed
            // between PickUp and Apply. Re-open only for the duration of this paste.
            WithSample(entry.Sample,(doc,path)=>{
                if(doc.Slides.Count!=1 || doc.Slides[1].Shapes.Count!=1)
                    throw new InvalidOperationException("完整样式的样例无效");
                doc.Slides[1].Shapes[1].PickUp();
                Apply();
            });
        }

        string MakeSample(P.Shape source)
        {
            string sample=null;
            WithSample(null,(doc,path)=>{
                var slide=doc.Slides.Add(1,P.PpSlideLayout.ppLayoutBlank);
                var token=slide.Shapes.AddShape(O.MsoAutoShapeType.msoShapeRectangle,20,20,220,70);
                token.TextFrame.TextRange.Text="Aa";
                source.PickUp();
                token.Apply();
                doc.SaveAs(path,P.PpSaveAsFileType.ppSaveAsOpenXMLPresentation,msoFalse);
                sample=Convert.ToBase64String(File.ReadAllBytes(path));
            });
            return sample;
        }

        void WithSample(string sample,Action<P.Presentation,string> work)
        {
            string path=Path.Combine(Path.GetTempPath(),"PowerfulPoint-"+Guid.NewGuid().ToString("N")+".pptx");
            P.Presentation doc=null;
            try
            {
                if(sample==null)doc=app.Presentations.Add(msoFalse);
                else
                {
                    File.WriteAllBytes(path,Convert.FromBase64String(sample));
                    doc=app.Presentations.Open(path,msoTrue,msoFalse,msoFalse);
                }
                work(doc,path);
            }
            finally
            {
                try{if(doc!=null){doc.Saved=msoTrue;doc.Close();}}
                finally{File.Delete(path);}
            }
        }
    }
}
