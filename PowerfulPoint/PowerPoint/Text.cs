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
        double[] Defaults(Frame f,P.Shape shape)
        {
            if(shape.Type==O.MsoShapeType.msoAutoShape)
                return Frame.Margins(document.DefaultShape.TextFrame2);
            var scratch=app.Presentations.Add(msoFalse);
            try
            {
                var design=scratch.Designs.Clone(f.Slide.Design);
                var slide=scratch.Slides.Add(1,P.PpSlideLayout.ppLayoutBlank);
                slide.Design=design;
                var box=slide.Shapes.AddTextbox(O.MsoTextOrientation.msoTextOrientationHorizontal,0,0,100,50);
                return Frame.Margins(box.TextFrame2);
            }
            finally{scratch.Saved=msoTrue;scratch.Close();}
        }
        static void Margin(P.TextFrame2 frame,int side,float v)
        {
            switch(side)
            {
                case 0:frame.MarginLeft=v;break;
                case 1:frame.MarginRight=v;break;
                case 2:frame.MarginTop=v;break;
                case 3:frame.MarginBottom=v;break;
            }
        }
        void TextSettings(Frame f,Tool t,double? value)
        {
            var items=f.State.Items;
            int wrap=items.All(i=>i.Wrap==-1)?0:-1;
            var defaults=new Dictionary<bool,double[]>();
            if(t.Id=="reset")
            {
                foreach(var shape in f.Shapes)
                {
                    bool text=shape.Type==O.MsoShapeType.msoTextBox;
                    if(!defaults.ContainsKey(text))defaults[text]=Defaults(f,shape);
                }
                if(Read().State.Key!=f.State.Key)throw new InvalidOperationException("选区已变化，请重新操作");
            }
            for(int i=0;i<f.Shapes.Length;i++)
            {
                var item=items[i];
                current=item.Id;
                var frame=f.Shapes[i].TextFrame2;
                bool changed=false;
                if(t.Group==9)
                {
                    int fit=t.Id=="wrap"?item.Fit:t.Id=="resetFit"?0:t.Index;
                    int word=t.Id=="wrap"?wrap:t.Id=="resetFit"?-1:item.Wrap;
                    if(item.Fit!=fit){Begin();frame.AutoSize=(O.MsoAutoSize)fit;changed=true;}
                    if((int)frame.WordWrap!=word){Begin();frame.WordWrap=(O.MsoTriState)word;changed=true;}
                    if((int)frame.AutoSize!=fit || (int)frame.WordWrap!=word)
                        throw new InvalidOperationException("对象不接受所选适配方式");
                }
                else
                {
                    for(int k=0;k<4;k++)
                    {
                        if(t.Index<4 && k!=t.Index)continue;
                        double v=t.Id=="reset"?defaults[item.TextBox][k]:t.Id=="clear"?0:value.Value;
                        if(Math.Abs(item.Margins[k]-v)<.0001)continue;
                        Begin(); Margin(frame,k,(float)v); changed=true;
                        if(Math.Abs(Frame.Margins(frame)[k]-v)>.01)
                        {
                            Margin(frame,k,(float)item.Margins[k]);
                            throw new InvalidOperationException("边距超出宿主范围");
                        }
                    }
                }
                if(changed)completed++;
            }
        }

        const string SourceTag="PP_PARTS";
        static void SimpleText(P.Shape s)
        {
            var f=s.TextFrame2; var r=f.TextRange;
            if(f.Orientation!=O.MsoTextOrientation.msoTextOrientationHorizontal || r.Length!=r.Text.Length
                || r.ParagraphFormat.Bullet.Visible!=msoFalse || r.ParagraphFormat.TextDirection==O.MsoTextDirection.msoTextDirectionRightToLeft)
                throw new InvalidOperationException("暂不支持竖排、项目符号、从右向左或复杂字符映射");
        }
        P.Shape Duplicate(P.Shape s)
        {
            var copy=Track(s.Duplicate()[1]);
            copy.Left=s.Left; copy.Top=s.Top;
            return copy;
        }
        void Split(P.Shape original,bool paragraphs)
        {
            var range=original.TextFrame2.TextRange;
            string text=range.Text;
            var parts=Values.Parts(text,paragraphs).ToArray();
            if(parts.Length<2)throw new InvalidOperationException("没有可拆分的内容");
            if(!paragraphs && text.IndexOfAny(new[]{'\r','\v','\t'})>=0)
                throw new InvalidOperationException("多行或制表符请先按段拆分");
            string batch=Guid.NewGuid().ToString("N");
            for(int i=0;i<parts.Length;i++)
            {
                var p=parts[i];
                var span=paragraphs?range.Paragraphs[i+1,1]:range.Characters[p.start+1,p.length];
                var copy=Duplicate(original);
                var frame=copy.TextFrame2;
                frame.AutoSize=O.MsoAutoSize.msoAutoSizeNone;
                var r=frame.TextRange;
                if(string.IsNullOrWhiteSpace(text.Substring(p.start,p.length)))
                {
                    r.Text=text.Substring(p.start,p.length);
                    if(p.length>0)Styles(span,frame.TextRange,0,p.length,paragraphs);
                }
                else
                {
                    if(p.start+p.length<text.Length) r.Characters[p.start+p.length+1,text.Length-p.start-p.length].Delete();
                    if(p.start>0) frame.TextRange.Characters[1,p.start].Delete();
                }
                if(!paragraphs)
                {
                    frame.WordWrap=msoFalse;
                    frame.MarginLeft=frame.MarginRight=frame.MarginBottom=frame.MarginTop=0;
                    copy.Width=Math.Max(1,span.BoundWidth);
                }
                copy.Height=Math.Max(1,span.BoundHeight+frame.MarginTop+frame.MarginBottom);
                var output=frame.TextRange;
                copy.Left+=span.BoundLeft-output.BoundLeft;
                copy.Top+=span.BoundTop-output.BoundTop;
                                if(output.Text!=text.Substring(p.start,p.length) ||
                    (p.length>0 && (Math.Abs(output.BoundLeft-span.BoundLeft)>.1 || Math.Abs(output.BoundTop-span.BoundTop)>.1)))
                    throw new InvalidOperationException("拆分定位或文字校验失败");
                copy.Tags.Add(SourceTag,string.Join("|",batch,i,parts.Length,
                    (int)Math.Round(copy.Left*10),(int)Math.Round(copy.Top*10),paragraphs?"P":"C"));
            }
        }

        static P.Shape[] Reading(P.Shape[] shapes,bool paragraphs)
        {
            var tags=shapes.Select(s=>s.Tags[SourceTag].Split('|')).ToArray();
            if(tags.All(t=>t.Length==6 && t[0]==tags[0][0] && t[2]==shapes.Length.ToString() && t[5]==(paragraphs?"P":"C"))
                && tags.Select(t=>t[1]).Distinct().Count()==shapes.Length
                && tags.Select((t,i)=>Math.Abs(shapes[i].Left*10-int.Parse(t[3]))<=1 &&
                    Math.Abs(shapes[i].Top*10-int.Parse(t[4]))<=1).All(x=>x))
                return shapes.OrderBy(s=>int.Parse(s.Tags[SourceTag].Split('|')[1])).ToArray();
            return Values.Reading(shapes.Select(Frame.ReadBox).ToArray()).Select(i=>shapes[i]).ToArray();
        }
        static void Styles(O.TextRange2 src,O.TextRange2 dest,int start,int length,bool paragraphs)
        {
            for(int i=0;i<length;)
            {
                var run=src.Runs[1,1];
                if(i>0)run=src.Characters[i+1,length-i].Runs[1,1];
                int n=Math.Min(length-i,run.Length);
                if(n<=0)throw new InvalidOperationException("无法定位文字格式");
                var part=dest.Characters[start+i+1,n]; var a=run.Font;var b=part.Font;
                if(a.Fill.Type!=O.MsoFillType.msoFillSolid)throw new InvalidOperationException("仅支持纯色文字");
                b.Name=a.Name; b.NameFarEast=a.NameFarEast; b.Size=a.Size;
                b.Bold=a.Bold; b.Italic=a.Italic; b.UnderlineStyle=a.UnderlineStyle;
                b.Fill.ForeColor.RGB=a.Fill.ForeColor.RGB;
                if(paragraphs)part.ParagraphFormat.Alignment=run.ParagraphFormat.Alignment;
                i+=n;
            }
        }
        void Merge(P.Shape[] shapes,bool paragraphs)
        {
            var ordered=Reading(shapes,paragraphs);
            var bounds=Box.Bounds(shapes.Select(Frame.ReadBox));
            var copy=Duplicate(ordered[0]);
            copy.Tags.Delete(SourceTag);
            var frame=copy.TextFrame2;
            frame.AutoSize=O.MsoAutoSize.msoAutoSizeNone;
            Place(copy,bounds);
            string text="";
            var offsets=new List<int>();
            foreach(var shape in ordered)
            {
                string content=shape.TextFrame2.TextRange.Text;
                if(paragraphs && offsets.Count>0 && (ordered[offsets.Count-1].TextFrame2.TextRange.Text.Length==0 ||
                    !text.EndsWith("\r")) && !content.StartsWith("\r"))text+="\r";
                offsets.Add(text.Length);
                text+=content;
            }
            frame.TextRange.Text=text;
            for(int i=0;i<ordered.Length;i++)
            {
                var r=ordered[i].TextFrame2.TextRange;
                Styles(r,frame.TextRange,offsets[i],r.Length,paragraphs);
            }
            if(frame.TextRange.Text!=text)throw new InvalidOperationException("合并后文字校验失败");
        }
    }
}
