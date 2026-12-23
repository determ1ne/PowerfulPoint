using System;
using System.Linq;
using System.Runtime.Serialization;
using P=Microsoft.Office.Interop.PowerPoint;
using O=Microsoft.Office.Core;
using static Microsoft.Office.Core.MsoTriState;
using static Microsoft.Office.Core.MsoFillType;

namespace PowerfulPoint
{
    // Selective styles are plain values. Unselected fields are never captured
    // or written. RGB here uses Office's byte order, except the UI swatch.
    internal sealed partial class StyleEntry
    {
        [DataMember(EmitDefaultValue=false)] Fill fill;
        [DataMember(EmitDefaultValue=false)] Line line;
        [DataMember(EmitDefaultValue=false)] Shadow shadow;
        [DataMember(EmitDefaultValue=false)] Font font;
        [DataMember(EmitDefaultValue=false)] Paragraph paragraph;
        [DataMember(EmitDefaultValue=false)] double[] margins;
        [DataMember(EmitDefaultValue=false)] Fit fit;

        [DataContract]
        sealed class Stop
        {
            [DataMember] public int Rgb;
            [DataMember] public float Position,Transparency;
        }
        [DataContract]
        sealed class Fill
        {
            [DataMember] int kind,rgb,back,pattern,gradient,variant,rotate;
            [DataMember] float alpha,angle;
            [DataMember(EmitDefaultValue=false)] Stop[] stops;
            public Fill(P.FillFormat f)
            {
                if(f.Visible==msoFalse)return;
                kind=(int)f.Type;
                switch(f.Type)
                {
                    case msoFillSolid:
                        rgb=f.ForeColor.RGB;alpha=f.Transparency;break;
                    case msoFillPatterned:
                        pattern=(int)f.Pattern;rgb=f.ForeColor.RGB;back=f.BackColor.RGB;break;
                    case msoFillBackground:break;
                    case msoFillGradient:
                        gradient=(int)f.GradientStyle;variant=f.GradientVariant;
                        // A custom linear angle reports Mixed/0 on Office 16.
                        // Rebuild it on a horizontal gradient and set the angle last.
                        if(f.GradientStyle==O.MsoGradientStyle.msoGradientMixed && f.GradientAngle>=0)
                        {gradient=(int)O.MsoGradientStyle.msoGradientHorizontal;variant=1;}
                        if(gradient<1 || gradient>5 && gradient!=7 || variant<1)
                            throw new InvalidOperationException("此渐变请使用完整样式，或取消勾选填充");
                        if(gradient<=4)angle=f.GradientAngle;
                        rotate=(int)f.RotateWithObject;
                        var source=f.GradientStops;
                        stops=Enumerable.Range(1,source.Count).Select(i=>{
                            var stop=source[i];
                            return new Stop{Position=stop.Position,Rgb=stop.Color.RGB,Transparency=stop.Transparency};
                        }).ToArray();
                        if(stops.Length<2)throw new InvalidOperationException("无法读取渐变色标");
                        break;
                    default:throw new InvalidOperationException("暂不支持图片或纹理填充，请取消勾选填充");
                }
            }

            public void Write(P.FillFormat f)
            {
                if(kind==0){f.Visible=msoFalse;return;}
                f.Visible=msoTrue;
                switch((O.MsoFillType)kind)
                {
                    case msoFillSolid:f.Solid();f.ForeColor.RGB=rgb;f.Transparency=alpha;break;
                    case msoFillPatterned:f.Patterned((O.MsoPatternType)pattern);f.ForeColor.RGB=rgb;f.BackColor.RGB=back;break;
                    case msoFillBackground:f.Background();break;
                    case msoFillGradient:
                        f.TwoColorGradient((O.MsoGradientStyle)gradient,variant);
                        var target=f.GradientStops;
                        while(target.Count>2)target.Delete(2);
                        // Set the two existing end points before inserting interior stops.
                        for(int i=0;i<2;i++)
                        {
                            var stop=stops[i==0?0:stops.Length-1];
                            var item=target[i+1];
                            item.Color.RGB=stop.Rgb;
                            item.Position=stop.Position;
                            item.Transparency=stop.Transparency;
                        }
                        for(int i=1;i<stops.Length-1;i++)
                        {
                            var stop=stops[i];
                            target.Insert(stop.Rgb,stop.Position,stop.Transparency,i+1);
                        }
                        if(gradient<=4)f.GradientAngle=angle;
                        f.RotateWithObject=(O.MsoTriState)rotate;
                        break;
                    default:throw new InvalidOperationException("无法读取样式填充");
                }
            }
        }

        [DataContract]
        sealed class Line
        {
            [DataMember] bool visible;
            [DataMember] int rgb,style,dash;
            [DataMember] float weight,alpha;
            public Line(P.LineFormat f)
            {
                visible=f.Visible==msoTrue;
                if(!visible)return;
                rgb=f.ForeColor.RGB;style=(int)f.Style;dash=(int)f.DashStyle;
                weight=f.Weight;alpha=f.Transparency;
            }
            public void Write(P.LineFormat f)
            {
                f.Visible=visible?msoTrue:msoFalse;
                if(!visible)return;
                f.ForeColor.RGB=rgb;f.Weight=weight;f.Transparency=alpha;
                if(style>0)f.Style=(O.MsoLineStyle)style;
                if(dash>0)f.DashStyle=(O.MsoLineDashStyle)dash;
            }
        }

        [DataContract]
        sealed class Shadow
        {
            [DataMember] bool visible;
            [DataMember] int rgb,type,style,rotate;
            [DataMember] float alpha,x,y,blur,size;
            public Shadow(P.ShadowFormat f)
            {
                visible=f.Visible==msoTrue;
                if(!visible)return;
                rgb=f.ForeColor.RGB;type=(int)f.Type;style=(int)f.Style;
                alpha=f.Transparency;x=f.OffsetX;y=f.OffsetY;
                blur=f.Blur;size=f.Size;rotate=(int)f.RotateWithShape;
            }
            public void Write(P.ShadowFormat f)
            {
                f.Visible=visible?msoTrue:msoFalse;
                if(!visible)return;
                if(type>0)f.Type=(O.MsoShadowType)type;
                if(style>0)f.Style=(O.MsoShadowStyle)style;
                f.ForeColor.RGB=rgb;f.Transparency=alpha;f.Blur=blur;
                if(size>0)f.Size=size;
                f.OffsetX=x;f.OffsetY=y;f.RotateWithShape=(O.MsoTriState)rotate;
            }
        }

        [DataContract]
        sealed class Font
        {
            [DataMember] int bold,italic,underline,rgb;
            [DataMember] string name,eastAsian;
            [DataMember] float size;
            public Font(P.Font f)
            {
                name=f.Name;eastAsian=f.NameFarEast;size=f.Size;rgb=f.Color.RGB;
                bold=(int)f.Bold;italic=(int)f.Italic;underline=(int)f.Underline;
            }
            public void Write(P.Font f)
            {
                if(!string.IsNullOrEmpty(name))f.Name=name;
                if(!string.IsNullOrEmpty(eastAsian))f.NameFarEast=eastAsian;
                if(size>0)f.Size=size;
                f.Color.RGB=rgb;f.Bold=(O.MsoTriState)bold;
                f.Italic=(O.MsoTriState)italic;f.Underline=(O.MsoTriState)underline;
            }
        }

        [DataContract]
        sealed class Paragraph
        {
            [DataMember] int horizontal,vertical,beforeRule,afterRule,withinRule;
            [DataMember] float before,after,within;
            public Paragraph(P.Shape shape,P.ParagraphFormat p)
            {
                horizontal=(int)p.Alignment;vertical=(int)shape.TextFrame2.VerticalAnchor;
                beforeRule=(int)p.LineRuleBefore;afterRule=(int)p.LineRuleAfter;withinRule=(int)p.LineRuleWithin;
                before=p.SpaceBefore;after=p.SpaceAfter;within=p.SpaceWithin;
            }
            public void Write(P.Shape shape)
            {
                var p=shape.TextFrame.TextRange.ParagraphFormat;
                p.Alignment=(P.PpParagraphAlignment)horizontal;
                shape.TextFrame2.VerticalAnchor=(O.MsoVerticalAnchor)vertical;
                p.LineRuleBefore=(O.MsoTriState)beforeRule;p.SpaceBefore=before;
                p.LineRuleAfter=(O.MsoTriState)afterRule;p.SpaceAfter=after;
                p.LineRuleWithin=(O.MsoTriState)withinRule;p.SpaceWithin=within;
            }
        }
        [DataContract]
        sealed class Fit
        {
            [DataMember] public int Wrap,AutoSize;
        }

        internal void ReadFields(P.Shape shape)
        {
            if(Includes(StyleParts.Fill))fill=new Fill(shape.Fill);
            if(Includes(StyleParts.Line))line=new Line(shape.Line);
            if(Includes(StyleParts.Shadow))shadow=new Shadow(shape.Shadow);
            if(Includes(StyleParts.Font) || Includes(StyleParts.Paragraph))
            {
                var text=shape.TextFrame.TextRange;
                if(Includes(StyleParts.Font))font=new Font((text.Length>0?text.Characters(1,1):text).Font);
                if(Includes(StyleParts.Paragraph))paragraph=new Paragraph(shape,(text.Length>0?text.Paragraphs(1,1):text).ParagraphFormat);
            }
            if(Includes(StyleParts.Margins))margins=Frame.Margins(shape.TextFrame2);
            if(Includes(StyleParts.Fit))fit=new Fit{Wrap=(int)shape.TextFrame2.WordWrap,AutoSize=(int)shape.TextFrame2.AutoSize};
        }

        internal void WriteFields(P.Shape shape)
        {
            fill?.Write(shape.Fill);
            line?.Write(shape.Line);
            shadow?.Write(shape.Shadow);
            font?.Write(shape.TextFrame.TextRange.Font);
            paragraph?.Write(shape);
            if(margins!=null)
            {
                var f=shape.TextFrame2;
                f.MarginLeft=(float)margins[0];f.MarginRight=(float)margins[1];
                f.MarginTop=(float)margins[2];f.MarginBottom=(float)margins[3];
            }
            if(fit!=null)
            {
                shape.TextFrame2.WordWrap=(O.MsoTriState)fit.Wrap;
                shape.TextFrame2.AutoSize=(O.MsoAutoSize)fit.AutoSize;
            }
        }
    }
}
