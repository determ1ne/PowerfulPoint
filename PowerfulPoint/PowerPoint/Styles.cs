using System;
using System.Runtime.InteropServices;
using P=Microsoft.Office.Interop.PowerPoint;
using O=Microsoft.Office.Core;
using static Microsoft.Office.Core.MsoTriState;
using static Microsoft.Office.Core.MsoShapeType;

namespace PowerfulPoint
{
    internal sealed partial class Frame
    {
        internal static readonly O.MsoVerticalAnchor[] Vertical={O.MsoVerticalAnchor.msoAnchorTop,
            O.MsoVerticalAnchor.msoAnchorMiddle,O.MsoVerticalAnchor.msoAnchorBottom};
        internal static readonly P.PpParagraphAlignment[] Horizontal={P.PpParagraphAlignment.ppAlignLeft,
            P.PpParagraphAlignment.ppAlignCenter,P.PpParagraphAlignment.ppAlignRight};

        static void ReadStyle(P.Shape shape,Item item,O.MsoShapeType type)
        {
            item.CanFill=item.Auto || item.Free || item.TextBox || item.Placeholder ||
                type==msoCallout || type==msoTextEffect;
            item.CanOutline=item.CanFill || type==msoLine || item.Picture;
            // Some Office objects expose incomplete formatting interfaces. A
            // missing preview must not prevent other tools from reading the selection.
            if(item.CanFill)try
            {
                var fill=shape.Fill;
                if(fill.Visible==msoFalse)item.FillColor=ColorMath.None;
                else if(fill.Type==O.MsoFillType.msoFillSolid)item.FillColor=ColorMath.SwapRedBlue(fill.ForeColor.RGB);
            }
            catch(COMException){item.CanFill=false;}
            if(item.CanOutline)try
            {
                var line=shape.Line;
                item.LineColor=line.Visible==msoFalse?ColorMath.None:ColorMath.SwapRedBlue(line.ForeColor.RGB);
            }
            catch(COMException){item.CanOutline=false;}
            if(item.Margins!=null)try
            {
                int row=Array.IndexOf(Vertical,shape.TextFrame2.VerticalAnchor);
                int column=Array.IndexOf(Horizontal,shape.TextFrame.TextRange.ParagraphFormat.Alignment);
                if(row>=0 && column>=0)item.TextAlignment=3*row+column;
            }
            catch(COMException){ /* No common alignment. */ }
        }
    }

    internal sealed partial class Session
    {
        void ApplyStyle(Frame frame,string id,double? value)
        {
            bool align=id=="textAlign";
            if(!align && id!="lineColor" && id!="fillColor")throw new InvalidOperationException("未知样式");
            if(!value.HasValue || value.Value!=Math.Truncate(value.Value) ||
                value.Value<(align?0:ColorMath.None) || value.Value>(align?8:0xffffff))
                throw new InvalidOperationException("请重新选择样式");
            int code=(int)value.Value;
            foreach(var shape in frame.Shapes)
            {
                current=shape.Id;
                Begin();
                if(align)
                {
                    shape.TextFrame2.VerticalAnchor=Frame.Vertical[code/3];
                    shape.TextFrame.TextRange.ParagraphFormat.Alignment=Frame.Horizontal[code%3];
                }
                else if(id=="fillColor")
                {
                    var fill=shape.Fill;
                    if(code==ColorMath.None)fill.Visible=msoFalse;
                    else
                    {
                        fill.Visible=msoTrue;
                        if(fill.Type!=O.MsoFillType.msoFillSolid)fill.Solid();
                        fill.ForeColor.RGB=ColorMath.SwapRedBlue(code);
                    }
                }
                else
                {
                    var line=shape.Line;
                    if(code==ColorMath.None)line.Visible=msoFalse;
                    else
                    {
                        line.Visible=msoTrue;
                        line.ForeColor.RGB=ColorMath.SwapRedBlue(code);
                    }
                }
                completed++;
            }
        }
    }
}
