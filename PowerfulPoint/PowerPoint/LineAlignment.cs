using System;
using System.Runtime.InteropServices;
using P=Microsoft.Office.Interop.PowerPoint;
using O=Microsoft.Office.Core;
using static Microsoft.Office.Core.MsoTriState;

namespace PowerfulPoint
{
    internal sealed partial class Frame
    {
        internal static LineSegment? ReadSegment(P.Shape shape,O.MsoShapeType type,Box box,double angle)
        {
            try
            {
                int begin=0,end=0;
                // AddLine and AddConnector can report different shape types.
                if(shape.Connector==msoTrue)
                {
                    var connector=shape.ConnectorFormat;
                    if(connector.Type!=O.MsoConnectorType.msoConnectorStraight)return null;
                    if(connector.BeginConnected==msoTrue)begin=connector.BeginConnectedShape.Id;
                    if(connector.EndConnected==msoTrue)end=connector.EndConnectedShape.Id;
                }
                else if(type!=O.MsoShapeType.msoLine)return null;
                return new LineSegment(box,angle,shape.HorizontalFlip==msoTrue,shape.VerticalFlip==msoTrue,begin,end);
            }
            catch(COMException){return null;}
        }
    }

    internal sealed partial class Session
    {
        void AlignLines(Frame frame,string id)
        {
            for(int i=0;i<frame.Shapes.Length;i++)
            {
                var item=frame.State.Items[i];
                var line=item.Segment.Value;
                var plan=line.Align(id);
                if(!plan.Changed)continue;
                var shape=frame.Shapes[i];
                current=item.Id;
                var original=shape.LockAspectRatio;
                Begin();
                try
                {
                    if(original==msoTrue)shape.LockAspectRatio=msoFalse;
                    if(plan.Disconnect)
                    {
                        if(plan.MoveBegin)shape.ConnectorFormat.BeginDisconnect();
                        else shape.ConnectorFormat.EndDisconnect();
                    }
                    if(item.Angle==0)
                    {
                        // Setting Left/Top even to the same value breaks attachments.
                        // Collapse just the off-axis dimension about the fixed edge.
                        var origin=plan.FromFarEdge?O.MsoScaleFrom.msoScaleFromBottomRight:O.MsoScaleFrom.msoScaleFromTopLeft;
                        if(plan.Horizontal)shape.ScaleHeight(0,msoFalse,origin);
                        else shape.ScaleWidth(0,msoFalse,origin);
                    }
                    else StraightenRotated(shape,plan);
                }
                finally{if(original==msoTrue)shape.LockAspectRatio=original;}
                var box=Frame.ReadBox(shape);
                var actual=Frame.ReadSegment(shape,shape.Type,box,shape.Rotation);
                if(!box.Near(plan.Target,.005) || !actual.HasValue || actual.Value.Align(id).Changed ||
                    actual.Value.Align(id).Reverse!=plan.Reverse ||
                    actual.Value.BeginLink!=(plan.MoveBegin?0:line.BeginLink) ||
                    actual.Value.EndLink!=(plan.MoveBegin?line.EndLink:0))
                    throw new InvalidOperationException("PowerPoint 未能保持线段的位置、方向或连接");
                completed++;
            }
        }

        static void StraightenRotated(P.Shape shape,LineAdjustment plan)
        {
            var target=plan.Target;
            shape.Rotation=0;
            if(plan.Horizontal)
            {
                shape.Width=(float)target.W;
                shape.Height=0;
                if((shape.HorizontalFlip==msoTrue)!=plan.Reverse)shape.Flip(O.MsoFlipCmd.msoFlipHorizontal);
            }
            else
            {
                shape.Height=(float)target.H;
                shape.Width=0;
                if((shape.VerticalFlip==msoTrue)!=plan.Reverse)shape.Flip(O.MsoFlipCmd.msoFlipVertical);
            }
            shape.Left=(float)target.X;
            shape.Top=(float)target.Y;
        }
    }
}
