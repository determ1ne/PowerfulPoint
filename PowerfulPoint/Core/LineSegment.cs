using System;

namespace PowerfulPoint
{
    // A line's local start is the top-left of its unrotated box before flips.
    // Resolve both ends in slide coordinates before choosing a physical anchor.
    internal readonly struct LineSegment
    {
        public readonly double X1,Y1,X2,Y2;
        public readonly int BeginLink,EndLink;

        public LineSegment(Box box,double degrees,bool flipX,bool flipY,int beginLink=0,int endLink=0)
        {
            double angle=degrees*Math.PI/180,cos=Math.Cos(angle),sin=Math.Sin(angle);
            double w=flipX?-box.W:box.W,h=flipY?-box.H:box.H;
            double dx=w*cos-h*sin,dy=w*sin+h*cos;
            X1=box.X+(box.W-dx)/2; X2=box.X+(box.W+dx)/2;
            Y1=box.Y+(box.H-dy)/2; Y2=box.Y+(box.H+dy)/2;
            BeginLink=beginLink;
            EndLink=endLink;
        }

        public LineAdjustment Align(string id)=>new LineAdjustment(this,id);
    }

    internal readonly struct LineAdjustment
    {
        public readonly bool Horizontal,Reverse,MoveBegin,Disconnect,Changed,FromFarEdge;
        public readonly Box Target;

        public LineAdjustment(LineSegment line,string id)
        {
            Horizontal=id=="lineHorizontalLeft" || id=="lineHorizontalRight";
            bool fixedNear=id=="lineHorizontalLeft" || id=="lineVerticalTop";
            Reverse=Horizontal?line.X1>line.X2:line.Y1>line.Y2;
            MoveBegin=Reverse==fixedNear;
            double w=Math.Abs(line.X2-line.X1),h=Math.Abs(line.Y2-line.Y1);
            double x=MoveBegin?line.X2:line.X1,y=MoveBegin?line.Y2:line.Y1;
            Target=Horizontal?new Box(Math.Min(line.X1,line.X2),y,w,0):
                new Box(x,Math.Min(line.Y1,line.Y2),0,h);
            FromFarEdge=Horizontal?y>Math.Min(line.Y1,line.Y2):x>Math.Min(line.X1,line.X2);
            Changed=(Horizontal?h:w)>.00001;
            Disconnect=Changed && (MoveBegin?line.BeginLink:line.EndLink)!=0;
        }

        // Avoid collapsing a perpendicular line to a point.
        public bool Degenerate=>Target.W+Target.H<.001;
    }
}
