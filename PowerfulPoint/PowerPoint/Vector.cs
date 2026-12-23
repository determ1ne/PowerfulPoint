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
        static bool Inside(Box b,Box page)=>b.X>=0 && b.Y>=0 && b.R<=page.W && b.B<=page.H;
        static bool Outside(Box b,Box page)=>b.R<=0 || b.B<=0 || b.X>=page.W || b.Y>=page.H;
        static P.ShapeRange Range(P.Slide slide,IEnumerable<P.Shape> shapes)
        {
            var ids=new HashSet<int>(shapes.Select(x=>x.Id));
            var indices=new List<int>();
            for(int i=1;i<=slide.Shapes.Count;i++)if(ids.Contains(slide.Shapes[i].Id))indices.Add(i);
            if(indices.Count!=ids.Count)throw new InvalidOperationException("页面对象已变更");
            return slide.Shapes.Range(indices.ToArray());
        }
        static readonly O.MsoMergeCmd[] operations={O.MsoMergeCmd.msoMergeUnion,O.MsoMergeCmd.msoMergeCombine,
            O.MsoMergeCmd.msoMergeFragment,O.MsoMergeCmd.msoMergeIntersect,O.MsoMergeCmd.msoMergeSubtract};

        // Track only our own creations. Other slide changes must not become cleanup targets.
        readonly HashSet<int> temporary=new HashSet<int>();
        P.Shape Track(P.Shape shape){temporary.Add(shape.Id);return shape;}
        void Boolean(P.Slide slide,P.Shape[] inputs,O.MsoMergeCmd op)
        {
            var range=Range(slide,inputs);
            var before=new HashSet<int>(Frame.All(slide).Select(x=>x.Id));
            try{range.MergeShapes(op,inputs[0]);}
            finally
            {
                foreach(var x in Frame.All(slide))
                    if(!before.Contains(x.Id))Track(x);
            }
        }

        // All destructive Office operations run on duplicates. Keep originals until every output is checked.
        void Replace(Frame f,Tool tool)
        {
            var slide=f.Slide; var page=f.State.Page;
            var originals=f.Shapes.Where(s=>tool.Id!="crop" || !Inside(Frame.ReadBox(s),page)).ToArray();
            if(tool.Group==8 || tool.Id=="outline")foreach(var s in originals)SimpleText(s);
            temporary.Clear();
            P.Shape[] Outputs()=>Frame.All(slide).Where(x=>temporary.Contains(x.Id)).ToArray();
            int expected=1;
            Begin();
            try
            {
                switch(tool.Id)
                {
                    case "splitPara": case "splitChar":
                        Split(originals[0],tool.Id=="splitPara"); expected=-1;break;
                    case "mergeChar": case "mergePara":Merge(originals,tool.Id=="mergePara");break;
                    case "free":
                        var copy=Duplicate(originals[0]);copy.Select(); BuiltIn(FreeId);
                        if(!Frame.ReadBox(copy).Near(Frame.ReadBox(originals[0])))
                            throw new InvalidOperationException("自由形状边界改变");
                        break;
                    case "release":ReleasePaths(slide,originals[0]); expected=-1;break;
                    case "outline":
                        var r=originals[0].TextFrame2.TextRange;
                        if(r.Font.Fill.Type!=O.MsoFillType.msoFillSolid || r.Font.Fill.ForeColor.RGB<0)
                            throw new InvalidOperationException("请选择单一纯色文字");
                        var bounds=new Box(r.BoundLeft-5,r.BoundTop-5,r.BoundWidth+10,r.BoundHeight+10);
                        var glyph=Intersect(slide,originals[0],bounds);
                        glyph.Fill.Solid(); glyph.Fill.ForeColor.RGB=r.Font.Fill.ForeColor.RGB;
                        glyph.Line.Visible=msoFalse;
                        break;
                    case "crop":
                        expected=0;
                        foreach(var shape in originals)
                        {
                            if(Outside(Frame.ReadBox(shape),page))continue;
                            var result=Intersect(slide,shape,page);
                            var b=Frame.ReadBox(result);
                            if(b.X<-.1||b.Y<-.1||b.R>page.R+.1||b.B>page.B+.1)
                                throw new InvalidOperationException("裁剪结果越界");
                            expected++;
                        }
                        break;
                    default:
                        var copies=originals.Select(Duplicate).ToArray();
                        Boolean(slide,copies,operations[tool.Index]);
                        if(tool.Id=="fragment")expected=-1;
                        break;
                }
                var outputs=Outputs();
                if(expected<0?outputs.Length<2:outputs.Length!=expected)
                    throw new InvalidOperationException("结果数量不符合要求");
                foreach(var x in outputs)
                {
                    if(tool.Group==4 && (x.Type!=O.MsoShapeType.msoFreeform || x.Nodes.Count<2 || x.Width<=0 || x.Height<=0))
                        throw new InvalidOperationException("未生成有效的可编辑路径");
                    if(tool.Group==8 && x.Type!=O.MsoShapeType.msoTextBox)
                        throw new InvalidOperationException("未生成可编辑文本框");
                }
                if(outputs.Length>0)Range(slide,outputs).Select();
                Range(slide,originals).Delete();
                completed=originals.Length;
            }
            catch
            {
                if(originals.All(o=>Frame.All(slide).Any(x=>x.Id==o.Id)))
                {
                    foreach(var x in Outputs())x.Delete();
                    Range(slide,originals).Select();
                }
                throw;
            }
        }
        P.Shape Intersect(P.Slide slide,P.Shape s,Box b)
        {
            var ids=new HashSet<int>(Frame.All(slide).Select(x=>x.Id));
            var copy=Duplicate(s);
            var rect=slide.Shapes.AddShape(O.MsoAutoShapeType.msoShapeRectangle,(float)b.X,(float)b.Y,(float)b.W,(float)b.H);
            Boolean(slide,new[]{copy,Track(rect)},O.MsoMergeCmd.msoMergeIntersect);
            var result=Frame.All(slide).Where(x=>!ids.Contains(x.Id)).ToArray();
            if(result.Length!=1)throw new InvalidOperationException("求交未生成单一轮廓");
            return result[0];
        }

        // PowerPoint reports no editing type at a subpath boundary.
        void ReleasePaths(P.Slide slide,P.Shape original)
        {
            var nodes=original.Nodes;
            var raw=new List<(float x,float y,bool curve,bool boundary)>();
            var paths=new List<List<(float x,float y,bool curve)>>();
            for(int i=1;i<=nodes.Count;i++)
            {
                var node=nodes[i];
                bool start=i==1;
                try{var edit=node.EditingType;start|=(int)edit<0;}
                catch(COMException){start=true;}
                var points=(Array)node.Points;
                var x=points.GetLowerBound(0);var y=points.GetLowerBound(1);
                raw.Add(((float)points.GetValue(x,y),(float)points.GetValue(x,y+1),
                    node.SegmentType==O.MsoSegmentType.msoSegmentCurve,start));
            }
            // Closed Beziers also report missing editing types on their last control points.
            // Consume the whole cubic when its endpoint returns to this contour's start.
            for(int i=0;i<raw.Count;i++)
            {
                var p=raw[i];
                bool move=p.boundary;
                if(move && paths.Count>0)
                {
                    var first=paths.Last()[0];
                    int end=i+(p.curve?2:0);
                    bool Closes(int k)=>k<raw.Count && Math.Abs(raw[k].x-first.x)<.001 && Math.Abs(raw[k].y-first.y)<.001;
                    if(Closes(end) || (!p.curve && i+1<raw.Count && raw[i+1].curve && Closes(i+3)))move=false;
                }
                if(move)paths.Add(new List<(float,float,bool)>());
                paths.Last().Add((p.x,p.y,p.curve));
                if(!move && p.curve)
                {
                    if(i+2>=raw.Count || !raw[i+1].curve || !raw[i+2].curve)
                        throw new InvalidOperationException("曲线拓扑无法确认");
                    for(int j=0;j<2;j++){var q=raw[++i];paths.Last().Add((q.x,q.y,true));}
                }
            }
            if(paths.Count<2)throw new InvalidOperationException("未找到可安全分离的复合路径");
            var results=new List<P.Shape>();
            foreach(var path in paths)
            {
                var first=path.First();
                var builder=slide.Shapes.BuildFreeform(O.MsoEditingType.msoEditingCorner,first.x,first.y);
                for(int i=1;i<path.Count;i++)
                {
                    var p=path[i];
                    if(p.curve)
                    {
                        if(i+2>=path.Count)throw new InvalidOperationException("曲线控制点不完整");
                        var b=path[++i];var c=path[++i];
                        builder.AddNodes(O.MsoSegmentType.msoSegmentCurve,O.MsoEditingType.msoEditingCorner,p.x,p.y,b.x,b.y,c.x,c.y);
                    }
                    else builder.AddNodes(O.MsoSegmentType.msoSegmentLine,O.MsoEditingType.msoEditingAuto,p.x,p.y);
                }
                if(path.Last().x!=first.x || path.Last().y!=first.y)
                    builder.AddNodes(O.MsoSegmentType.msoSegmentLine,O.MsoEditingType.msoEditingAuto,first.x,first.y);
                var result=Track(builder.ConvertToShape());
                original.PickUp(); result.Apply();results.Add(result);
            }
            if(!Box.Bounds(results.Select(Frame.ReadBox)).Near(Frame.ReadBox(original),.5))
                throw new InvalidOperationException("路径边界校验失败");
        }
    }
}
