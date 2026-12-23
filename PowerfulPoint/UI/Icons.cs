using System;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Shapes;

namespace PowerfulPoint
{
    internal static class Icons
    {
        static readonly Dictionary<string,string> Data=new Dictionary<string,string>
        {
            ["eyedropper"]="M10,5L15,10 M12,6L16,2Q18,1 19,3Q20,4 18,6L15,9 M11,6L3,14 2,18 6,17 14,9Z M6,11H12",
            ["styleLibrary"]="M2,3H6V17H2Z M9,3V17 M12,4L15,3 19,16 16,17Z M2,7H6",
            ["shapeFormat"]="M2,3H18V17H2Z M11,3V17 M13.5,7H15.5 M13.5,10H15.5",
            ["textAlign"]="M2,2H18V18H2Z M5,7H15 M7,10H13 M5,13H15",
            ["fillColor"]="M2,10L10,2 17,9 9,17Z M4,2L10,8 M3,10H16 M18,12Q15,16 18,17Q21,16 18,12Z",
            ["lineColor"]="M2,18L3,13 14,2Q15,1 17,3T18,6L7,17Z M12,4L16,8 M3,13L7,17",
            ["width"]="M2,4V16 M18,4V16 M5,10H15 M8,7L5,10 8,13 M12,7L15,10 12,13",
            ["size"]="M3,3H17V17H3Z M7,13L13,7 M7,9V13H11 M9,7H13V11",
            ["extendL"]="M2,3V17 M10,4H18V16H10Z M4,10H14 M7,7L4,10 7,13",
            ["swap"]="M2,7H17L13,3 M18,13H3L7,17",
            ["guideL"]="M3,1V19 M6,5H17V15H6Z M11,8L9,10 11,12",
            ["guideC"]="M2,1V19 M18,1V19 M6,5H14V15H6Z",
            ["guideR"]="M17,1V19 M3,5H14V15H3Z M9,8L11,10 9,12",
            ["guideW"]="M2,1V19 M18,1V19 M2,6H18V14H2Z",
            ["guideFill"]="M1,4H19 M1,16H19 M4,1V19 M16,1V19 M7,7H13V13H7Z",
            ["group"]="M3,3H17V17H3Z M1,1H5V5H1Z M15,15H19V19H15Z M7,7H13V13H7Z",
            ["ungroup"]="M2,2H10V10H2Z M12,12H18V18H12Z M13,7L18,2 M13,2H18V7",
            ["pane"]="M2,3H18V17H2Z M10,3V17 M13,7H15 M13,10H15 M13,13H15",
            ["front"]="M3,2H17 M6,10L10,6 14,10 M10,6V18 M3,14H7 M13,14H17",
            ["forward"]="M6,8L10,4 14,8 M10,4V18 M3,12H7 M13,12H17",
            ["pointer"]="M4,2L17,11 11,12 8,18Z",
            ["union"]="M2,2H12V8H18V18H8V12H2Z",
            ["combine"]="M2,2H12V12H2Z M8,8H18V18H8Z",
            ["fragment"]="M2,2H12V6H6V12H2Z M8,8H12V12H8Z M14,8H18V18H8V14H14Z",
            ["intersect"]="M2,2H13V13H2Z M7,7H18V18H7Z M7,10L10,7 M10,13L13,10",
            ["subtract"]="M2,2H13V7H7V13H2Z M11,15H18",
            ["outline"]="M2,17L8,3H12L18,17H14L13,14H7L6,17Z M9,11L10,8 11,11Z",
            ["free"]="M3,14Q8,-2 17,6L13,17Z M1,12H5V16H1Z M15,4H19V8H15Z",
            ["release"]="M2,2H14V7H7V14H2Z M11,11H18V18H11Z",
            ["snapL"]="M11,3H18V17H11Z M2,10H8L5,7 M8,10L5,13",
            ["flipH"]="M10,1V19 M2,4L7,16H2Z M18,4L13,16H18Z",
            ["splitChar"]="M2,15L6,4 10,15 M4,11H8 M13,5V15 M16,5V15",
            ["mergeChar"]="M1,15L5,5 9,15 M3,11H7 M12,5V15H15Q21,13 15,10Q20,5 15,5Z",
            ["splitPara"]="M2,3H18 M2,6H11 M2,14H18 M2,17H11 M7,10H16",
            ["mergePara"]="M2,4H18 M2,8H18 M2,12H18 M2,16H11",
            ["resetFit"]="M2,12L12,2 18,8 9,17H7Z M6,8L12,14 M9,17H18",
            ["clear"]="M2,5H18 M7,5V2H13V5 M4,5L5,18H15L16,5 M8,8V15 M12,8V15",
            ["reset"]="M2,2V8H8 M2,8A8,8 0 1 1 3,15"
        };
        // Google Material Icons Outlined, adapted from SVG for WPF.
        // See ThirdPartyNotices.txt for attribution and Apache 2.0 terms.
        static readonly Dictionary<string,string> Material=new Dictionary<string,string>
        {
            ["lineHorizontalLeft"]="M8.873,11A4,4 0 1 0 8.873,13H23V11Z",
            ["settings"]="M19.43 12.98c.04-.32.07-.64.07-.98 0-.34-.03-.66-.07-.98l2.11-1.65c.19-.15.24-.42.12-.64l-2-3.46c-.09-.16-.26-.25-.44-.25-.06 0-.12.01-.17.03l-2.49 1c-.52-.4-1.08-.73-1.69-.98l-.38-2.65C14.46 2.18 14.25 2 14 2h-4c-.25 0-.46.18-.49.42l-.38 2.65c-.61.25-1.17.59-1.69.98l-2.49-1c-.06-.02-.12-.03-.18-.03-.17 0-.34.09-.43.25l-2 3.46c-.13.22-.07.49.12.64l2.11 1.65c-.04.32-.07.65-.07.98 0 .33.03.66.07.98l-2.11 1.65c-.19.15-.24.42-.12.64l2 3.46c.09.16.26.25.44.25.06 0 .12-.01.17-.03l2.49-1c.52.4 1.08.73 1.69.98l.38 2.65c.03.24.24.42.49.42h4c.25 0 .46-.18.49-.42l.38-2.65c.61-.25 1.17-.59 1.69-.98l2.49 1c.06.02.12.03.18.03.17 0 .34-.09.43-.25l2-3.46c.12-.22.07-.49-.12-.64l-2.11-1.65zm-1.98-1.71c.04.31.05.52.05.73 0 .21-.02.43-.05.73l-.14 1.13.89.7 1.08.84-.7 1.21-1.27-.51-1.04-.42-.9.68c-.43.32-.84.56-1.25.73l-1.06.43-.16 1.13-.2 1.35h-1.4l-.19-1.35-.16-1.13-1.06-.43c-.43-.18-.83-.41-1.23-.71l-.91-.7-1.06.43-1.27.51-.7-1.21 1.08-.84.89-.7-.14-1.13c-.03-.31-.05-.54-.05-.74s.02-.43.05-.73l.14-1.13-.89-.7-1.08-.84.7-1.21 1.27.51 1.04.42.9-.68c.43-.32.84-.56 1.25-.73l1.06-.43.16-1.13.2-1.35h1.39l.19 1.35.16 1.13 1.06.43c.43.18.83.41 1.23.71l.91.7 1.06-.43 1.27-.51.7 1.21-1.07.85-.89.7.14 1.13zM12 8c-2.21 0-4 1.79-4 4s1.79 4 4 4 4-1.79 4-4-1.79-4-4-4zm0 6c-1.1 0-2-.9-2-2s.9-2 2-2 2 .9 2 2-.9 2-2 2z",
            ["copy"]="M16 1H4c-1.1 0-2 .9-2 2v14h2V3h12V1zm3 4H8c-1.1 0-2 .9-2 2v14c0 1.1.9 2 2 2h11c1.1 0 2-.9 2-2V7c0-1.1-.9-2-2-2zm0 16H8V7h11v14z",
            ["paste"]="M19 2h-4.18C14.4.84 13.3 0 12 0S9.6.84 9.18 2H5c-1.1 0-2 .9-2 2v16c0 1.1.9 2 2 2h14c1.1 0 2-.9 2-2V4c0-1.1-.9-2-2-2zm-7 0c.55 0 1 .45 1 1s-.45 1-1 1-1-.45-1-1 .45-1 1-1zm7 18H5V4h2v3h10V4h2v16z",
            ["show"]="M12 6c3.79 0 7.17 2.13 8.82 5.5C19.17 14.87 15.79 17 12 17s-7.17-2.13-8.82-5.5C4.83 8.13 8.21 6 12 6m0-2C7 4 2.73 7.11 1 11.5 2.73 15.89 7 19 12 19s9.27-3.11 11-7.5C21.27 7.11 17 4 12 4zm0 5c1.38 0 2.5 1.12 2.5 2.5S13.38 14 12 14s-2.5-1.12-2.5-2.5S10.62 9 12 9m0-2c-2.48 0-4.5 2.02-4.5 4.5S9.52 16 12 16s4.5-2.02 4.5-4.5S14.48 7 12 7z",
            ["hide"]="M12 6c3.79 0 7.17 2.13 8.82 5.5-.59 1.22-1.42 2.27-2.41 3.12l1.41 1.41c1.39-1.23 2.49-2.77 3.18-4.53C21.27 7.11 17 4 12 4c-1.27 0-2.49.2-3.64.57l1.65 1.65C10.66 6.09 11.32 6 12 6zm-1.07 1.14L13 9.21c.57.25 1.03.71 1.28 1.28l2.07 2.07c.08-.34.14-.7.14-1.07C16.5 9.01 14.48 7 12 7c-.37 0-.72.05-1.07.14zM2.01 3.87l2.68 2.68C3.06 7.83 1.77 9.53 1 11.5 2.73 15.89 7 19 12 19c1.52 0 2.98-.29 4.32-.82l3.42 3.42 1.41-1.41L3.42 2.45 2.01 3.87zm7.5 7.5l2.61 2.61c-.04.01-.08.02-.12.02-1.38 0-2.5-1.12-2.5-2.5 0-.05.01-.08.01-.13zm-3.4-3.4l1.75 1.75c-.23.55-.36 1.15-.36 1.78 0 2.48 2.02 4.5 4.5 4.5.63 0 1.23-.13 1.77-.36l.98.98c-.88.24-1.8.38-2.75.38-3.79 0-7.17-2.13-8.82-5.5.7-1.43 1.72-2.61 2.93-3.53z",
            ["cw"]="M15.55 5.55L11 1v3.07C7.06 4.56 4 7.92 4 12s3.05 7.44 7 7.93v-2.02c-2.84-.48-5-2.94-5-5.91s2.16-5.43 5-5.91V10l4.55-4.45zM19.93 11c-.17-1.39-.72-2.73-1.62-3.89l-1.42 1.42c.54.75.88 1.6 1.02 2.47h2.02zM13 17.9v2.02c1.39-.17 2.74-.71 3.9-1.61l-1.44-1.44c-.75.54-1.59.89-2.46 1.03zm3.89-2.42l1.42 1.41c.9-1.16 1.45-2.5 1.62-3.89h-2.02c-.14.87-.48 1.72-1.02 2.48z",
            ["crop"]="M17 15h2V7c0-1.1-.9-2-2-2H9v2h8v8zM7 17V1H5v4H1v2h4v10c0 1.1.9 2 2 2h10v4h2v-4h4v-2H7z",
            ["first"]="M8 11h3v10h2V11h3l-4-4-4 4zM4 3v2h16V3H4z",
            ["up"]="M4 12l1.41 1.41L11 7.83V20h2V7.83l5.58 5.59L20 12l-8-8-8 8z",
            ["down"]="M20 12l-1.41-1.41L13 16.17V4h-2v12.17l-5.58-5.59L4 12l8 8 8-8z",
            ["left"]="M4,22H2V2h2V22z M22,7H6v3h16V7z M16,14H6v3h10V14z",
            ["center"]="M11,2 13,2 13,7 21,7 21,10 13,10 13,14 18,14 18,17 13,17 13,22 11,22 11,17 6,17 6,14 11,14 11,10 3,10 3,7 11,7Z",
            ["distX"]="M4,22H2V2h2V22z M22,2h-2v20h2V2z M13.5,7h-3v10h3V7z",
        };

        static Geometry Center(string data,double box,double extent)
        {
            var geometry=Geometry.Parse(data).Clone();
            var b=geometry.Bounds;
            double scale=extent/Math.Max(b.Width,b.Height);
            geometry.Transform=new MatrixTransform(scale,0,0,scale,
                box/2-(b.Left+b.Width/2)*scale,box/2-(b.Top+b.Height/2)*scale);
            geometry.Freeze();
            return geometry;
        }

        public const double Size=14;
        public static FrameworkElement Draw(string id)
        {
            int angle=0;bool mirror=false;
            switch(id)
            {
                case "lineHorizontalRight":id="lineHorizontalLeft";mirror=true;break;
                case "lineVerticalTop":id="lineHorizontalLeft";angle=90;break;
                case "lineVerticalBottom":id="lineHorizontalLeft";angle=-90;break;
                case "copyStyle":id="copy";break;
                case "pasteStyle":id="paste";break;
                case "top":id="left";angle=90;break;
                case "right":id="left";mirror=true;break;
                case "bottom":id="left";mirror=true;angle=90;break;
                case "middle":id="center";angle=90;break;
                case "distY":id="distX";angle=90;break;
                case "height":id="width";angle=90;break;
                case "extendR":id="extendL";angle=180;break;
                case "extendT":id="extendL";angle=90;break;
                case "extendB":id="extendL";angle=-90;break;
                case "guideT":id="guideL";angle=90;break;
                case "guideB":id="guideR";angle=90;break;
                case "guideM":id="guideC";angle=90;break;
                case "guideH":id="guideW";angle=90;break;
                case "back":id="front";angle=180;break;
                case "backward":id="forward";angle=180;break;
                case "snapT":id="snapL";angle=90;break;
                case "snapB":id="snapL";angle=-90;break;
                case "snapR":id="snapL";angle=180;break;
                case "ccw":id="cw";mirror=true;break;
                case "flipV":id="flipH";angle=90;break;
            }
            bool filled=Material.TryGetValue(id,out var svg);
            double extent=id=="up" || id=="down" || id=="first"?11:filled?13:12;
            var orientation=new TransformGroup();
            if(mirror)orientation.Children.Add(new ScaleTransform(-1,1));
            if(angle!=0)orientation.Children.Add(new RotateTransform(angle));
            var path=new Path{Data=Center(filled?svg:Data[id],Size,extent),Width=Size,Height=Size,StrokeThickness=1.15,
                StrokeLineJoin=PenLineJoin.Round,StrokeStartLineCap=PenLineCap.Round,StrokeEndLineCap=PenLineCap.Round,
                HorizontalAlignment=HorizontalAlignment.Center,VerticalAlignment=VerticalAlignment.Center,
                RenderTransformOrigin=new Point(.5,.5),RenderTransform=orientation};
            path.SetBinding(filled?Shape.FillProperty:Shape.StrokeProperty,new System.Windows.Data.Binding{
                Path=new PropertyPath(System.Windows.Documents.TextElement.ForegroundProperty), RelativeSource=System.Windows.Data.RelativeSource.Self});
            return path;
        }
    }
}
