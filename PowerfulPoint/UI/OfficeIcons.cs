using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace PowerfulPoint
{
    // Fetch only images, never execute Office commands. One cache per add-in,
    // shared by its document windows. All Office calls run on the host STA.
    internal sealed class OfficeIcons
    {
        static readonly Dictionary<string,string> Commands=new Dictionary<string,string>
        {
            ["settings"]="AddInManager",
            ["up"]="OutlineMoveUp", ["down"]="OutlineMoveDown",
            ["left"]="ObjectsAlignLeftSmart", ["center"]="ObjectsAlignCenterHorizontalSmart",
            ["right"]="ObjectsAlignRightSmart", ["top"]="ObjectsAlignTopSmart",
            ["middle"]="ObjectsAlignMiddleVerticalSmart", ["bottom"]="ObjectsAlignBottomSmart",
            ["distX"]="AlignDistributeHorizontally", ["distY"]="AlignDistributeVertically",
            ["width"]="ShapeWidth", ["height"]="ShapeHeight",
            ["group"]="ObjectsGroup", ["ungroup"]="ObjectsUngroup", ["pane"]="SelectionPane",
            ["front"]="ObjectBringToFront", ["forward"]="ObjectBringForward",
            ["back"]="ObjectSendToBack", ["backward"]="ObjectSendBackward", ["pointer"]="ObjectsSelect",
            ["union"]="ShapesUnion", ["combine"]="ShapesCombine", ["fragment"]="ShapesFragment",
            ["intersect"]="ShapesIntersect", ["subtract"]="ShapesSubtract",
            ["free"]="ShapeConvertToFreeform", ["crop"]="PictureCrop",
            ["copy"]="Copy", ["paste"]="Paste",
            ["ccw"]="ObjectRotateLeft90", ["cw"]="ObjectRotateRight90",
            ["flipH"]="ObjectFlipHorizontal", ["flipV"]="ObjectFlipVertical"
        };
        readonly Func<string,int,stdole.IPictureDisp> getPicture;
        readonly Dictionary<string,BitmapSource> cache=new Dictionary<string,BitmapSource>();
        bool? officeDark;

        // GetImageMso adapts the neutral gear stroke to the Office theme.
        // Use that signal when available, leaving system contrast in control.
        public bool? Dark
        {
            get
            {
                if(!officeDark.HasValue)Get("settings",16,false);
                return officeDark;
            }
        }

        public OfficeIcons(Func<string,int,stdole.IPictureDisp> getPicture)
        {
            this.getPicture=getPicture;
        }
        public BitmapSource Get(string id,int size,bool dark)
        {
            if(SystemParameters.HighContrast || !Commands.TryGetValue(id,out var command))return null;
            string key=command+"/"+size;
            if(!cache.TryGetValue(key,out var original))
            {
                original=Read(command,size);
                cache[key]=original;
            }
            if(original==null || !officeDark.HasValue || dark==officeDark)return original;
            // When the pane and Office have opposite themes, reverse only
            // neutral ink. Keep Office accent colors and transparency intact.
            string alternate=key+"/contrast";
            if(!cache.TryGetValue(alternate,out var adjusted))
            {
                int stride=original.PixelWidth*4;
                var pixels=new byte[stride*original.PixelHeight];
                original.CopyPixels(pixels,stride,0);
                for(int i=0;i<pixels.Length;i+=4)
                {
                    if(pixels[i+3]==0 || Math.Abs(pixels[i]-pixels[i+1])>10 ||
                       Math.Abs(pixels[i]-pixels[i+2])>10)continue;
                    for(int c=i;c<i+3;c++)pixels[c]=(byte)(255-pixels[c]);
                }
                adjusted=BitmapSource.Create(original.PixelWidth,original.PixelHeight,96,96,
                    PixelFormats.Bgra32,null,pixels,stride);
                adjusted.Freeze();
                cache[alternate]=adjusted;
            }
            return adjusted;
        }

        BitmapSource Read(string command,int size)
        {
            stdole.IPictureDisp picture=null;
            try
            {
                picture=getPicture(command,size);
                if(picture==null || picture.Type!=1 || picture.Handle==0)return null;
                // The Office picture owns the HBITMAP. WPF takes a copy.
                var image=Imaging.CreateBitmapSourceFromHBitmap(new IntPtr(picture.Handle),
                    IntPtr.Zero,Int32Rect.Empty,BitmapSizeOptions.FromEmptyOptions());
                if(image.Format!=PixelFormats.Bgra32)return null;
                int stride=image.PixelWidth*4;
                var pixels=new byte[stride*image.PixelHeight];
                image.CopyPixels(pixels,stride,0);
                int visible=0,ink=0,weight=0;
                for(int i=0;i<pixels.Length;i+=4)
                {
                    int alpha=pixels[i+3];
                    if(alpha==0)continue;
                    visible++;
                    if(Math.Abs(pixels[i]-pixels[i+1])>10 || Math.Abs(pixels[i]-pixels[i+2])>10)continue;
                    ink+=pixels[i]*alpha;
                    weight+=alpha;
                }
                if(visible==0 || visible==pixels.Length/4)return null;
                // The settings gear and align-left outline are neutral strokes
                // without filled shapes, unlike the colored layer icons.
                if(officeDark==null && weight>0 && (command=="AddInManager" || command=="ObjectsAlignLeftSmart"))
                    officeDark=ink>127*weight;
                image.Freeze();
                return image;
            }
            catch(Exception ex) when(ex is COMException || ex is ArgumentException ||
                ex is InvalidOperationException || ex is NotSupportedException)
            {
                return null;
            }
            finally
            {
                if(picture!=null && Marshal.IsComObject(picture))Marshal.ReleaseComObject(picture);
            }
        }
    }
}
