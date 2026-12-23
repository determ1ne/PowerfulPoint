using System;
using System.Globalization;

namespace PowerfulPoint
{
    // UI and snapshots use 0xRRGGBB. Office stores red in the low byte.
    internal static class ColorMath
    {
        public const int None=-1;
        public static int SwapRedBlue(int rgb)=>((rgb&255)<<16)|(rgb&0xff00)|((rgb>>16)&255);
        public static string Hex(int rgb)=>rgb.ToString("X6",CultureInfo.InvariantCulture);
        public static bool Parse(string text,out int rgb)
        {
            rgb=0;
            var value=(text??"").Trim();
            if(value.StartsWith("#"))value=value.Substring(1);
            return value.Length==6 && int.TryParse(value,NumberStyles.AllowHexSpecifier,CultureInfo.InvariantCulture,out rgb);
        }
        public static int Rgb(int r,int g,int b)=>(r<<16)|(g<<8)|b;
        public static int Channel(int rgb,int index)=>(rgb>>(16-index*8))&255;
        static double Clamp(double v)=>Math.Max(0,Math.Min(1,v));
        static int Byte(double v)=>(int)Math.Round(255*Clamp(v));
        // H is in degrees. Saturation, lightness and value are fractions.
        static int Compose(double h,double chroma,double offset)
        {
            double hue=((h%360)+360)%360/60;
            int ChannelAt(double n)
            {
                double k=(n+hue)%6;
                return Byte(offset+chroma*Clamp(Math.Abs(k-3)-1));
            }
            return Rgb(ChannelAt(0),ChannelAt(4),ChannelAt(2));
        }
        public static int Hsl(double h,double s,double l)
        {
            double c=(1-Math.Abs(2*l-1))*s;
            return Compose(h,c,l-c/2);
        }
        public static int Hsv(double h,double s,double v)=>Compose(h,s*v,v*(1-s));
        public static (double hue,double saturation,double light,double sv,double value) Components(int rgb,double lastHue=0)
        {
            double r=Channel(rgb,0)/255d,g=Channel(rgb,1)/255d,b=Channel(rgb,2)/255d;
            double max=Math.Max(r,Math.Max(g,b)),min=Math.Min(r,Math.Min(g,b)),c=max-min;
            double l=(max+min)/2,h=lastHue;
            if(c>0)h=(360+60*(max==r?(g-b)/c:max==g?2+(b-r)/c:4+(r-g)/c))%360;
            return (h,c==0?0:Clamp(c/(1-Math.Abs(2*l-1))),l,max==0?0:c/max,max);
        }
    }
}
