using System;

namespace PowerfulPoint
{
    // OKLCH uses a fractional lightness, absolute chroma and a hue in degrees.
    internal static class Oklch
    {
        static double Linear(int channel)
        {
            double x=channel/255d;
            return x<=.04045?x/12.92:Math.Pow((x+.055)/1.055,2.4);
        }
        static int Encode(double linear)
        {
            double x=Math.Min(1,Math.Max(0,linear));
            return (int)Math.Round(255*(x<=.0031308?12.92*x:1.055*Math.Pow(x,1/2.4)-.055));
        }
        public static (double light,double chroma,double hue) Coordinates(int rgb,double previousHue=0)
        {
            double r=Linear(ColorMath.Channel(rgb,0)),g=Linear(ColorMath.Channel(rgb,1)),b=Linear(ColorMath.Channel(rgb,2));
            double l=Math.Pow(.4122214708*r+.5363325363*g+.0514459929*b,1d/3);
            double m=Math.Pow(.2119034982*r+.6806995451*g+.1073969566*b,1d/3);
            double s=Math.Pow(.0883024619*r+.2817188376*g+.6299787005*b,1d/3);
            double a=1.9779984951*l-2.428592205*m+.4505937099*s;
            double k=.0259040371*l+.7827717662*m-.808675766*s;
            double light=.2104542553*l+.793617785*m-.0040720468*s;
            double chroma=Math.Sqrt(a*a+k*k);
            // Matrix rounding leaves a tiny residual even for pure grey.
            if(chroma<1e-7)return (light,0,previousHue);
            return (light,chroma,(Math.Atan2(k,a)*180/Math.PI+360)%360);
        }
        static double Cube(double x)=>x*x*x;
        public static int Tone(double light,double chroma,double hue)=>Tone(light,chroma,hue,out _);
        public static int Tone(double light,double chroma,double hue,out bool mapped)
        {
            mapped=false;
            if(light<=0 || light>=1)
            {
                mapped=chroma>0;
                return light<=0?0:0xffffff;
            }
            double u=Math.Cos(hue*Math.PI/180),v=Math.Sin(hue*Math.PI/180);
            // If a tone falls outside the display gamut, reduce chroma only.
            double low=0,high=chroma;
            int grey=Encode(light*light*light);
            int result=ColorMath.Rgb(grey,grey,grey);
            if(chroma==0)return result;
            for(int step=0;step<=13;step++)
            {
                double c=step==0?chroma:(low+high)/2;
                double a=c*u,b=c*v;
                double l=Cube(light+.3963377774*a+.2158037573*b);
                double m=Cube(light-.1055613458*a-.0638541728*b);
                double s=Cube(light-.0894841775*a-1.291485548*b);
                double red=4.0767416621*l-3.3077115913*m+.2309699292*s;
                double green=-1.2684380046*l+2.6097574011*m-.3413193965*s;
                double blue=-.0041960863*l-.7034186147*m+1.707614701*s;
                // Allow for floating-point error on saturated sRGB primaries.
                const double epsilon=1e-7;
                if(red< -epsilon || red>1+epsilon || green< -epsilon || green>1+epsilon ||
                    blue< -epsilon || blue>1+epsilon)
                {
                    mapped=true;
                    high=c;
                    continue;
                }
                low=c;
                result=ColorMath.Rgb(Encode(red),Encode(green),Encode(blue));
                if(step==0)break;
            }
            return result;
        }
    }
}
