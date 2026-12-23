using System;
using static PowerfulPoint.Oklch;

namespace PowerfulPoint
{
    // Keep the original sRGB seed exact. Build separate tonal families and
    // slide roles in OKLCH so hue and perceptual lightness can vary independently.
    internal sealed class Palette
    {
        public const int Rows=4, Columns=5;
        public readonly int Seed;
        public readonly int[] Colors;
        public readonly bool Neutral;
        public readonly string Name;
        public Palette(int seed,string name=null,int[] saved=null)
        {
            Seed=seed;
            Name=name;
            var (light,chroma,hue)=Coordinates(seed);
            Neutral=chroma<.015;
            if(saved!=null){Colors=(int[])saved.Clone();return;}

            Colors=new int[Rows*Columns];
            double c=Neutral?0:Math.Min(.205,Math.Max(.075,chroma));
            // Background, secondary fill, brand color, emphasis and text.
            Colors[0]=Tone(.968,c*.1,hue);
            Colors[1]=Tone(.82,c*.46,hue);
            Colors[2]=seed;
            Colors[3]=Neutral?Tone(.61,.098,252):Tone(.675,c, hue+180);
            Colors[4]=Tone(.245,c*.17,hue);

            double[] levels={.955,.79,.61,.425,.245};
            int nearest=0;
            for(int i=0;i<Columns;i++)
            {
                double l=levels[i];
                if(Math.Abs(l-light)<Math.Abs(levels[nearest]-light))nearest=i;
                Colors[Columns+i]=Tone(l,c,hue);
                if(Neutral)
                {
                    // Achromatic colors have no meaningful hue to rotate.
                    Colors[2*Columns+i]=Tone(l,.027,245);
                    Colors[3*Columns+i]=Tone(l,.028,66);
                }
                else
                {
                    int offset=(i-2)*25;
                    Colors[2*Columns+i]=i==2?seed:Tone(Math.Max(.48,Math.Min(.76,light))+
                        .0017*Math.Abs(offset),c*.85,hue+offset);
                    Colors[3*Columns+i]=Tone(l,c,hue+180);
                }
            }
            Colors[Columns+nearest]=seed;
        }
    }
}
