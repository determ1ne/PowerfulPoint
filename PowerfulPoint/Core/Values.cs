using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace PowerfulPoint
{
    internal class Order
    {
        string scope;
        public List<int> Ids=new List<int>();
        public bool Unknown;
        public void Update(string key, int[] next)
        {
            if(scope!=key){ Ids.Clear(); scope=key; Unknown=false; }
            Ids.RemoveAll(i=>!next.Contains(i));
            if(Ids.Count<=1) Unknown=false;
            var added=next.Except(Ids).ToArray();
            Unknown |= added.Length>1;
            Ids.AddRange(added);
        }
        public void Move(int index,int dest)
        {
            int id=Ids[index];
            Ids.RemoveAt(index); Ids.Insert(dest,id); Unknown=false;
        }
    }

    internal static class Values
    {
        public static readonly string[] Units={"cm","mm","pt","in"};
        public static double Factor(int unit) => new[]{72/2.54,72/25.4,1,72}[unit];
        public static double Parse(string text,int unit)
        {
            if(!double.TryParse(text,NumberStyles.Float,CultureInfo.CurrentCulture,out double number)
                || !(number>=0 && number*Factor(unit)<=1584))
                throw new InvalidOperationException("请输入有效边距（0 至 1584 pt），超出范围已取消");
            return number*Factor(unit);
        }

        // Framework StringInfo predates extended emoji sequences.
        public static IEnumerable<(int start,int length)> Parts(string text,bool paragraphs)
        {
            if(paragraphs)
            {
                int start=0;
                foreach(string part in text.Split('\r'))
                {
                    yield return (start,part.Length);
                    start+=part.Length+1;
                }
                yield break;
            }
            int i=0;
            while(i<text.Length)
            {
                int start=i;
                int first=char.ConvertToUtf32(text,i);
                i+=first>65535?2:1;
                bool flag=first>=0x1f1e6 && first<=0x1f1ff;
                bool join=false;
                while(i<text.Length)
                {
                    int c=char.ConvertToUtf32(text,i);
                    var category=CharUnicodeInfo.GetUnicodeCategory(text,i);
                    if(!join && c!=0x200d && !(flag && c>=0x1f1e6 && c<=0x1f1ff)
                        && !(c>=0x1f3fb && c<=0x1f3ff) && !(c>=0xe0020 && c<=0xe007f)
                        && category!=UnicodeCategory.NonSpacingMark && category!=UnicodeCategory.SpacingCombiningMark
                        && category!=UnicodeCategory.EnclosingMark) break;
                    join=c==0x200d;
                    flag=false;
                    i+=c>65535?2:1;
                }
                yield return (start,i-start);
            }
        }

        public static IEnumerable<int> Reading(Box[] boxes)
        {
            var remaining=Enumerable.Range(0,boxes.Length).OrderBy(i=>boxes[i].Y).ToList();
            while(remaining.Count>0)
            {
                Box a=boxes[remaining[0]];
                var row=remaining.Where(i=>boxes[i].Y-a.Y<=.45*Math.Min(a.H,boxes[i].H))
                    .OrderBy(i=>boxes[i].X).ThenBy(i=>i).ToList();
                foreach(int i in row){remaining.Remove(i);yield return i;}
            }
        }
    }
}
