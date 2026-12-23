using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;

namespace PowerfulPoint
{
    [Flags]
    internal enum StyleParts
    {
        Fill=1, Line=2, Shadow=4, Font=8, Paragraph=16, Margins=32, Fit=64,
        Appearance=Fill|Line|Shadow, AllFields=Appearance|Font|Paragraph|Margins|Fit,
        // PowerPoint's format painter also handles effects beyond the editable fields.
        Native=128
    }

    [DataContract]
    internal sealed partial class StyleEntry
    {
        [DataMember(IsRequired=true)] public int Version=1;
        [DataMember(IsRequired=true)] public string Name;
        [DataMember(IsRequired=true)] public StyleParts Parts;
        [DataMember(EmitDefaultValue=false)] public string Sample;
        [DataMember(EmitDefaultValue=false)] public int? Swatch;
        internal string FileName;

        public StyleEntry(StyleParts parts,string name=null)
        {
            Parts=parts;
            Name=name?.Trim();
        }

        public static bool ValidParts(StyleParts parts)=>parts==StyleParts.Native ||
            (parts!=0 && (parts & ~StyleParts.AllFields)==0);
        public bool Includes(StyleParts field)=>(Parts & field)==field;
        public bool Valid()=>Version==1 && ValidParts(Parts) && !string.IsNullOrWhiteSpace(Name) && Name.Length<=32 &&
            (Parts==StyleParts.Native)==!string.IsNullOrEmpty(Sample) &&
            Includes(StyleParts.Fill)==(fill!=null) && Includes(StyleParts.Line)==(line!=null) &&
            Includes(StyleParts.Shadow)==(shadow!=null) && Includes(StyleParts.Font)==(font!=null) &&
            Includes(StyleParts.Paragraph)==(paragraph!=null) && (Includes(StyleParts.Margins)?margins?.Length==4:margins==null) &&
            Includes(StyleParts.Fit)==(fit!=null);
    }

    // One shared in-memory copy per add-in. Only explicit saves are persisted.
    internal sealed class StyleLibrary
    {
        readonly string directory;
        public StyleEntry Copied {get;set;}
        public StyleLibrary(string path=null)
        {
            directory=path??Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "PowerfulPoint","Styles");
        }

        static DataContractJsonSerializer Serializer()=>new DataContractJsonSerializer(typeof(StyleEntry));
        public List<StyleEntry> Read(out int skipped)
        {
            var list=new List<StyleEntry>();
            skipped=0;
            if(!Directory.Exists(directory))return list;
            try
            {
                foreach(var file in new DirectoryInfo(directory).GetFiles("*.json").OrderByDescending(f=>f.LastWriteTimeUtc))
                {
                    if(!Guid.TryParseExact(Path.GetFileNameWithoutExtension(file.Name),"N",out _))continue;
                    try
                    {
                        using(var stream=file.OpenRead())
                        {
                            var entry=(StyleEntry)Serializer().ReadObject(stream);
                            if(entry==null || !entry.Valid()){skipped++;continue;}
                            entry.FileName=file.Name;
                            list.Add(entry);
                        }
                    }
                    catch(Exception e) when(e is IOException || e is UnauthorizedAccessException ||
                        e is SerializationException || e is System.Xml.XmlException){skipped++;}
                }
            }
            catch(Exception e) when(e is IOException || e is UnauthorizedAccessException)
            {throw new InvalidOperationException("无法读取本地样式库",e);}
            return list;
        }
        public void Save(StyleEntry style)
        {
            if(!style.Valid())throw new InvalidOperationException("请检查样式内容和名称");
            try
            {
                Directory.CreateDirectory(directory);
                using(new FileStream(Path.Combine(directory,"save.lock"),FileMode.OpenOrCreate,FileAccess.Write,
                    FileShare.None,1,FileOptions.DeleteOnClose))
                {
                    if(Read(out _).Any(s=>string.Equals(s.Name,style.Name,StringComparison.OrdinalIgnoreCase)))
                        throw new InvalidOperationException("已存在同名样式，请换一个名称");
                    string name=Guid.NewGuid().ToString("N")+".json";
                    string file=Path.Combine(directory,name);
                    string temp=file+".tmp";
                    try
                    {
                        using(var stream=File.Create(temp))Serializer().WriteObject(stream,style);
                        File.Move(temp,file);
                        style.FileName=name;
                    }
                    finally{File.Delete(temp);}
                }
            }
            catch(Exception e) when(e is IOException || e is UnauthorizedAccessException || e is SerializationException)
            {throw new InvalidOperationException("无法保存样式，请检查本地目录或稍后重试",e);}
        }
        public void Delete(StyleEntry entry)
        {
            if(!Guid.TryParseExact(Path.GetFileNameWithoutExtension(entry.FileName),"N",out var id))
                throw new InvalidOperationException("请重新打开样式库");
            try{File.Delete(Path.Combine(directory,id.ToString("N")+".json"));}
            catch(Exception e) when(e is IOException || e is UnauthorizedAccessException)
            {throw new InvalidOperationException("无法删除本地样式",e);}
        }
    }
}
