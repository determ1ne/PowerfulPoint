using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;

namespace PowerfulPoint
{
    // One active palette per document window. Saved snapshots are shared by
    // all documents and independent of the preferences saved by each pane.
    internal sealed class PaletteLibrary
    {
        [DataContract]
        sealed class Entry
        {
            [DataMember(IsRequired=true)] public string Name;
            [DataMember(IsRequired=true)] public int Seed;
            [DataMember(IsRequired=true)] public int[] Colors;
        }

        readonly string path;
        public Palette Active {get;set;}
        public PaletteLibrary(string file){path=file;}
        public PaletteLibrary():this(Path.Combine(Path.GetDirectoryName(Preferences.PathName),"palettes.json")){}

        static bool SameName(string a,string b)=>string.Equals(a,b,StringComparison.OrdinalIgnoreCase);
        static bool IsColor(int value)=>value>=0 && value<=0xffffff;
        static DataContractJsonSerializer Serializer()=>new DataContractJsonSerializer(typeof(Entry[]));

        public List<Palette> Read()
        {
            var list=new List<Palette>();
            try
            {
                using(var stream=File.OpenRead(path))
                {
                    var entries=Serializer().ReadObject(stream) as Entry[];
                    if(entries==null)throw new InvalidDataException();
                    foreach(var e in entries)
                    {
                        if(e==null || string.IsNullOrWhiteSpace(e.Name) || !IsColor(e.Seed) ||
                            e.Colors==null || e.Colors.Length!=Palette.Rows*Palette.Columns || !e.Colors.All(IsColor))
                            throw new InvalidDataException();
                        list.Add(new Palette(e.Seed,e.Name,e.Colors));
                    }
                }
            }
            catch(FileNotFoundException){return list;}
            catch(DirectoryNotFoundException){return list;}
            catch(Exception e) when(e is IOException || e is UnauthorizedAccessException ||
                e is InvalidDataException || e is SerializationException || e is System.Xml.XmlException)
            {
                throw new InvalidOperationException("无法读取本地色板，请检查 palettes.json",e);
            }
            return list;
        }

        void Change(Action<List<Palette>> change)
        {
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(path));
                // Serialize read-modify-write across PowerPoint processes. Never
                // replace a damaged file with an empty collection.
                using(new FileStream(path+".lock",FileMode.OpenOrCreate,FileAccess.Write,FileShare.None,1,FileOptions.DeleteOnClose))
                {
                    var list=Read();
                    change(list);
                    var entries=list.Select(p=>new Entry{Name=p.Name,Seed=p.Seed,Colors=p.Colors}).ToArray();
                    var temp=path+".tmp";
                    using(var stream=File.Create(temp))Serializer().WriteObject(stream,entries);
                    if(File.Exists(path))File.Replace(temp,path,null);else File.Move(temp,path);
                }
            }
            catch(Exception e) when(e is IOException || e is UnauthorizedAccessException || e is SerializationException)
            {
                throw new InvalidOperationException("无法写入本地色板，请稍后重试",e);
            }
        }

        public void Save(string name,Palette palette)
        {
            name=name?.Trim();
            if(string.IsNullOrEmpty(name) || name.Length>32)throw new InvalidOperationException("请输入 1 到 32 个字符的名称");
            var saved=new Palette(palette.Seed,name,palette.Colors);
            Change(list=>{
                if(list.Any(p=>SameName(p.Name,name)))throw new InvalidOperationException("名称已使用，请换一个名称");
                list.Insert(0,saved);
            });
            Active=saved;
        }

        public void Delete(Palette palette)
        {
            bool Matches(Palette p)=>p!=null && SameName(p.Name,palette.Name) &&
                p.Seed==palette.Seed && p.Colors.SequenceEqual(palette.Colors);
            Change(list=>{
                if(list.RemoveAll(p=>Matches(p))==0)throw new InvalidOperationException("色板已更改，请重新打开列表");
            });
            if(Matches(Active))Active=new Palette(Active.Seed,null,Active.Colors);
        }
    }
}
