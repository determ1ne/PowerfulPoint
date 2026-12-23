using System;
using System.IO;
using System.Linq;
using System.Runtime.Serialization.Json;
using System.ComponentModel;

namespace PowerfulPoint
{
    public sealed class Preferences
    {
        public bool Launch=true, Context;
        // Other windows may still have an older copy of the settings.
        internal bool SavedLaunch=true;
        public int Theme, Unit, Hidden, Pins, Collapsed;
        public int[] GroupOrder=DefaultOrder();
        public string[] SkippedConfirmations=Array.Empty<string>();
        // New groups get new IDs so saved visibility and collapse bits stay valid.
        internal static int[] DefaultOrder()=>UpgradeOrder(Enumerable.Range(0,Tool.StyleGroup).ToArray());
        static int[] UpgradeOrder(int[] previous)
        {
            var order=previous.ToList();
            if(!order.Contains(Tool.StyleGroup))order.Insert(order.IndexOf(9),Tool.StyleGroup);
            if(!order.Contains(Tool.LineGroup))order.Insert(order.IndexOf(Tool.StyleGroup),Tool.LineGroup);
            return order.ToArray();
        }
        internal static bool ValidOrder(int[] value)=>value!=null && value.Length==Tool.Titles.Length &&
            value.OrderBy(i=>i).SequenceEqual(Enumerable.Range(0,Tool.Titles.Length));
        internal int[] SavedOrder;
        internal static string PathName=>Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"PowerfulPoint","settings.json");
        public static Preferences Load()=>ReadFrom(PathName);
        internal static Preferences ReadFrom(string path)
        {
            try
            {
                using(var file=File.OpenRead(path))
                {
                    var prefs=(Preferences)new DataContractJsonSerializer(typeof(Preferences)).ReadObject(file);
                    prefs.SavedLaunch=prefs.Launch;
                    if(prefs.SkippedConfirmations==null)prefs.SkippedConfirmations=Array.Empty<string>();
                    if(prefs.GroupOrder!=null && (prefs.GroupOrder.Length==Tool.StyleGroup || prefs.GroupOrder.Length==Tool.LineGroup)
                        && prefs.GroupOrder.OrderBy(i=>i).SequenceEqual(Enumerable.Range(0,prefs.GroupOrder.Length)))
                        prefs.GroupOrder=UpgradeOrder(prefs.GroupOrder);
                    else if(!ValidOrder(prefs.GroupOrder))prefs.GroupOrder=DefaultOrder();
                    prefs.SavedOrder=prefs.GroupOrder;
                    if(prefs.Unit>=0 && prefs.Unit<4 && prefs.Theme>=0 && prefs.Theme<4)return prefs;
                }
            }
            catch(Exception){ /* Invalid or missing profile. */ }
            var defaults=new Preferences();
            defaults.SavedOrder=defaults.GroupOrder;
            return defaults;
        }
        public void Save()=>WriteTo(PathName);
        internal void WriteTo(string path)
        {
            var latest=ReadFrom(path);
            if(Launch==SavedLaunch)Launch=latest.Launch;
            // Each drag replaces the array. Unrelated edits in an older window
            // must not undo a layout saved by the active window.
            if(ReferenceEquals(GroupOrder,SavedOrder))GroupOrder=latest.GroupOrder;
            // Confirmation preferences are shared by all open windows.
            SkippedConfirmations=latest.SkippedConfirmations;
            Store(path);
        }
        internal static void SetConfirmations(string path,string skip)
        {
            var latest=ReadFrom(path);
            latest.SkippedConfirmations=skip==null?Array.Empty<string>():
                latest.SkippedConfirmations.Union(new[]{skip}).ToArray();
            latest.Store(path);
        }
        void Store(string path)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            var tmp=path+".tmp";
            using(var file=File.Create(tmp))new DataContractJsonSerializer(typeof(Preferences)).WriteObject(file,this);
            if(File.Exists(path))File.Replace(tmp,path,null);else File.Move(tmp,path);
            SavedLaunch=Launch;
            SavedOrder=GroupOrder;
        }
    }

    internal sealed class PaneModel:INotifyPropertyChanged
    {
        public readonly Preferences Options;
        readonly Action persist;
        public PaneModel(Preferences options,Action save)
        {
            Options=options;
            persist=save??options.Save;
        }
        public Snapshot State {get;private set;}=new Snapshot{Block="正在读取选区"};
        public event PropertyChangedEventHandler PropertyChanged;
        string status;
        bool confirmOrder;
        public string Status
        {
            get=>State.Block??status??(State.Count==0?"请选择对象":State.Editing?"正在编辑文字":
                confirmOrder?$"已选 {State.Count} 个 · 确认顺序":$"已选择 {State.Count} 个对象");
            set{status=value;PropertyChanged?.Invoke(this,new PropertyChangedEventArgs(nameof(Status)));}
        }
        public bool Update(Snapshot state,bool ambiguous)
        {
            confirmOrder=ambiguous && state.Count>1;
            bool change=state.Key!=State.Key;
            State=state;
            Status=change?null:status;
            return change;
        }
        public bool Visible(int group)
        {
            var p=Options;
            if((p.Hidden&(1<<group))!=0)return false;
            if(!p.Context || (p.Pins&(1<<group))!=0)return true;
            var s=State;
            if(group==Tool.StyleGroup)return s.Count>0;
            if(group==Tool.LineGroup)return s.Count>0 && s.Items.All(i=>i.Segment.HasValue);
            if(group>=9)return s.Text;
            if(group==3)return true;
            if(group==5)return s.ClipError==null || s.Count>0 && !s.Editing;
            if(s.Count==0 || s.Editing)return false;
            if(group==8)return s.Items.All(i=>i.TextBox);
            if(group==1 || group==6)return s.Count>1;
            if(group==4)return s.Items.All(i=>i.Vector || i.TextBox);
            return true;
        }
        public void Save()
        {
            try{persist();}catch(Exception){Status="无法写入本机设置，请检查目录权限";}
        }
#if DEBUG
        Snapshot previous;
        public void Record(){previous=State;Status="已记录当前选区";}
        public string Compare()
        {
            if(previous==null || State.Scope==null || previous.Scope!=State.Scope)return "请先在同一窗口和页面记录前值";
            var a=previous.Items.ToDictionary(s=>s.Id); var b=State.Items.ToDictionary(s=>s.Id);
            var lines=a.Keys.Union(b.Keys).Select(id=>!a.ContainsKey(id)?$"新增 #{id}":!b.ContainsKey(id)?$"消失 #{id}":
                a[id].ToString()==b[id].ToString()?null:$"#{id}  原 {a[id]}\n现 {b[id]}").Where(x=>x!=null);
            return string.Join("\n",lines.DefaultIfEmpty("未发现属性变化"));
        }
#endif
    }
}
