using System;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Media;

namespace PowerfulPoint
{
    internal enum Confirmation { Cancel, Once, Always }

    internal sealed class Confirmations
    {
        readonly string path;
        public Confirmations():this(Preferences.PathName){}
        public Confirmations(string settingsPath){path=settingsPath;}

        public bool Ask(string id,Func<Confirmation> show,Action saveFailed)
        {
            if(Preferences.ReadFrom(path).SkippedConfirmations.Contains(id))return true;
            var choice=show();
            if(choice==Confirmation.Cancel)return false;
            if(choice==Confirmation.Always)
            {
                try{Preferences.SetConfirmations(path,id);}
                catch(Exception){saveFailed();}
            }
            return true;
        }
        public void Reset()=>Preferences.SetConfirmations(path,null);
    }

    internal static class ConfirmationDialog
    {
        const int Ok=1, Cancel=2;
        const uint AllowCancel=0x8, RelativeToOwner=0x1000, OkButton=1, CancelButton=8;
        const string Title="PowerfulPoint · 设计工具";
        const string Verification="不再提示此操作";

        // Request common controls v6 for this call only. Changing visual styles
        // process-wide would also affect PowerPoint and other loaded add-ins.
        [StructLayout(LayoutKind.Sequential,CharSet=CharSet.Unicode)]
        struct ActCtx
        {
            public uint Size,Flags;
            public string Source;
            public ushort Architecture,Language;
            public IntPtr Directory,ResourceName,ApplicationName,Module;
        }
        [DllImport("kernel32.dll",CharSet=CharSet.Unicode)]
        static extern IntPtr CreateActCtx(ref ActCtx context);
        [DllImport("kernel32.dll")]
        static extern bool ActivateActCtx(IntPtr context,out IntPtr cookie);
        [DllImport("kernel32.dll")]
        static extern bool DeactivateActCtx(uint flags,IntPtr cookie);
        [DllImport("kernel32.dll")]
        static extern void ReleaseActCtx(IntPtr context);

        // TASKDIALOGCONFIG is byte-packed on both 32-bit and 64-bit Office.
        [StructLayout(LayoutKind.Sequential,CharSet=CharSet.Unicode,Pack=1)]
        struct DialogConfig
        {
            public uint Size;
            public IntPtr Parent,Instance;
            public uint Flags,CommonButtons;
            public string WindowTitle;
            public IntPtr MainIcon;
            public string MainInstruction,Content;
            public uint ButtonCount;
            public IntPtr Buttons;
            public int DefaultButton;
            public uint RadioCount;
            public IntPtr Radios;
            public int DefaultRadio;
            public string VerificationText,ExpandedInfo,ExpandedControl,CollapsedControl;
            public IntPtr FooterIcon;
            public string Footer;
            public IntPtr Callback,CallbackData;
            public uint Width;
        }
        [DllImport("comctl32.dll",ExactSpelling=true)]
        static extern int TaskDialogIndirect([In] ref DialogConfig config,out int button,IntPtr radio,
            [MarshalAs(UnmanagedType.Bool)] out bool isChecked);

        public static Confirmation Show(IntPtr owner,string name,string warning)
        {
            var config=new DialogConfig{
                Size=(uint)Marshal.SizeOf(typeof(DialogConfig)), Parent=owner,
                Flags=AllowCancel|RelativeToOwner, CommonButtons=OkButton|CancelButton,
                DefaultButton=Cancel, WindowTitle=Title, MainInstruction=name, Content=warning,
                MainIcon=new IntPtr(0xffff), // TD_WARNING_ICON
                VerificationText=Verification
            };
            var styles=new ActCtx{
                Size=(uint)Marshal.SizeOf(typeof(ActCtx)),Flags=0x08, // ACTCTX_FLAG_RESOURCE_NAME_VALID
                Source=typeof(System.Windows.Forms.Control).Assembly.Location,
                ResourceName=new IntPtr(101) // .NET Framework WinForms visual styles manifest
            };
            IntPtr context=CreateActCtx(ref styles),cookie=IntPtr.Zero;
            bool valid=context!=new IntPtr(-1);
            bool active=valid && ActivateActCtx(context,out cookie);
            try
            {
                if(TaskDialogIndirect(ref config,out int button,IntPtr.Zero,out bool skip)>=0)
                    return Choice(button==Ok,skip);
            }
            catch(EntryPointNotFoundException){ /* Office host without common controls v6. */ }
            catch(DllNotFoundException){}
            finally
            {
                if(active)DeactivateActCtx(0,cookie);
                if(valid)ReleaseActCtx(context);
            }
            return Fallback(owner,name,warning);
        }
        internal static Confirmation Choice(bool accepted,bool skip)=>
            !accepted?Confirmation.Cancel:skip?Confirmation.Always:Confirmation.Once;

        static Confirmation Fallback(IntPtr owner,string name,string warning)
        {
            var panel=new StackPanel{Margin=new Thickness(20)};
            var dialog=new Window{
                Title=Title,Content=panel,Width=400,SizeToContent=SizeToContent.Height,
                FontFamily=new FontFamily("Microsoft YaHei UI"),FontSize=13,
                ResizeMode=ResizeMode.NoResize,ShowInTaskbar=false,
                WindowStartupLocation=WindowStartupLocation.CenterOwner
            };
            new WindowInteropHelper(dialog){Owner=owner};
            panel.Children.Add(new TextBlock{Text=name,FontSize=17,FontWeight=FontWeights.SemiBold});
            panel.Children.Add(new TextBlock{Text=warning,TextWrapping=TextWrapping.Wrap,Margin=new Thickness(0,12,0,16)});
            var skip=new CheckBox{Content=Verification};
            panel.Children.Add(skip);
            var buttons=new StackPanel{Orientation=Orientation.Horizontal,HorizontalAlignment=HorizontalAlignment.Right,
                Margin=new Thickness(0,18,0,0)};
            var ok=new Button{Content="确定",Width=80,Height=28,Margin=new Thickness(0,0,8,0)};
            var cancel=new Button{Content="取消",Width=80,Height=28,IsCancel=true,IsDefault=true};
            ok.Click+=(o,e)=>dialog.DialogResult=true;
            buttons.Children.Add(ok);buttons.Children.Add(cancel);panel.Children.Add(buttons);
            dialog.Loaded+=(o,e)=>cancel.Focus();
            return Choice(dialog.ShowDialog()==true,skip.IsChecked==true);
        }
    }
}
