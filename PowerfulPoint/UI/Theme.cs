using System;
using System.Windows;
using System.Windows.Media;
using Windows.UI.ViewManagement;

namespace PowerfulPoint
{
    internal sealed class Theme:IDisposable
    {
        readonly FrameworkElement view;
        readonly Preferences preferences;
        UISettings system;
        readonly OfficeIcons office;
        public bool Dark {get;private set;}
        public event Action Applied;
        public Theme(FrameworkElement view,Preferences p,OfficeIcons office)
        {
            this.view=view;preferences=p;this.office=office;
            try{system=new UISettings();system.ColorValuesChanged+=Changed;}
            catch(Exception){system=null;}
            SystemParameters.StaticPropertyChanged+=Refresh;
            Apply();
        }
        void Changed(UISettings sender,object args)=>view.Dispatcher.BeginInvoke(new Action(Apply));
        void Refresh(object sender,System.ComponentModel.PropertyChangedEventArgs e)=>Changed(null,null);
        public void Apply()
        {
            bool dark=preferences.Theme==2;
            var officeDark=preferences.Theme==0?office?.Dark:null;
            if(officeDark.HasValue)dark=officeDark.Value;
            else if((preferences.Theme==0 || preferences.Theme==3) && system!=null)
            {
                try{var c=system.GetColorValue(UIColorType.Background);dark=c.R+c.G+c.B<384;}catch(Exception){dark=false;}
            }
            void Set(string id,string light,string night,Brush contrast)
            {
                view.Resources[id]=SystemParameters.HighContrast?contrast:
                    new SolidColorBrush((Color)ColorConverter.ConvertFromString(dark?night:light));
            }
            Set("Canvas","#FFFFFF","#0A0A0A",SystemColors.WindowBrush);
            Set("Card","#FFFFFF","#202020",SystemColors.WindowBrush);
            Set("Surface","#FAFAFA","#262626",SystemColors.WindowBrush);
            Set("OnAccent","#FFFFFF","#160E09",SystemColors.HighlightTextBrush);
            Set("Ink","#242424","#FFFFFF",SystemColors.WindowTextBrush);
            Set("SettingsInk","#000000","#FFFFFF",SystemColors.WindowTextBrush);
            Set("Muted","#595959","#C8C8C8",SystemColors.WindowTextBrush);
            Set("Line","#A6A6A6","#707070",SystemColors.WindowTextBrush);
            Set("Rule","#C8C8C8","#666666",SystemColors.WindowTextBrush);
            Set("Heading","#202020","#FFFFFF",SystemColors.WindowTextBrush);
            Set("Accent","#BA421E","#E68143",SystemColors.HighlightBrush);
            Set("ToolFace","#ECF0F4","#282A2E",SystemColors.ControlBrush);
            Set("Choice","#FCE5DB","#633821",SystemColors.HighlightBrush);
            Set("Hover","#DFE5EB","#383B40",SystemColors.HighlightBrush);
            Set("Down","#DDDDDD","#424242",SystemColors.HighlightBrush);
            Set("Selected","#161616","#FFFFFF",SystemColors.HighlightTextBrush);
            Dark=dark;
            Applied?.Invoke();
        }
        public void Dispose()
        {
            SystemParameters.StaticPropertyChanged-=Refresh;
            if(system!=null)system.ColorValuesChanged-=Changed;
        }
    }
}
