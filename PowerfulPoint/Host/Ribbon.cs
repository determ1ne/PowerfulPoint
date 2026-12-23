using System;
using System.Runtime.InteropServices;
using O=Microsoft.Office.Core;

namespace PowerfulPoint
{
    [ComVisible(true),ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class Ribbon:O.IRibbonExtensibility
    {
        O.IRibbonUI ui;
        internal Func<bool> Visible;
        internal Action<bool> Toggle;
        internal Action Settings;
        public string GetCustomUI(string ribbonID)=>@"<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui' onLoad='Loaded'>
            <ribbon><tabs><tab id='PowerfulPointTab' label='PowerfulPoint' insertAfterMso='TabHome'>
              <group id='PowerfulPointTools' label='工具'>
                <toggleButton id='DesignTools' label='设计工具' size='large' imageMso='DesignerPane'
                  getPressed='Pressed' onAction='SwitchPane' screentip='显示或关闭当前窗口的设计工具' />
              </group>
              <group id='PowerfulPointOptions' label='选项'>
                <button id='DesignPreferences' label='设置' size='large' imageMso='AddInManager'
                  onAction='OpenSettings' screentip='设置设计工具默认打开方式、外观和工具组' />
              </group>
            </tab></tabs></ribbon></customUI>";
        public void Loaded(O.IRibbonUI ribbon){ui=ribbon;}
        public bool Pressed(O.IRibbonControl control)=>Visible?.Invoke()??false;
        public void SwitchPane(O.IRibbonControl control,bool pressed)=>Toggle?.Invoke(pressed);
        public void OpenSettings(O.IRibbonControl control)=>Settings?.Invoke();
        internal void Sync()
        {
            try{ui?.InvalidateControl("DesignTools");}catch(COMException){}
        }
    }
}
