$ErrorActionPreference='Stop'
[void](New-Item "$PSScriptRoot\bin" -ItemType Directory -Force)
Add-Type -AssemblyName PresentationFramework,WindowsFormsIntegration
$asm=[Reflection.Assembly]::LoadFrom((Resolve-Path "$PSScriptRoot\..\PowerfulPoint\bin\Debug\PowerfulPoint.dll"))
function New-InstanceOfType($name) { [Activator]::CreateInstance($asm.GetType("PowerfulPoint.$name"),$true) }
try{
    # Test folding all groups without reading or writing the user's group state.
    $prefs=New-InstanceOfType Preferences
    $readPrefs=$prefs.GetType().GetMethod('ReadFrom',[Reflection.BindingFlags]'NonPublic,Static')
    $writePrefs=$prefs.GetType().GetMethod('WriteTo',[Reflection.BindingFlags]'NonPublic,Instance')
    $path=[IO.Path]::Combine($PSScriptRoot,'bin\layout-test.json')
    [IO.File]::WriteAllText($path,'{"Theme":2,"Launch":true,"Collapsed":4}')
    $older=$readPrefs.Invoke($null,@($path))
    $latest=$readPrefs.Invoke($null,@($path))
    if(($latest.GroupOrder -join ',') -ne ((@(0..8)+@(12,11,9,10)) -join ',') -or $latest.Collapsed -ne 4){throw 'Missing order migration'}
    [IO.File]::WriteAllText($path,'{"GroupOrder":[10,9,8,7,6,5,4,3,2,1,0],"Hidden":2}')
    $custom=$readPrefs.Invoke($null,@($path))
    if(($custom.GroupOrder -join ',') -ne '10,12,11,9,8,7,6,5,4,3,2,1,0' -or $custom.Hidden -ne 2){throw 'Custom order migration'}
    [IO.File]::WriteAllText($path,'{"GroupOrder":[11,0,1,2,3,4,5,6,7,8,9,10],"Collapsed":2048}')
    $previous=$readPrefs.Invoke($null,@($path))
    if(($previous.GroupOrder -join ',') -ne '12,11,0,1,2,3,4,5,6,7,8,9,10' -or $previous.Collapsed -ne 2048){throw 'Line group migration'}
    $latest.GroupOrder=[int[]](12..0)
    $writePrefs.Invoke($latest,@($path))
    $older.Unit=1
    $writePrefs.Invoke($older,@($path))
    $prompts=[Activator]::CreateInstance($asm.GetType('PowerfulPoint.Confirmations'),[object[]]@($path))
    $cancel={ 'Cancel' }
    $fail={ throw 'Could not save confirmation preferences' }
    if($prompts.Ask('group',$cancel,$fail)){throw 'Ignored cancel'}
    if(!$prompts.Ask('group',{ 'Once' },$fail) -or $prompts.Ask('group',$cancel,$fail)){throw 'Remembered one-time approval'}
    if(!$prompts.Ask('group',{ 'Always' },$fail)){throw 'Missing approval'}
    $writePrefs.Invoke($older,@($path))
    if(!$prompts.Ask('group',$cancel,$fail) -or $prompts.Ask('ungroup',$cancel,$fail)){throw 'Incorrect confirmation scope'}
    $prompts.Reset()
    if($prompts.Ask('group',$cancel,$fail)){throw 'Confirmation reset failed'}
    Write-Host 'PASS cancel, one-time approval, per-command persistence, stale window and reset'
    $loaded=$readPrefs.Invoke($null,@($path))
    if(($loaded.GroupOrder -join ',') -ne (12..0 -join ',') -or $loaded.Unit -ne 1){throw 'Stale window lost saved order'}
    [IO.File]::WriteAllText($path,'{"Theme":2,"Launch":true,"GroupOrder":[0,1,2,3,3,5,6,7,8,9,10]}')
    $fixed=$readPrefs.Invoke($null,@($path))
    if(($fixed.GroupOrder -join ',') -ne ((@(0..8)+@(12,11,9,10)) -join ',') -or $fixed.Theme -ne 2){throw 'Invalid order not repaired'}
    Write-Host 'PASS profile migration, order persistence, stale window and invalid order'
    $pane=[Activator]::CreateInstance($asm.GetType("PowerfulPoint.Pane"),[object[]]@($prefs,[Action]{}))
    $single=New-InstanceOfType Snapshot
    $single.Key='single'
    $empty=New-InstanceOfType Snapshot
    $empty.Key='empty'
    $snap=New-InstanceOfType Snapshot
    $a=New-InstanceOfType Item
    $a.Id=1;$a.Name='矩形 1';$a.Auto=$true;$a.Vector=$true;$a.Margins=[double[]](7,7,3,3)
    $b=New-InstanceOfType Item
    $b.Id=2;$b.Name='矩形 2';$b.Margins=[double[]](0,7,3,3);$b.Auto=$true;$b.Vector=$true
    $single.Items=@($a)
    $b.Name='用于检查下拉框宽度的长对象名称' * 10
    $snap.Items=@($a,$b);$snap.Key='sample';$snap.Pane=$true;$snap.Pointer=$true
    $snap.Rails.X.Add(-1);$snap.Rails.X.Add(1);$snap.Rails.Y.Add(-1);$snap.Rails.Y.Add(1)
    $pane.Update($snap,$false)
    $fields=[Reflection.BindingFlags]'NonPublic,Instance'
    $groups=$pane.GetType().GetField('groups',$fields).GetValue($pane)
    $order=$pane.GetType().GetField('order',$fields).GetValue($pane)
    $tools=$pane.GetType().GetField('controls',$fields).GetValue($pane)
    foreach($tool in $tools.Values){
        if($tool.ToolTip -isnot [Windows.Controls.ToolTip] -or !$tool.ToolTip.Content -or
           ![Windows.Controls.ToolTipService]::GetShowOnDisabled($tool)){throw 'Missing tool hint'}
    }
    if($tools['distX'].IsEnabled -or $tools['distX'].ToolTip.Content -notmatch '不可用'){throw 'Missing disabled reason'}
    foreach($action in 'lineHorizontalLeft','lineHorizontalRight','lineVerticalTop','lineVerticalBottom'){
        if($tools[$action].IsEnabled -or $tools[$action].ToolTip.Content -notmatch '直线'){throw 'Line selection hint'}
    }
    Write-Host 'PASS tooltips and disabled reason'
    $orderBar=$pane.GetType().GetField('sequence',$fields).GetValue($pane)
    function Get-GroupLayout {
        $positions=foreach($group in $groups){
            if($group.Visibility -ne 'Visible'){throw 'Unexpected hidden group'}
            $origin=$group.TranslatePoint([Windows.Point]::new(0,0),$pane)
            "$($origin.X),$($origin.Y),$($group.ActualWidth),$($group.ActualHeight)"
        }
        $positions -join '|'
    }
    function Get-Position($element) {
        $element.TranslatePoint([Windows.Point]::new(0,0),$pane)
    }
    function Assert-Columns {
        $ends=@{}
        foreach($group in $groups[0..8]){
            $pos=Get-Position $group
            $x=[int]$pos.X
            if($ends.ContainsKey($x) -and [Math]::Abs($pos.Y-$ends[$x]) -gt 1){throw "Gap or overlap at $pos"}
            $ends[$x]=$pos.Y+$group.ActualHeight
        }
        if($ends.Count -ne 2){throw 'Expected two independent columns'}
        if((Get-Position $groups[9]).Y -lt ($ends.Values|Measure-Object -Maximum).Maximum){throw 'Editors overlap groups'}
    }
    function Test-GroupGestures {
        $scroll=$pane.GetType().GetField('scroll',$fields).GetValue($pane)
        function Invoke-Gesture($method,[object[]]$arguments){
            $pane.GetType().GetMethod($method,$fields).Invoke($pane,$arguments)
        }
        function Get-HeaderPoint($index){
            $exp=$groups[$index].Child
            $target=$exp.Template.FindName('GroupToggle',$exp)
            $target.TranslatePoint([Windows.Point]::new(24,14),$scroll)
        }
        $original=Get-GroupLayout
        $a0=Get-HeaderPoint 0
        $a1=Get-HeaderPoint 1
        Invoke-Gesture StartGesture @(0,$a0)
        Invoke-Gesture TrackGesture @([Windows.Point]::new($a0.X+1,$a0.Y))
        Invoke-Gesture EndGesture @($a0)
        if($groups[0].Child.IsExpanded){throw 'Click should collapse group'}
        $groups[0].Child.IsExpanded=$true
        $pane.UpdateLayout()
        Invoke-Gesture StartGesture @(0,$a0)
        Invoke-Gesture TrackGesture @($a1)
        if(!$groups[1].BorderBrush){throw 'No drop target highlight'}
        Invoke-Gesture CancelDrag @()
        if($groups[1].BorderBrush -or (Get-GroupLayout) -ne $original){throw 'Cancel changed layout'}
        Invoke-Gesture StartGesture @(0,$a0)
        Invoke-Gesture TrackGesture @($a1)
        Invoke-Gesture EndGesture @($a1)
        $pane.UpdateLayout()
        if((Get-HeaderPoint 0) -ne $a1 -or (Get-HeaderPoint 1) -ne $a0 -or $prefs.GroupOrder[0] -ne 1){throw 'Drop failed'}
        $pane.Update($empty,$false);$pane.UpdateLayout()
        if((Get-HeaderPoint 0) -ne $a1){throw 'Order lost on selection change'}
        $pane.Update($snap,$true);$pane.UpdateLayout()
        $pane.ShowSettings();$pane.UpdateLayout()
        $settings=$pane.GetType().GetField('settings',$fields).GetValue($pane)
        $restore=$settings.Children|Where-Object {$_.Content -eq '恢复默认分组顺序'}
        $restore.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent))
        $pane.ShowTools();$pane.UpdateLayout()
        if((Get-GroupLayout) -ne $original){throw 'Default order not restored'}
        Write-Host 'PASS header click, canceled drag, swap and reset'
    }
    # Cover a narrow pane, the default two columns, and horizontal docking.
    $defaultWidth=$asm.GetType('PowerfulPoint.GroupPanel').GetField('InitialPaneWidth',[Reflection.BindingFlags]'Static,NonPublic').GetRawConstantValue()
    foreach($w in 220,$defaultWidth,1100){
        $h=if($w -gt 400){320}else{1300}
        $pane.SetDock($w -gt 400)
        1..3 | ForEach-Object {
            $pane.Measure([Windows.Size]::new($w,$h))
            $pane.Arrange([Windows.Rect]::new(0,0,$w,$h))
            $pane.UpdateLayout()
        }
        $expected=Get-GroupLayout
        foreach($selection in $empty,$single,$snap){
            $pane.Update($selection,$selection -eq $snap)
            $pane.UpdateLayout()
            if($orderBar.Visibility -ne 'Visible' -or $orderBar.IsEnabled -ne ($selection -eq $snap)){throw 'Order bar state'}
            if((Get-GroupLayout) -ne $expected){throw "Selection changed group layout at $w DIP"}
        }
        Write-Host "PASS $w DIP, stable layout across empty, single and multiple selections"
        $inputs=$pane.GetType().GetField('inputs',$fields).GetValue($pane)
        if(!$inputs[0].IsEnabled -or $inputs[0].Text -ne '—'){throw 'Mixed margins'}
        if(($w -eq 220) -ne ($groups[0].ActualWidth -eq $groups[10].ActualWidth)){throw 'Column count'}
        if($w -eq $defaultWidth) {
            Assert-Columns
            foreach($g in $groups){
                $before=Get-Position $g
                $g.Child.IsExpanded=$false
                $pane.UpdateLayout()
                if((Get-Position $g) -ne $before -or $g.ActualHeight -gt 32){throw "Header moved or did not collapse at $before"}
                Assert-Columns
                if($g -eq $groups[0]){
                    if((Get-Position $groups[2]).Y -ge (Get-Position $groups[1]).Y+$groups[1].ActualHeight){throw 'Left group did not move up'}
                }
                $g.Child.IsExpanded=$true
                $pane.UpdateLayout()
                if((Get-GroupLayout) -ne $expected){throw "Layout not restored after expanding group at $before"}
            }
            Write-Host 'PASS independent group collapse and restore'
            Test-GroupGestures
            $calls=New-Object 'System.Collections.Generic.List[string]'
            $pane.Execute={param($key,$id,$value) $calls.Add($id)}
            $rows=$pane.GetType().GetField('rows',$fields).GetValue($pane)
            $steps=$rows[1].Children[1].Child.Children[0].Children
            foreach($btn in $steps[0],$steps[1],$tools['resetFit'],$tools['clear'],$tools['reset']){
                $btn.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent))
            }
            if(($calls -join ',') -ne 'm1,m1,resetFit,clear,reset'){throw "Editor action mismatch $calls"}
            $pane.Execute=$null
            Write-Host 'PASS margin steppers and text header actions'
        }
        $pane.ShowSettings()
        $pane.UpdateLayout()
        if($orderBar.Visibility -ne 'Collapsed'){throw 'Order bar in settings'}
        $pane.ShowTools()
        $pane.UpdateLayout()
        if((Get-GroupLayout) -ne $expected){throw "Settings changed layout at $w DIP"}
    }
    # Route real WPF item events through the dropdown in an isolated, hidden host.
    $config=[Windows.Interop.HwndSourceParameters]::new('PowerfulPoint.PaneTests',330,900)
    $config.WindowStyle=[int]::MinValue
    $hostSource=[Windows.Interop.HwndSource]::new($config)
    try{
        $pane.SetDock($false)
        $pane.Update($snap,$false)
        $hostSource.RootVisual=$pane
        function Invoke-PaneLayout {
            $pane.UpdateLayout()
            $pane.Dispatcher.Invoke([Action]{},[Windows.Threading.DispatcherPriority]::ApplicationIdle)
        }
        Invoke-PaneLayout
        $events=New-Object 'System.Collections.Generic.List[int]'
        $callback=$pane.GetType().GetField('PreviewObject').FieldType
        $pane.PreviewObject=[Management.Automation.LanguagePrimitives]::ConvertTo([scriptblock]{
            param($selection,$index)
            if($index -lt 0){$events.Add(-1)}else{$events.Add($selection.Items[$index].Id)}
        },$callback)
        function Invoke-ItemEvent($index,$type) {
            $row=$order.ItemContainerGenerator.ContainerFromIndex($index)
            $eventArgs=[Windows.Input.MouseEventArgs]::new([Windows.Input.Mouse]::PrimaryDevice,0)
            $eventArgs.RoutedEvent=$type
            $row.RaiseEvent($eventArgs)
        }
        $order.IsDropDownOpen=$true
        Invoke-PaneLayout
        Invoke-ItemEvent 1 ([Windows.Input.Mouse]::MouseEnterEvent)
        Invoke-ItemEvent 1 ([Windows.Input.Mouse]::MouseLeaveEvent)
        Invoke-ItemEvent 0 ([Windows.Input.Mouse]::MouseEnterEvent)
        $order.IsDropDownOpen=$false
        Invoke-PaneLayout
        if(($events -join ',') -ne '2,-1,1,-1' -or $order.SelectedIndex -ne 0){throw "Preview events $events"}
        $order.IsDropDownOpen=$true
        Invoke-PaneLayout
        Invoke-ItemEvent 1 ([Windows.Input.Mouse]::MouseEnterEvent)
        $pane.Update($single,$false)
        if($order.IsDropDownOpen -or ($events -join ',') -ne '2,-1,1,-1,2,-1'){throw "Stale preview $events"}
        Write-Host 'PASS order item hover, leave, close, selection change and preserved index'

        $a.CanFill=$true
        $a.FillColor=0x245381
        $pane.Update($single,$false)
        if(!$tools['fillColor'].IsEnabled -or $tools['lineColor'].IsEnabled){throw 'Style capability check'}
        if(!$tools['copyStyle'].IsEnabled -or $tools['pasteStyle'].IsEnabled -or !$tools['styleLibrary'].IsEnabled){
            throw 'Expected single source and empty style clipboard'
        }
        $pane.Update($snap,$false)
        if($tools['copyStyle'].IsEnabled -or !$tools['styleLibrary'].IsEnabled){throw 'Multi-selection style controls'}
        if($tools['fillColor'].IsEnabled){throw 'Incompatible mixed selection'}
        $commits=New-Object 'System.Collections.Generic.List[string]'
        $bookPath=Join-Path $PSScriptRoot ('bin\palette-'+[guid]::NewGuid().ToString('N')+'.json')
        function New-PaletteLibrary { [Activator]::CreateInstance($asm.GetType('PowerfulPoint.PaletteLibrary'),[object[]]@($bookPath.ToString())) }
        $book=New-PaletteLibrary
        $palette=[Activator]::CreateInstance($asm.GetType('PowerfulPoint.ColorWindow'),[object[]]@(
            $pane.Resources,'fillColor',[Action[string,int]]{param($key,$rgb) $commits.Add("$key/$rgb")},$book))
        try{
            function Get-PaletteField($name){$palette.GetType().GetField($name,$fields).GetValue($palette)}
            $palette.Follow($single)
            $hex=Get-PaletteField hex
            $apply=Get-PaletteField applyButton
            if($hex.Text -ne '#245381'){throw 'Initial shape color'}
            $hex.Text='#8C'
            $palette.Follow($single)
            if($apply.IsEnabled -or $hex.Text -ne '#8C'){throw 'Partial input lost on refresh'}
            $hex.Text='FF8800'
            $channels=Get-PaletteField channels
            $channels[1].Value=0
            if($hex.Text -ne '#FF0000' -or $commits.Count){throw 'RGB preview'}
            (Get-PaletteField hslButton).RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
            $channels[0].Value=120
            if($hex.Text -ne '#00FF00' -or $commits.Count){throw 'HSL preview'}
            $apply.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
            if(($commits -join ',') -ne 'single/65280'){throw 'Color commit'}

            function Invoke-PaletteButton($button){
                $button.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
            }
            Invoke-PaletteButton (Get-PaletteField oklchButton)
            $numeric=Get-PaletteField numbers
            if($hex.Text -ne '#00FF00' -or $numeric[1].Text -ne '0.295'){throw 'OKLCH display'}
            $numeric[0].Text='65.0'
            $numeric[1].Text='0.401'
            if($apply.IsEnabled){throw 'Invalid OKLCH accepted'}
            $numeric[1].Text='0,400'
            $numeric[2].Text='150'
            if(!$apply.IsEnabled -or (Get-PaletteField status).Text -notmatch 'sRGB'){throw 'Missing gamut warning'}
            $channels[1].Value=0.155
            $preview=$hex.Text
            if($numeric[1].Text -ne '0.155' -or !$apply.IsEnabled){throw 'OKLCH decimal slider'}
            Invoke-PaletteButton (Get-PaletteField rgbButton)
            Invoke-PaletteButton (Get-PaletteField hslButton)
            if($hex.Text -ne $preview -or $commits.Count -ne 1){throw 'Mode switch changed color'}
            $hex.Text='#00FF00'
            Write-Host 'PASS OKLCH channels, decimal values, gamut warning and preview'
            $colors=$book.Active.Colors -join ','
            if($book.Active.Seed -ne 65280){throw 'HSL did not update the palette'}
            $tones=Get-PaletteField tones
            Invoke-PaletteButton $tones[3]
            $palette.Follow($snap)
            if($book.Active.Seed -ne 65280 -or $commits.Count -ne 2){throw 'Palette changed after picking a tone'}
            $tabs=Get-PaletteField paletteTabs
            $name=Get-PaletteField paletteName
            $confirm=Get-PaletteField confirmPalette
            Invoke-PaletteButton (Get-PaletteField savePalette)
            $name.Text=' 春日 '
            Invoke-PaletteButton $confirm
            $reopened=New-PaletteLibrary
            $saved=$reopened.Read()[0]
            if($saved.Name -ne '春日' -or ($saved.Colors -join ',') -ne $colors){throw 'Saved colors changed'}
            $hex.Text='#3455DD'
            Invoke-PaletteButton (Get-PaletteField savePalette)
            $name.Text='春日'
            Invoke-PaletteButton $confirm
            if(!(Get-PaletteField paletteError).Text -or $book.Read()[0].Seed -ne 65280){throw 'Duplicate overwrote palette'}
            $name.Text='海风'
            Invoke-PaletteButton $confirm
            if($reopened.Read().Count -ne 2){throw 'Saved list did not refresh'}
            Invoke-PaletteButton $tabs[2]
            $list=Get-PaletteField savedList
            Invoke-PaletteButton $list.Children[1].Children[1]
            if($book.Active.Name -ne '春日' -or $hex.Text -ne '#00FF00' -or $commits.Count -ne 2){throw 'Palette recall'}
            Invoke-PaletteButton $tabs[2]
            Invoke-PaletteButton $list.Children[1].Children[0]
            if($book.Read().Count -ne 2){throw 'Missing deletion confirmation'}
            Invoke-PaletteButton $confirm
            if($book.Read().Count -ne 1 -or $book.Read()[0].Name -ne '海风'){throw 'Delete palette'}
            [IO.File]::WriteAllText($bookPath,'invalid json')
            $failed=$false
            try{$book.Save('new',$saved)}catch{$failed=$true}
            if(!$failed -or [IO.File]::ReadAllText($bookPath) -ne 'invalid json'){throw 'Corrupt palette file overwritten'}
            Write-Host 'PASS palette generation, stable seed, save, recall, duplicate, delete and corrupt file'
            $palette.Follow($empty)
            if($apply.IsEnabled){throw 'Stale color target'}
            foreach($color in 0x245381,0x3F7951){
                $a.FillColor=$color
                $palette.Follow($single)
                Invoke-PaletteButton $apply
            }
            $history=Get-PaletteField history
            $n=$commits.Count
            $previous=$hex.Text
            if($history.Children[1].Tag -ne 0x245381){throw 'Recent colors not populated'}
            $argsRight=[Windows.Input.MouseButtonEventArgs]::new([Windows.Input.Mouse]::PrimaryDevice,0,[Windows.Input.MouseButton]::Right)
            $argsRight.RoutedEvent=[Windows.UIElement]::MouseRightButtonUpEvent
            $history.Children[0].RaiseEvent($argsRight)
            if($history.Children[0].Tag -ne 0x245381 -or $history.Children[1].Tag -or
                $history.Children.Count -ne 12 -or $hex.Text -ne $previous -or $commits.Count -ne $n){
                throw 'Removing one recent color should not apply a color or clear the others'
            }
            Write-Host 'PASS remove one recent color without applying a style'
            Write-Host 'PASS color preview, input, commit and selection changes'
        }finally{
            $palette.Close()
            if(Test-Path -LiteralPath $bookPath){Remove-Item -LiteralPath $bookPath}
        }
    }finally{
        $order.IsDropDownOpen=$false
        $hostSource.Dispose()
    }
} catch {Write-Host $_.Exception.ToString() $_.ScriptStackTrace;exit 1}
finally{if($pane){$pane.Dispose()}}
