# Native PowerPoint fixture. Requires a desktop PowerPoint session, no macros.
param([string]$Path=(Join-Path $PSScriptRoot '..\artifacts\PowerfulPoint-快速测试.pptx'))
$ErrorActionPreference='Stop'
$Path=[IO.Path]::GetFullPath($Path)
if(Test-Path -LiteralPath $Path){throw "Choose a new -Path to keep your test edits: $Path"}
[void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($Path))
$png=Join-Path ([IO.Path]::GetTempPath()) ("PowerfulPoint-"+[guid]::NewGuid().ToString('N')+".png")
$wasOpen=Get-Process POWERPNT -ErrorAction SilentlyContinue
$app=New-Object -ComObject PowerPoint.Application
$doc=$app.Presentations.Add(0)
$navy='172E4C';$muted='465E74';$red='E85432';$blue='236FC5';$green='088776'
function Convert-OfficeColor([string]$Hex) {
    [Convert]::ToInt32(($Hex.Substring(4,2)+$Hex.Substring(2,2)+$Hex.Substring(0,2)),16)
}
function Add-Text($Name,$Text,$X,$Y,$Width,$Height,$Size,$Color,[bool]$Locked=$true,[bool]$Bold=$false) {
    $shape=$slide.Shapes.AddTextbox(1,$X,$Y,$Width,$Height)
    $shape.Name=$Name
    $frame=$shape.TextFrame2
    $frame.AutoSize=0;$frame.WordWrap=0
    $frame.MarginTop=0;$frame.MarginBottom=0;$frame.MarginLeft=0;$frame.MarginRight=0
    $range=$frame.TextRange
    $range.Text=$Text
    $range.Font.Name='Microsoft YaHei';$range.Font.NameFarEast='微软雅黑'
    $range.Font.Size=$Size;$range.Font.Bold=if($Bold){-1}else{0}
    $range.Font.Fill.ForeColor.RGB=Convert-OfficeColor $Color
    if($Locked){
        if($frame.TextRange.BoundWidth -gt ($Width+1)){throw "Instruction too long: $Name"}
        try{$shape.Locked=-1}catch [System.Runtime.InteropServices.COMException]{}
    }
    return $shape
}
function New-Page($Title,$Step,$Result) {
    $n=$doc.Slides.Count+1
    $script:slide=$doc.Slides.Add($n,12)
    $slide.Name=$Title
    $slide.FollowMasterBackground=0
    $slide.Background.Fill.Solid()
    $slide.Background.Fill.ForeColor.RGB=Convert-OfficeColor 'F7F9FC'
    $null=Add-Text '说明 · 页码' ('POWERFULPOINT     /     {0:00}' -f $n) 48 26 850 24 12 $red $true $true
    $null=Add-Text '说明 · 标题' $Title 46 51 868 55 32 $navy $true $true
    $null=Add-Text '说明 · 操作' $Step 48 112 870 45 17 $muted
    $null=Add-Text '说明 · 预期' $Result 48 464 870 50 16 $navy $true $true
}
function Add-Target($Name,$Color,$X,$Y,$Width,$Height,$Type=1) {
    $shape=$slide.Shapes.AddShape($Type,$X,$Y,$Width,$Height)
    $shape.Name=$Name;$shape.Fill.Solid();$shape.Fill.ForeColor.RGB=Convert-OfficeColor $Color
    $shape.Line.Visible=0;$shape.Shadow.Visible=0
    return $shape
}
try {
    $doc.PageSetup.SlideWidth=960;$doc.PageSetup.SlideHeight=540
    foreach($x in 240,720){$null=$doc.Guides.Add(2,$x)}
    foreach($y in 170,400){$null=$doc.Guides.Add(1,$y)}
    New-Page '设计工具快速测试' '若侧栏未显示，点击「PowerfulPoint → 设计工具」。展开「对齐」，选中橙色圆形。' '试试「水平居中」。圆心应移到页面中线，按 Ctrl+Z 可以还原。'
    $null=Add-Target '快速测试 · 单选圆形' $red 128 226 130 130 9
    $null=Add-Text '说明 · 索引一' '第 2–5 页     对齐、大小、吸附与参考线' 536 204 394 34 16 $navy
    $null=Add-Text '说明 · 索引二' '第 6–8 页     图层与矢量操作' 536 250 394 34 16 $navy
    $null=Add-Text '说明 · 索引三' '第 9–11 页   文字、边距与图片旋转' 536 296 394 34 16 $navy
    $null=Add-Text '说明 · 索引四' '第 12–14 页  跨页原位粘贴' 536 342 394 34 16 $navy
    $null=Add-Text '说明 · 索引五' '第 15 页       线段对齐' 536 388 394 34 16 $navy

    New-Page '对齐与水平分布' '按住 Shift 依次选中三个矩形，参照选「选中对象」，点击「水平分布」。' '两个间隙应同为 150 pt。撤销后再试「顶对齐」，三个矩形的顶边应齐平。'
    $null=Add-Target 'A · 宽 90' $red 120 200 90 86
    $null=Add-Target 'B · 宽 120' $blue 350 275 120 100
    $null=Add-Target 'C · 宽 150' $green 630 220 150 124

    New-Page '等宽、延伸与互换' '先选橙色，再按 Shift 选蓝色，点击「等宽」。每试一项先撤销，再试向左延伸或互换。' '等宽后蓝框宽 220 pt。互换时左键交换位置和大小，右键只交换位置。'
    $null=Add-Target 'A · 基准' $red 132 196 220 102
    $null=Add-Target 'B · 目标' $blue 592 234 118 150

    New-Page '按顺序连续吸附' '按橙、蓝、绿的顺序多选，点击「贴到右侧」。再改首项，或用上下箭头调整顺序。' '橙色不动，蓝色紧贴橙色右边，绿色紧贴蓝色右边。三个对象的高度和纵坐标不变。'
    $null=Add-Target 'A · 橙色' $red 130 224 150 112
    $null=Add-Target 'B · 蓝色' $blue 415 256 114 110
    $null=Add-Target 'C · 绿色' $green 670 184 96 132

    New-Page '填满参考线区域' '在「视图」中打开参考线。选中蓝框，先试区域居中，撤销后再点「填满区域」。' '填满后左上角为 (240, 170) pt，宽 480 pt、高 230 pt。四条参考线保持原位。'
    $null=Add-Target '参考线 · 测试框' $blue 306 224 150 92

    New-Page '组合、图层与隐藏' '选橙色矩形并置顶，再隐藏。清空选区后点「显示全部」。也可以多选三个形状试组合与解组。' '显示全部后，橙色矩形和原先隐藏的星形都会出现。其他页面不受影响。'
    $null=Add-Target '底层 · 矩形' $red 236 197 224 149
    $null=Add-Target '中层 · 圆形' $blue 381 225 162 162 9
    $null=Add-Target '顶层 · 三角形' $green 462 185 182 151 7
    $star=Add-Target '预先隐藏 · 星形' 'E9AA27' 738 240 104 104 92
    $star.Visible=0

    New-Page '布尔运算与复合路径' '左侧先选橙色，再选蓝色，试剪除、相交或联合。右侧两个圆先做布尔组合，再取消复合路径。' '剪除保留橙框未重叠的部分。右侧圆环拆开后，内外轮廓可以分别选中。'
    $null=Add-Target 'A · 被剪除' $red 118 201 186 151
    $null=Add-Target 'B · 剪除工具' $blue 228 253 187 134
    $null=Add-Target '外圆' $green 613 184 205 205 9
    $null=Add-Target '内圆' 'AFDFD2' 662 233 107 107 9

    New-Page '文字轮廓、自由形状与越界裁剪' '分别选中文字外框、蓝色箭头和右侧越界圆形，依次试文字矢量化、转自由形状和裁至幻灯片范围。' '文字轮廓保留内孔，箭头能编辑顶点，圆形超出右侧页面的部分被裁去。'
    $null=Add-Text '文字矢量化 · 回O' '回O' 107 211 238 144 86 $red $false $true
    $null=Add-Target '自由形状 · 箭头' $blue 414 225 207 110 33
    $null=Add-Target '越界裁剪 · 右侧' $green 824 180 210 210 9

    New-Page '按字与按段拆合' '选中左侧文字外框，按字拆分后合并文字。右侧按段拆分，再合并段落。' '左侧应拆成 5 个对象，空格和表情各占一项。右侧应拆成 2 段，第一段保留软换行。'
    $null=Add-Text '按字拆分 · 含空格' '设计 A😊' 102 241 350 102 52 $blue $false
    $null=Add-Text '按段拆分 · 含软换行' ("第一段的首行"+[char]11+"这一行仍属第一段"+[char]13+"第二段从这里开始") 505 200 387 199 28 $navy $false

    New-Page '文字适配与混合边距' '多选两个文本框，左边距应显示「—」。单位选 cm，输入 0.20 并回车。再单选试换行和三种适配。' '两框左边距都变成约 5.67 pt。再对比「清空」和「重置」，检查其余边距。'
    $left=Add-Text 'A · 左边距为零' '左边距为零。尝试改变这个文本框的自动换行和适配方式。' 82 214 358 125 21 $navy $false
    $right=Add-Text 'B · 左边距 28 pt' '左边距原为 28 pt。试试在编辑文字时修改边距。' 517 214 358 125 21 $navy $false
    foreach($t in $left,$right){
        $t.TextFrame2.WordWrap=-1;$t.TextFrame2.MarginTop=10;$t.TextFrame2.MarginRight=14
        $t.Fill.Solid();$t.Fill.ForeColor.RGB=Convert-OfficeColor 'DFEBF9';$t.Fill.Visible=-1
        $t.Line.Visible=-1;$t.Line.ForeColor.RGB=Convert-OfficeColor '93B6DF'
    }
    $right.TextFrame2.MarginLeft=28

    New-Page '图片旋转、翻转与混选' '选左侧图片，连续顺时针旋转四次，再水平翻转两次。按 Shift 加选右侧文本框。' '图片应恢复方向和中心。图片与文本框混选时，不应允许批量写入边距。'
    $tmp=Add-Target '用于导出图片' $red 133 228 245 120 33
    $tmp.Export($png,2,490,240);$tmp.Delete()
    $picture=$slide.Shapes.AddPicture($png,0,-1,133,228,245,120);$picture.Name='PNG 图片 · 已锁定比例';$picture.LockAspectRatio=-1
    $null=Add-Text '混选 · 可编辑文本框' '我是可编辑文本' 521 252 339 82 31 $blue $false $true

    New-Page '原位复制' '依次选择橙色和蓝色图形，点击「原位复制」。在左侧缩略图中同时选中第 13、14 页，再原位粘贴。' '两张目标页应各增加两个对象。此测试会替换系统剪贴板内容。'
    $null=Add-Target '复制源 · A' $red 178 205 168 96
    $null=Add-Target '复制源 · B' $blue 577 244 142 142 9
    foreach($n in 13,14) {
        New-Page "原位粘贴目标页 $n" '中央区域初始为空。请在第 12 页复制两个图形，再同时粘贴到这两张目标页。' '橙色矩形左上角应为 (178, 205) pt，蓝色圆形左上角应为 (577, 244) pt。'
    }
    New-Page '线段对齐' '多选两条橙色箭头，点击「左端」。撤销后试「右端」。再选两条蓝色箭头，试「上端」和「下端」。' '按钮图标中的圆点表示固定端。橙色箭头变水平，蓝色箭头变垂直，箭头朝向保持不变。'
    $null=Add-Text '说明 · 水平' '水平    固定左端或右端' 105 180 360 30 17 $navy $true $true
    $null=Add-Text '说明 · 垂直' '垂直    固定上端或下端' 569 180 340 30 17 $navy $true $true
    function Add-TestArrow($Name,$Color,$X1,$Y1,$X2,$Y2) {
        $arrow=$slide.Shapes.AddLine($X1,$Y1,$X2,$Y2)
        $arrow.Name=$Name
        $arrow.Line.ForeColor.RGB=Convert-OfficeColor $Color
        $arrow.Line.Weight=4
        $arrow.Line.EndArrowheadStyle=2
    }
    Add-TestArrow '水平 · 向右' $red 105 252 414 272
    Add-TestArrow '水平 · 向左' $red 414 350 105 374
    Add-TestArrow '垂直 · 向下' $blue 604 236 618 400
    Add-TestArrow '垂直 · 向上' $blue 777 400 795 236
    $doc.SaveAs($Path,24)
    Write-Host "Created $Path"
} finally {
    if(Test-Path -LiteralPath $png){Remove-Item -LiteralPath $png -ErrorAction SilentlyContinue}
    if($doc){$doc.Saved=-1;$doc.Close()}
    if(!$wasOpen -and $app.Presentations.Count -eq 0 -and $app.ProtectedViewWindows.Count -eq 0){$app.Quit()}
}
