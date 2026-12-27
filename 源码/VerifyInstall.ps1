param([string]$PreviousPackage,[switch]$UpgradeInPlace,[switch]$VerifyInstalled,[string]$FixturePath,[switch]$OpenHomepage,[switch]$UpdatesOnly,[switch]$AboutOnly)
$ErrorActionPreference='Stop'
$project=Split-Path $PSScriptRoot
if($UpdatesOnly -and $AboutOnly){throw 'Choose one ribbon check.'}
if($UpdatesOnly -or $AboutOnly){$VerifyInstalled=$true}
else{
    if(!$FixturePath){$FixturePath=Join-Path $project '发布\培训记录练习.xlsx'}
    $FixturePath=(Resolve-Path -LiteralPath $FixturePath -ErrorAction Stop).Path
}
$setup=Join-Path $project '发布\查哥工具箱安装程序.exe'
$resultDir=Join-Path $project '构建'
$addinKey='HKCU:\Software\Microsoft\Office\Excel\Addins\Chage.ExcelToolbox'
$installedDll=Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'ChageExcelToolbox\ChageToolbox.dll'
if (($UpgradeInPlace -or $VerifyInstalled) -and $PreviousPackage){throw 'Choose only one upgrade mode.'}
if (!$UpgradeInPlace -and !$VerifyInstalled -and ((Test-Path $addinKey) -or (Test-Path $installedDll))){throw 'Existing installation detected; leaving it untouched.'}
if(!$VerifyInstalled -and (Get-Process Excel -ErrorAction SilentlyContinue)){throw 'Excel is running; leaving it untouched.'}
Add-Type -AssemblyName UIAutomationClient,UIAutomationTypes,System.Windows.Forms,System.Drawing
$auto=[Windows.Automation.AutomationElement]
function Named($el,$name) {
    $condition=New-Object Windows.Automation.PropertyCondition($auto::NameProperty,$name)
    $el.FindFirst([Windows.Automation.TreeScope]::Descendants,$condition)
}
function WaitNamed($root,$name,$seconds=12) {
    $until=[DateTime]::Now.AddSeconds($seconds)
    do {$el=Named $root $name;if($el){return $el};Start-Sleep -Milliseconds 250}while([DateTime]::Now -lt $until)
    $names=$root.FindAll([Windows.Automation.TreeScope]::Descendants,[Windows.Automation.Condition]::TrueCondition) | ForEach-Object {$_.Current.Name} | Select-Object -First 18
    throw ("UI control missing: "+$name+"; found "+($names -join " / "))
}
Add-Type 'using System; using System.Runtime.InteropServices; public static class UiButton { [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr hwnd, uint msg, IntPtr wp, IntPtr lp); [DllImport("user32.dll")] public static extern IntPtr GetDlgItem(IntPtr dialog, int id); }'
function Press($button){
    if($button.Current.NativeWindowHandle){
        [void][UiButton]::PostMessage([IntPtr]$button.Current.NativeWindowHandle,0xF5,[IntPtr]::Zero,[IntPtr]::Zero)
    }else{$button.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke()}
}
function RunSetup {
    $process=Start-Process -FilePath $setup -PassThru
    try {
        $until=[DateTime]::Now.AddSeconds(15)
        do{Start-Sleep -Milliseconds 250;$process.Refresh()}while(($process.MainWindowHandle -eq [IntPtr]::Zero) -and [DateTime]::Now -lt $until)
        $form=$auto::FromHandle($process.MainWindowHandle)
        $button=WaitNamed $form '安装'
        Press $button
        $done=WaitNamed $form '完成' 45
        Press $done
        if(!$process.WaitForExit(5000)){throw 'Setup window did not finish.'}
    } finally {if(!$process.HasExited){[void]$process.CloseMainWindow()}}
}
Add-Type @"
using System;
using System.Drawing;
using System.Runtime.InteropServices;
public static class RibbonMouse {
    [StructLayout(LayoutKind.Sequential)] public struct Point { public int x,y; }
    [DllImport("user32.dll")] static extern IntPtr ChildWindowFromPointEx(IntPtr parent,Point point,uint flags);
    [DllImport("user32.dll")] static extern bool ScreenToClient(IntPtr hwnd,ref Point p);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr hwnd,out uint pid);
    [DllImport("user32.dll")] static extern bool PostMessage(IntPtr hwnd,uint msg,IntPtr w,IntPtr l);
    [StructLayout(LayoutKind.Sequential)] struct NativeRect { public int Left,Top,Right,Bottom; }
    [DllImport("user32.dll",CharSet=CharSet.Unicode)] static extern IntPtr FindWindow(string className,string title);
    [DllImport("user32.dll")] static extern bool GetClientRect(IntPtr hwnd,out NativeRect rect);
    [DllImport("user32.dll")] static extern bool PrintWindow(IntPtr hwnd,IntPtr dc,uint flags);

    // Capture the Excel client itself, even if another window overlaps the desktop.
    static Bitmap CaptureClient(IntPtr hwnd){
        NativeRect rect;
        if(!GetClientRect(hwnd,out rect))throw new InvalidOperationException("Window client unavailable");
        var image=new Bitmap(rect.Right,rect.Bottom);
        try{
            using(var g=Graphics.FromImage(image)){
                var dc=g.GetHdc();
                try{if(!PrintWindow(hwnd,dc,3))throw new InvalidOperationException("Window capture failed");}
                finally{g.ReleaseHdc(dc);}
            }
            return image;
        }catch{image.Dispose();throw;}
    }
    public static void SaveRibbon(IntPtr hwnd,int x,int y,int width,int height,string file){
        Point pos=new Point{x=x,y=y};
        ScreenToClient(hwnd,ref pos);
        using(var window=CaptureClient(hwnd))
        using(var crop=window.Clone(new Rectangle(pos.x,pos.y,width,height),window.PixelFormat))
            crop.Save(file,System.Drawing.Imaging.ImageFormat.Png);
    }
    static Bitmap Thumbnail(Image image,int width,int height){
        var result=new Bitmap(width,height);
        using(var g=Graphics.FromImage(result)){
            g.InterpolationMode=System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
            g.DrawImage(image,new Rectangle(0,0,width,height));
        }
        return result;
    }
    public static void CheckCard(string title,int expectedPid,string file){
        IntPtr hwnd=FindWindow(null,title);
        uint pid;
        GetWindowThreadProcessId(hwnd,out pid);
        if(hwnd==IntPtr.Zero || pid!=expectedPid)
            throw new InvalidOperationException("Expected QR dialog was not found: "+title);
        try {
            using(var source=new Bitmap(file))
            using(var actual=CaptureClient(hwnd)){
                if(Math.Abs((double)source.Width/source.Height-(double)actual.Width/actual.Height)>0.01)
                    throw new InvalidOperationException("QR image aspect ratio changed: "+title);
                // Compare averaged pixels so a one-pixel rounding difference at a QR edge is harmless.
                int h=96*source.Height/source.Width;
                using(var expected=Thumbnail(source,96,h))
                using(var observed=Thumbnail(actual,96,h)){
                    int matched=0,total=0;
                    for(int y=1;y<h-1;y++)for(int x=1;x<95;x++){
                        var reference=expected.GetPixel(x,y);
                        if(Math.Min(reference.R,Math.Min(reference.G,reference.B))>200)continue;
                        var pixel=observed.GetPixel(x,y);
                        if(Math.Abs(pixel.R-reference.R)+Math.Abs(pixel.G-reference.G)+Math.Abs(pixel.B-reference.B)<90)matched++;
                        total++;
                    }
                    if(total<100 || matched<0.90*total)
                        throw new InvalidOperationException("QR image mismatch: "+title+" ("+matched+"/"+total+")");
                }
            }
        } finally {PostMessage(hwnd,0x10,IntPtr.Zero,IntPtr.Zero);}
    }
    public static void Click(int x,int y,int expectedPid,IntPtr root){
        IntPtr hwnd=root;Point point;uint pid;
        while(true){
            point=new Point{x=x,y=y};ScreenToClient(hwnd,ref point);
            IntPtr child=ChildWindowFromPointEx(hwnd,point,7);
            if(child==IntPtr.Zero || child==hwnd)break;
            hwnd=child;
        }
        GetWindowThreadProcessId(hwnd,out pid);
        if(pid!=expectedPid)throw new InvalidOperationException("Excel button is covered.");
        IntPtr p=(IntPtr)((point.y<<16)|(point.x&65535));
        PostMessage(hwnd,0x200,IntPtr.Zero,p);PostMessage(hwnd,0x201,(IntPtr)1,p);PostMessage(hwnd,0x202,IntPtr.Zero,p);
    }
}
"@ -ReferencedAssemblies System.Drawing
function Get-AboutEntry($root){
    $group=WaitNamed $root '交流'
    $condition=[Windows.Automation.PropertyCondition]::new($auto::ControlTypeProperty,[Windows.Automation.ControlType]::MenuItem)
    $items=$group.FindAll([Windows.Automation.TreeScope]::Descendants,$condition)
    if($items.Count -ne 1 -or $items[0].Current.Name.Trim() -ne '关于查哥'){throw 'Expected one About menu in 交流.'}
    return $items[0]
}
function Find-AboutPopup($root){
    # Excel 有时把浮层挂在菜单按钮下，有时作为独立窗口公开。
    $condition=[Windows.Automation.AndCondition]::new(
        [Windows.Automation.PropertyCondition]::new($auto::ProcessIdProperty,$root.Current.ProcessId),
        [Windows.Automation.PropertyCondition]::new($auto::ClassNameProperty,'NetUIToolWindow'))
    $popup=$root.FindFirst([Windows.Automation.TreeScope]::Descendants,$condition)
    if(!$popup){$popup=$auto::RootElement.FindFirst([Windows.Automation.TreeScope]::Children,$condition)}
    if($popup -and $popup.Current.Name.Trim() -eq '关于查哥'){return $popup}
}
function Open-AboutMenu($root){
    $entry=Get-AboutEntry $root
    $entry.GetCurrentPattern([Windows.Automation.ExpandCollapsePattern]::Pattern).Expand()
    $until=[DateTime]::Now.AddSeconds(5)
    do{
        $popup=Find-AboutPopup $root
        if($popup){return $popup}
        Start-Sleep -Milliseconds 100
    }while([DateTime]::Now -lt $until)
    throw 'About menu did not open.'
}
function CheckButton($root,$name,[switch]$About){
    $surface=if($About){Open-AboutMenu $root}else{$root}
    $b=WaitNamed $surface $name
    $r=$b.Current.BoundingRectangle
    $y=if($About){$r.Top+$r.Height/2}else{$r.Top+16}
    [RibbonMouse]::Click([int]($r.Left+$r.Width/2),[int]$y,$root.Current.ProcessId,[IntPtr]$surface.Current.NativeWindowHandle)
    if($name -eq '查哥主页'){return}
    if($name -in @('多簿合为多表','多簿合为一表')){
        foreach($buttonId in @(2,1)){
            $notice=WaitNamed $auto::RootElement '跨工作簿合并提醒'
            if($notice.Current.ProcessId -ne $root.Current.ProcessId){throw 'Unexpected reminder owner'}
            $contents=($notice.FindAll([Windows.Automation.TreeScope]::Descendants,[Windows.Automation.Condition]::TrueCondition) | ForEach-Object {$_.Current.Name}) -join ' '
            if($contents -notlike '*保存并关闭*新建一个空白工作簿*继续选择文件*'){throw 'Incomplete reminder'}
            $button=[UiButton]::GetDlgItem([IntPtr]$notice.Current.NativeWindowHandle,$buttonId)
            if($button -eq [IntPtr]::Zero){throw 'Missing reminder button'}
            [void][UiButton]::PostMessage($button,0xF5,[IntPtr]::Zero,[IntPtr]::Zero)
            if($buttonId -eq 2){
                Start-Sleep -Milliseconds 450
                if(Named $auto::RootElement ($name+' · 查哥工具箱')){throw 'Cancel unexpectedly opened file selection'}
                [RibbonMouse]::Click([int]($r.Left+$r.Width/2),[int]($r.Top+16),$root.Current.ProcessId,[IntPtr]$root.Current.NativeWindowHandle)
            }
        }
        Write-Output ('OK reminder, cancellation and continuation for '+$name)
    }
    $dialog=WaitNamed $auto::RootElement ($name+' · 查哥工具箱') 12
    if($dialog.Current.ProcessId -ne $root.Current.ProcessId){throw 'Unexpected dialog owner'}
    if($name -in @('关注公众号','联系查哥','加入QQ群')){
        $files=@{'关注公众号'='official.png';'联系查哥'='contact.jpg';'加入QQ群'='group.jpg'}
        $cardFile=Join-Path (Join-Path $project '素材/关于查哥') $files[$name]
        [RibbonMouse]::CheckCard(($name+' · 查哥工具箱'),$root.Current.ProcessId,$cardFile)
    }elseif($name -eq '自愿捐赠'){
        try{
            $wechat=(WaitNamed $dialog '微信支付').Current.BoundingRectangle
            $alipay=(WaitNamed $dialog '支付宝').Current.BoundingRectangle
            $codes=@($dialog.FindAll([Windows.Automation.TreeScope]::Children,[Windows.Automation.Condition]::TrueCondition) |
                ForEach-Object {$_.Current.BoundingRectangle} |
                Where-Object {$_.Width -gt 0 -and $_.Width -eq $_.Height} | Sort-Object Left)
            if($codes.Count -ne 2 -or $codes[0].Left -ne $wechat.Left -or $codes[1].Left -ne $alipay.Left){
                throw 'Expected a QR image under each payment label.'
            }
        }finally{[void][UiButton]::PostMessage([IntPtr]$dialog.Current.NativeWindowHandle,0x10,[IntPtr]::Zero,[IntPtr]::Zero)}
    }else{
        $cancel=WaitNamed $dialog '取消';Press $cancel
    }
    Start-Sleep -Milliseconds 450
    Write-Output ('OK clicked '+$name+' and verified its dialog.')
}
function Test-AboutMenu($root){
    $entry=Get-AboutEntry $root
    $popup=Open-AboutMenu $root
    try{
        $condition=[Windows.Automation.PropertyCondition]::new($auto::ControlTypeProperty,[Windows.Automation.ControlType]::MenuItem)
        $names=$popup.FindAll([Windows.Automation.TreeScope]::Descendants,$condition) | ForEach-Object {$_.Current.Name}
        if(($names -join '|') -ne '关注公众号|联系查哥|加入QQ群|查哥主页|自愿捐赠'){throw "Unexpected About menu: $names"}
    }finally{$entry.GetCurrentPattern([Windows.Automation.ExpandCollapsePattern]::Pattern).Collapse()}
    foreach($label in @('关注公众号','联系查哥','加入QQ群','自愿捐赠')){CheckButton $root $label -About}
    if($OpenHomepage){
        CheckButton $root '查哥主页' -About
        Start-Sleep -Milliseconds 800
        Write-Output 'Clicked homepage; verify the URL in the default browser.'
    }
}
function CheckExcel($showRibbon){
    $app=New-Object -ComObject Excel.Application
    $book=$null
    try {
        $app.DisplayAlerts=$false
        if($UpdatesOnly){$book=$app.Workbooks.Add()}else{$book=$app.Workbooks.Open($FixturePath,0,$true)}
        $plugin=$app.COMAddIns.Item('Chage.ExcelToolbox')
        if(!$plugin.Connect){throw 'Excel listed but did not connect the add-in.'}
        Write-Output 'OK Excel COM add-in connected.'
        if($showRibbon){
            $app.Visible=$true
            $priorState=$app.WindowState
            $app.WindowState=-4137
            $collapsed=$app.CommandBars.GetPressedMso('MinimizeRibbon')
            if($collapsed){$app.CommandBars.ExecuteMso('MinimizeRibbon')}
            $root=$auto::FromHandle([IntPtr]$app.Hwnd)
            $tab=WaitNamed $root '查哥工具箱' 20
            try{$tab.GetCurrentPattern([Windows.Automation.SelectionItemPattern]::Pattern).Select()}
            catch{$tab.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke()}
            Start-Sleep -Milliseconds 450
            $anchor=if($UpdatesOnly){'检查更新'}elseif($AboutOnly){'交流'}else{'当前簿选表合并'}
            if(!(Named $root $anchor)){
                $rect=$tab.Current.BoundingRectangle
                [RibbonMouse]::Click([int]($rect.Left+$rect.Width/2),[int]($rect.Top+$rect.Height/2),$root.Current.ProcessId,[IntPtr]$root.Current.NativeWindowHandle)
            }
            if($UpdatesOnly){
                $version=([version](Get-Item $installedDll).VersionInfo.FileVersion).ToString(3)
                $null=WaitNamed $root ("版本 v"+$version)
                $button=WaitNamed $root '检查更新'
                $bounds=$button.Current.BoundingRectangle
                [RibbonMouse]::Click([int]($bounds.Left+$bounds.Width/2),[int]($bounds.Top+16),$root.Current.ProcessId,[IntPtr]$root.Current.NativeWindowHandle)
                $notice=WaitNamed $auto::RootElement '查哥工具箱 · 检查更新' 25
                if($notice.Current.ProcessId -ne $root.Current.ProcessId){throw 'Unexpected update dialog owner'}
                try{
                    $text=($notice.FindAll([Windows.Automation.TreeScope]::Descendants,[Windows.Automation.Condition]::TrueCondition) | ForEach-Object {$_.Current.Name}) -join ' '
                    if($text -notlike ("*当前版本 v"+$version+"*") -or ($text -notlike '*最新正式版 v*' -and $text -notlike '*发现新版 v*')){throw ("No online version result: "+$text)}
                    if(!(Named $notice '以后自动更新')){throw 'Missing automatic-update preference.'}
                    Write-Output ("OK installed Excel update dialog: "+$text)
                }finally{
                    $dismiss=Named $notice '稍后提醒'
                    if(!$dismiss){$dismiss=Named $notice '确定'}
                    if($dismiss){Press $dismiss}
                }
                return
            }
            if($AboutOnly){Test-AboutMenu $root;return}
            foreach($name in @('当前簿选表合并','多簿合为多表','多簿合为一表','按列拆成工作表','按列拆成工作簿','逐表另存工作簿','生成工作表目录','添加返回目录链接','提取文件名','按名称建工作簿','按名称建工作表','取消隐藏所有工作表','聚光灯','交流')){
                $b=WaitNamed $root $name
                Write-Output ("OK ribbon "+$b.Current.Name+" "+$b.Current.BoundingRectangle)
            }
            if(Named $root '解除工作表保护'){throw 'Retired worksheet protection button still visible.'}
            $first=Named $root '当前簿选表合并';$last=Get-AboutEntry $root
            $r1=$first.Current.BoundingRectangle;$r2=$last.Current.BoundingRectangle
            if($r1.Width -gt 0 -and $r2.Width -gt 0){
                [RibbonMouse]::SaveRibbon([IntPtr]$root.Current.NativeWindowHandle,[int]$r1.Left-4,[int]$r1.Top-4,
                    [int]($r2.Right-$r1.Left+8),[int]($r1.Height+8),(Join-Path $resultDir 'Excel功能区实测.png'))
            }
            foreach($label in @('当前簿选表合并','多簿合为多表','多簿合为一表','按列拆成工作表','按列拆成工作簿')) {CheckButton $root $label}
            Test-AboutMenu $root
        }
    }finally{
        if($showRibbon -and $collapsed){$app.CommandBars.ExecuteMso('MinimizeRibbon')}
        if($showRibbon -and $priorState){$app.WindowState=$priorState}
        if($book){$book.Close($false);[void][Runtime.InteropServices.Marshal]::ReleaseComObject($book)}
        if($plugin){[void][Runtime.InteropServices.Marshal]::ReleaseComObject($plugin)}
        $app.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
        [GC]::Collect();[GC]::WaitForPendingFinalizers()
    }
}
try {
    if($UpgradeInPlace -and (Test-Path $installedDll)){Write-Output ('Prior version: '+(Get-Item $installedDll).VersionInfo.FileVersion)}
    if($PreviousPackage) {
        $previous=(Resolve-Path -LiteralPath $PreviousPackage).Path
        $install=Start-Process msiexec.exe -ArgumentList ('/i "'+$previous+'" /qn /norestart') -WindowStyle Hidden -Wait -PassThru
        if($install.ExitCode -ne 0 -or (Get-Item $installedDll).VersionInfo.FileVersion -ne '1.0.0.0'){throw 'Could not provision test version 1.0.'}
        Write-Output 'OK provisioned 1.0 for upgrade test.'
    }
    if(!$VerifyInstalled){RunSetup}
    if(!(Test-Path $installedDll)){throw 'Installed DLL missing.'}
    if((Get-Item $installedDll).VersionInfo.FileVersion -ne (Get-Item $setup).VersionInfo.FileVersion){throw 'Incorrect installed version.'}
    Write-Output 'OK installed file version.'
    if(!$UpgradeInPlace -and !$VerifyInstalled){RunSetup;Write-Output "OK reinstalled from EXE."}
    CheckExcel $true
    if($UpdatesOnly -or $AboutOnly){return}
    for($i=0;$i -lt 20 -and (Get-Process EXCEL -ErrorAction SilentlyContinue);$i++){Start-Sleep -Milliseconds 300}
    [GC]::Collect();[GC]::WaitForPendingFinalizers()
    CheckExcel $false
}finally{
    if(!$UpgradeInPlace -and !$VerifyInstalled -and (Test-Path $addinKey)){
        $msiService=New-Object -ComObject WindowsInstaller.Installer
        $targetVersion=([version](Get-Item $installedDll).VersionInfo.FileVersion).ToString(3)
        $products=@($msiService.RelatedProducts('{414097D5-056C-4FA7-B253-2ECC1AD24C49}') | Where-Object {$msiService.ProductInfo($_,'VersionString') -eq $targetVersion})
        if($products.Count -ne 1){throw 'Could not identify the installed test package.'}
        $product=$products[0]
        $msi=Start-Process msiexec.exe -ArgumentList @('/x',$product,'/qn','/norestart') -WindowStyle Hidden -Wait -PassThru
        if($msi.ExitCode -ne 0){throw "Uninstall failed $($msi.ExitCode)"}
        if((Test-Path $installedDll) -or (Test-Path $addinKey)){throw 'Product still present after uninstall.'}
        Write-Output 'OK verified uninstall.'
    }
}

