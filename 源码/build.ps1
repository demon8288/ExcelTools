$ErrorActionPreference='Stop'
Set-Location -LiteralPath (Split-Path $PSScriptRoot)
$csc="$env:WINDIR\Microsoft.NET\Framework\v4.0.30319\csc.exe"
function Interop($type,$name) {
    $dll=Get-ChildItem "$env:WINDIR\assembly\$type\$name" -Recurse -Filter '*.dll' | Select-Object -First 1
    if (!$dll) {throw "Missing Office interop assembly: $name"}
    $dll.FullName
}
$excel=Interop 'GAC_MSIL' 'Microsoft.Office.Interop.Excel'
$office=Interop 'GAC_MSIL' 'office'
$ext=Interop 'GAC' 'Extensibility'
[xml]$ribbon=Get-Content -LiteralPath '源码/ribbon.xml' -Raw -Encoding UTF8
$imageIds=foreach($control in $ribbon.SelectNodes("//*[@getImage='Icon']")){
    if($control.GetAttribute('tag')){ $control.GetAttribute('tag') }
    else{ $control.GetAttribute('id') }
}
$icons=foreach($imageId in ($imageIds | Sort-Object -Unique)){
    foreach($size in 16,32){
        $name=$imageId+'-'+$size+'.png'
        $icon=Get-Item -LiteralPath (Join-Path '图标' $name)
        '/resource:'+$icon.FullName+','+$name
    }
}
$cards=foreach($name in 'official.png','contact.jpg','group.jpg','wechat-pay.png','alipay.png'){
    $card=Get-Item -LiteralPath (Join-Path '素材/关于查哥' $name)
    '/resource:'+$card.FullName+',about.'+$name
}
New-Item -ItemType Directory -Force '构建','发布' | Out-Null
& $csc /nologo /utf8output /codepage:65001 /target:winexe /optimize+ /out:构建\ChageUpdate.exe /r:System.Net.Http.dll /r:System.Runtime.Serialization.dll 源码\Version.cs 源码\UpdateState.cs 源码\UpdateWorker.cs
if($LASTEXITCODE){throw 'Update worker build failed'}
$tools=@("源码\ResidentId.cs","源码\BankAmount.cs","源码\ColorStats.cs","源码\DataTools.cs","源码\DataToolsDialog.cs")
& $csc /nologo /utf8output /codepage:65001 /target:library /optimize+ /out:构建\ChageToolbox.dll "/link:$excel" "/link:$office" "/link:$ext" /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:System.Net.Http.dll /r:Microsoft.CSharp.dll /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll /resource:源码\ribbon.xml,ribbon.xml @icons @cards @tools 源码\Data.cs 源码\MergeSelection.cs 源码\VerticalMerge.cs 源码\MergeIntoOne.cs 源码\SplitLines.cs 源码\UnmergeFill.cs 源码\VisiblePaste.cs 源码\VisiblePasteData.cs 源码\VisiblePasteDialog.cs 源码\MultiBook.cs 源码\SheetTools.cs 源码\SheetHyperlinks.cs 源码\SheetRelease.cs 源码\BatchNames.cs 源码\ViewTools.cs 源码\Spotlight.cs 源码\Version.cs 源码\UpdateState.cs 源码\Updates.cs 源码\Ribbon.cs /r:System.Security.dll /r:System.Web.Extensions.dll 源码\DeepSeek.cs 源码\AiRowCalculation.cs 源码\AiGridPlan.cs 源码\AiGridResult.cs 源码\AiGridWrite.cs 源码\AiWriteRequest.cs 源码\AiSelection.cs 源码\AiSentimentFill.cs 源码\AiPane.cs 源码\AiPanes.cs
if($LASTEXITCODE){throw 'Add-in build failed'}
$toolTests=@("源码\VerifyResidentId.cs","源码\VerifyBankAmount.cs","源码\VerifyColorStats.cs","源码\VerifyDataTools.cs")
& $csc /nologo /utf8output /codepage:65001 /target:exe /optimize+ /out:构建\Verify.exe /main:Verify /r:System.Net.Http.dll /r:System.Runtime.Serialization.dll 源码\UpdateWorker.cs "/link:$excel" "/link:$office" "/link:$ext" /r:构建\ChageToolbox.dll /r:System.Drawing.dll /r:System.Windows.Forms.dll /r:Microsoft.CSharp.dll @toolTests 源码\Verify.cs 源码\VerifyVerticalMerge.cs 源码\VerifyMergeIntoOne.cs 源码\VerifySplitLines.cs 源码\VerifyUnmergeFill.cs 源码\VerifyVisiblePaste.cs 源码\VerifyBatch.cs 源码\VerifySheetTools.cs 源码\VerifyNames.cs 源码\VerifyView.cs 源码\VerifyHyperlinks.cs 源码\VerifyUpdates.cs /r:System.Web.Extensions.dll 源码\VerifyAi.cs 源码\VerifyAiGrid.cs
if($LASTEXITCODE){throw 'Verification executable build failed'}
if(Test-Path '源码\msi.py'){
    python '源码\msi.py'
    if($LASTEXITCODE){throw 'Package build failed'}
    & $csc /nologo /utf8output /codepage:65001 /target:winexe /platform:anycpu /optimize+ /out:发布\查哥工具箱安装程序.exe /r:System.Windows.Forms.dll /r:System.Drawing.dll /resource:构建\x64.msi,x64.msi /resource:构建\x86.msi,x86.msi 源码\Version.cs 源码\UpdateState.cs 构建\msi-x64\ProductCodes.g.cs 源码\Setup.cs
    if($LASTEXITCODE){throw 'Installer build failed'}
}

