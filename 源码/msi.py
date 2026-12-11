"""Build transaction-based per-user Windows Installer packages using system tools."""
import ctypes as c
import os
import subprocess
import uuid
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
BUILD = ROOT / '构建'
msi = c.WinDLL('msi')
U, S, P = c.c_uint, c.c_wchar_p, c.c_void_p
def api(name, args, result=U):
    func = getattr(msi,name)
    func.argtypes=args
    func.restype=result
    return func
def ok(code, operation):
    if code: raise OSError(f'{operation}: MSI error {code}')
db_open=api('MsiOpenDatabaseW',[S,P,c.POINTER(U)])
db_import=api('MsiDatabaseImportW',[U,S,S])
view_open=api('MsiDatabaseOpenViewW',[U,S,c.POINTER(U)])
record_new=api('MsiCreateRecord',[U])
record_stream=api('MsiRecordSetStreamW',[U,U,S])
record_text=api('MsiRecordSetStringW',[U,U,S])
execute=api('MsiViewExecute',[U,U])
summary=api('MsiGetSummaryInformationW',[U,S,U,c.POINTER(U)])
setprop=api('MsiSummaryInfoSetPropertyW',[U,U,U,c.c_int,P,S])
save_summary=api('MsiSummaryInfoPersist',[U])
commit=api('MsiDatabaseCommit',[U])
close=api('MsiCloseHandle',[U])

# Package the version of the actual DLL, including when this script is run directly.
VERSION=subprocess.check_output([
    'powershell.exe','-NoProfile','-Command',
    "([version](Get-Item -LiteralPath 'ChageToolbox.dll').VersionInfo.FileVersion).ToString(3)"
], cwd=BUILD, text=True).strip()
UPGRADE='{414097D5-056C-4FA7-B253-2ECC1AD24C49}'
CLASS='{BF695240-0AD2-4D00-BBF5-8E43778FFA6B}'
PROGID='Chage.ExcelToolbox'
PRODUCT='查哥工具箱'
def guid(key):
    return '{'+str(uuid.uuid5(uuid.UUID(UPGRADE.strip('{}')),key)).upper()+'}'

def make(arch):
    work=BUILD/('msi-'+arch)
    work.mkdir(exist_ok=True)
    archive=work/'payload.cab'
    subprocess.run(['makecab.exe','/D','CompressionType=MSZIP',str(BUILD/'ChageToolbox.dll'),str(archive)],check=True,stdout=subprocess.DEVNULL)
    updater = BUILD / 'ChageUpdate.exe'
    updater_archive = work / 'updater.cab'
    subprocess.run(['makecab.exe','/D','CompressionType=MSZIP',str(updater),str(updater_archive)],check=True,stdout=subprocess.DEVNULL)
    # A single-file makecab archive retains its input name as the cabinet member.
    path=work/('package-'+uuid.uuid4().hex+'.msi')
    db=U()
    ok(db_open(str(path),P(3),c.byref(db)),'create')
    def table(name,cols,types,keys,rows):
        data=[cols.split(),types.split(),[name]+keys.split()]+list(rows)
        (work/(name+'.idt')).write_bytes((''.join('\t'.join(str(v) for v in row)+'\r\n' for row in data)).encode('cp936'))
        ok(db_import(db,str(work),name+'.idt'),name)
    try:
        (work/'cp.idt').write_bytes(b'\r\n\r\n936\t_ForceCodepage\r\n')
        ok(db_import(db,str(work),'cp.idt'),'codepage')
        properties={'ProductCode':guid(arch+VERSION),'UpgradeCode':UPGRADE,'ProductName':PRODUCT,'ProductVersion':VERSION,'ProductLanguage':'2052','Manufacturer':'查哥工具箱','ARPNOMODIFY':'1','ARPNOREPAIR':'1','SecureCustomProperties':'OLDPRODUCTS;NEWERFOUND'}
        table('Property','Property Value','s72 l0','Property',properties.items())
        table('Directory','Directory Directory_Parent DefaultDir','s72 S72 l255','Directory',[
            ('TARGETDIR','','SourceDir'),('LocalAppDataFolder','TARGETDIR','.'),('INSTALLDIR','LocalAppDataFolder','CHAGETBX|ChageExcelToolbox')])
        table('Component','Component ComponentId Directory_ Attributes Condition KeyPath','s72 S38 s72 i2 S255 S72','Component',[
            ('Tool',guid('component-'+arch),'INSTALLDIR',4+(256 if arch=='x64' else 0),'','Reg0')])
        table('Feature','Feature Feature_Parent Title Description Display Level Directory_ Attributes','s38 S38 L64 L255 I2 i2 S72 i2','Feature',[('Main','','查哥工具箱','',1,1,'INSTALLDIR',0)])
        table('FeatureComponents','Feature_ Component_','s38 s72','Feature_ Component_',[('Main','Tool')])
        dll=BUILD/'ChageToolbox.dll'
        table('File','File Component_ FileName FileSize Version Language Attributes Sequence','s72 s72 l255 i4 S72 S20 I2 i4','File',[
            ('ChageToolbox.dll','Tool','CHAGETBX.DLL|ChageToolbox.dll',dll.stat().st_size,VERSION+'.0','',16384,1),
            ('ChageUpdate.exe','Tool','CHAGEUPD.EXE|ChageUpdate.exe',updater.stat().st_size,VERSION+'.0','',16384,2)])
        table('Media','DiskId LastSequence DiskPrompt Cabinet VolumeLabel Source','i2 i4 L64 S255 S32 S72','DiskId',[
            (1,1,'','#payload.cab','',''),(2,2,'','#updater.cab','','')])
        cls='Software\\Classes\\CLSID\\'+CLASS
        prog='Software\\Classes\\'+PROGID
        addin='Software\\Microsoft\\Office\\Excel\\Addins\\'+PROGID
        ip=cls+'\\InprocServer32'
        reg=[('Software\\Chage\\ExcelToolbox','Version',VERSION),(prog,'',PRODUCT),(prog+'\\CLSID','',CLASS),(cls,'',PRODUCT),(cls+'\\ProgId','',PROGID),(ip,'','mscoree.dll'),(ip,'ThreadingModel','Both'),(ip,'Class','Chage.Ribbon'),(ip,'Assembly','ChageToolbox, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null'),(ip,'RuntimeVersion','v4.0.30319'),(ip,'CodeBase','file:///[#ChageToolbox.dll]'),(addin,'FriendlyName',PRODUCT),(addin,'Description','跨簿合并、当前簿选表合并和按列拆分'),(addin,'LoadBehavior','#3')]
        pane_id = '{41534238-F8DD-4AB9-A923-E490659DB198}'
        pane_class = 'Software\\Classes\\CLSID\\' + pane_id
        pane_prog = 'Chage.ExcelAiPane'
        pane_server = pane_class + '\\InprocServer32'
        reg.extend([
            ('Software\\Classes\\' + pane_prog + '\\CLSID', '', pane_id),
            (pane_class, '', '查哥 AI 助手'),
            (pane_class + '\\ProgId', '', pane_prog),
            (pane_class + '\\Control', '+', ''),
            (pane_server, '', 'mscoree.dll'),
            (pane_server, 'ThreadingModel', 'Both'),
            (pane_server, 'Class', 'Chage.AiPaneHost'),
            (pane_server, 'Assembly', 'ChageToolbox, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null'),
            (pane_server, 'RuntimeVersion', 'v4.0.30319'),
            (pane_server, 'CodeBase', 'file:///[#ChageToolbox.dll]'),
        ])
        table('Registry','Registry Root Key Name Value Component_','s72 i2 l255 L255 L0 s72','Registry',[('Reg'+str(i),1,k,n,v,'Tool') for i,(k,n,v) in enumerate(reg)])
        table('Upgrade','UpgradeCode VersionMin VersionMax Language Attributes Remove ActionProperty','s38 S20 S20 S255 i4 S255 s72','UpgradeCode VersionMin VersionMax Language Attributes',[(UPGRADE,'',VERSION,'',1,'','OLDPRODUCTS'),(UPGRADE,VERSION,'','',2,'','NEWERFOUND')])
        table('LaunchCondition','Condition Description','s255 l255','Condition',[('NOT NEWERFOUND','此电脑已安装更新版本。')])
        actions=[('FindRelatedProducts','',25),('LaunchConditions','',100),('ValidateProductID','',700),('CostInitialize','',800),('FileCost','',900),('CostFinalize','',1000),('InstallValidate','',1400),('InstallInitialize','',1500),('RemoveExistingProducts','OLDPRODUCTS',1510),('ProcessComponents','',1600),('UnpublishFeatures','',1800),('RemoveRegistryValues','',2600),('RemoveFiles','',3500),('InstallFiles','',4000),('WriteRegistryValues','',5000),('RegisterUser','',6000),('RegisterProduct','',6100),('PublishFeatures','',6300),('PublishProduct','',6400),('InstallFinalize','',6600)]
        table('InstallExecuteSequence','Action Condition Sequence','s72 S255 I2','Action',actions)
        v=U();ok(view_open(db,'INSERT INTO \x60_Streams\x60 (\x60Name\x60, \x60Data\x60) VALUES (?, ?)',c.byref(v)),'open stream')
        for cabinet in (archive, updater_archive):
            record=record_new(2);ok(record_text(record,1,cabinet.name),'name');ok(record_stream(record,2,str(cabinet)),'stream');ok(execute(v,record),'cabinet')
            close(record)
        close(v)
        info=U();ok(summary(db,None,12,c.byref(info)),'summary')
        for prop,value in [(2,'Installation Database'),(3,'Chage Excel Toolbox'),(4,'Chage'),(7,('x64' if arch=='x64' else 'Intel')+';2052'),(9,'{'+str(uuid.uuid4()).upper()+'}')]:
            ok(setprop(info,prop,30,0,None,value),'summary text')
        for prop,value in [(1,936),(14,200),(15,10),(16,0)]:
            ok(setprop(info,prop,2 if prop==1 else 3,value,None,None),'summary number')
        ok(save_summary(info),'persist');close(info);ok(commit(db),'commit')
    finally: close(db)
    size=path.stat().st_size
    os.replace(path,BUILD/(arch+'.msi'))
    print(arch,guid(arch+VERSION),size)
for architecture in ['x86','x64']:make(architecture)

# Setup uses the same product identifiers that were written to the two MSI packages.
(BUILD/'msi-x64'/'ProductCodes.g.cs').write_text(
    'namespace ChageSetup { internal static class ProductCodes {\n'
    + ''.join('    internal const string '+arch.upper()+' = "'+guid(arch+VERSION)+'";\n'
              for arch in ('x86','x64'))
    + '} }\n', encoding='ascii')

