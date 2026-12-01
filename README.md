# ExcelTools
查哥Excel工具箱

适用于 Windows 桌面版 Microsoft Excel。安装后，打开 Excel，在功能区选择 **查哥工具箱**。

## 安装或升级

保存工作并关闭 Excel，下载并运行 [查哥工具箱安装程序.exe](https://github.com/demon8288/ExcelTools/raw/refs/heads/main/发布/查哥工具箱安装程序.exe)，点击“安装”。安装程序会为当前 Windows 用户选择与 Excel 对应的 32 位或 64 位组件。当前版本为 **1.1.1**。

## 五个按钮

| 按钮 | 用途 |
| --- | --- |
| 当前簿选表合并 | 勾选当前工作簿中的工作表，按表头对齐明细，并生成行数核对表。 |
| 多簿合为多表 | 把多个工作簿中的普通工作表收集到一个新工作簿，保留公式和版式。 |
| 多簿合为一表 | 把多个工作簿中的明细追加到一张表，标明来源文件和工作表。 |
| 按列拆成工作表 | 选择“部门”等字段，每个分组在同一个新工作簿中生成一张表。 |
| 按列拆成工作簿 | 为每个分组输出一个独立的 Excel 文件，另附处理清单。 |

![Excel 功能区实测](构建/Excel功能区实测.png)

## 开发与构建

加载项使用 C# 和 Excel COM 接口。[功能区配置](源码/ribbon.xml)定义按钮，[Ribbon.cs](源码/Ribbon.cs)处理按钮点击和对话框，[Data.cs](源码/Data.cs)与 [MultiBook.cs](源码/MultiBook.cs)处理工作表数据。[图标目录](图标/)提供每个按钮的 16 和 32 像素图标。

在装有 Windows 桌面版 Excel、Office 互操作程序集、.NET Framework 4.x 编译器和 Python 3 的 Windows 电脑上，从仓库根目录打开 PowerShell，执行：

```powershell
& '.\源码\build.ps1'
```

构建成功后，[发布目录](发布/)中会生成完整安装程序，[构建目录](构建/)中会生成加载项 DLL 和两种架构的 MSI。普通使用者直接运行完整安装程序即可。

验证脚本位于 `源码/Verify.cs`、`源码/VerifyBatch.cs` 和 `源码/VerifyInstall.ps1`。运行现有验收用例时，需在本地准备其使用的培训练习工作簿。更多操作说明见[安装与练习](发布/安装与练习.txt)。
