# 培训材料自动化工作台

Windows 桌面工具。使用 WPF、.NET Framework 4.8 和本机 Microsoft Office，支持名册和课表导入、签到表、学员手册、三角座位牌及可选的住宿分配。运行时业务文件留在本机。

项目计划见 [路线图](ROADMAP.md)。

## 构建与运行

安装 .NET SDK、.NET Framework 4.8 开发人员包及桌面版 Word、Excel。在项目根目录运行：

```powershell
dotnet build -c Release
dotnet run --project ExcelTemplateAutomationTool.Tests -c Release
.\ExcelTemplateAutomationTool.UI\bin\Release\net48\ExcelTemplateAutomationTool.UI.exe
```

- 签到表与座位牌附有重新生成的空白示例模板。签到表使用命名区域 `TrainingTitle`、`TrainingDate`、`SignInTableStart`。座位牌模板可按现场折叠方向调整，在批量打印前先试印一张。
- 手册引擎从 `Templates/Manual/CampusA` 或 `Templates/Manual/CampusB` 加载本机配置。每个目录放入自备的 `config.json` 和该配置的 `File` 所指定的 Word 母版。字段定义见 `ManualTemplateDefinition` 和 `ManualTemplateConfigReader`。封面、日期、课程、人员表等锚点须与母版一致。模板和输出密码由本机配置提供。
- 住宿功能内置少量虚构房号用于演示。正式使用时，请在本机维护楼栋数据。成果写在程序目录下的“自动化生成成品”。

维护时请把内部模板、名册、课表、台账、成品、日志和凭据保存在 Git 工作区之外。示例模板以空白或虚构信息展示结构。
