# 培训班务工作台｜从名册到现场材料

开班前，名单一变，签到表、手册和座位牌都可能需要重做。我把这些材料的制作放在一个 Windows 工作台里，先核对名册和课表，再按当期安排生成。涉及住宿时，先查清房源能否满足分组要求。

## 6 个人，6 个床位，为什么还缺一间房？

这是一组可复跑的虚构案例。3 名女学员、3 名男学员，按男女分房，每间最多住 2 人。每组都要用 2 间，合计需要 **4 间**。只看总床位数就会漏掉这个缺口。

| 环节 | 当时掌握的信息 | 处理结果 |
| --- | --- | --- |
| 初核 | 301–303 可用，304 停用 | 可用 3 间，程序提示缺房，暂停分配 |
| 协调 | 假设经办人另行确认 305 可用 | 补入 305，保留 304 的停用状态 |
| 复核 | 6 个编号逐一对照分配结果 | 6 人各分配一次，用 4 间，余 2 床；304 未使用 |

[查看分房明细和交接清单](docs/room-handoff.md) · [查看分房规则](ExcelTemplateAutomationTool.Core/Services/RoomAllocationService.cs) · [后续计划](ROADMAP.md)

## 经办人需要核对什么

| 材料 | 工作台处理 | 交付前人工确认 |
| --- | --- | --- |
| 签到表 | 根据名册和选定的日期、时段生成 | 临时增减人员、签到场次、住宿信息 |
| 学员手册 | 按已配置的母版更新封面、课程和名单 | 课程地点、就餐安排、当期联系人 |
| 三角座位牌 | 按模板批量排版 | 出席名单、称谓和试印折叠方向 |

**复跑分房案例**：在 Windows 上安装 .NET SDK 和 .NET Framework 4.8 开发人员包，进入项目根目录执行以下命令。案例不读取业务文件，也不启动 Office。

```powershell
dotnet run --project ExcelTemplateAutomationTool.Tests -c Release -- --room-demo
```

## 在本机导入往期手册

1. 将往期 Word 母版和它原有的 `config.json` 放在同一文件夹。配置里的 `File` 应与 Word 文件名一致。
2. 在「学员手册」页面点击「导入往期母版」，选 Word 文件或配套配置均可。工作台记住上次导入的位置，重启后可继续使用。
3. 导入当期签到表和课表，确认就餐、联系人等当期信息，再生成 Word 和 PDF。多日签到表也可用作名单来源。

只有 Word 成稿的模板，需先补齐配置，告诉工具在哪里更新封面、课表和名单。母版和配置放在本机业务目录。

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
