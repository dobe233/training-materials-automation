# 培训班务工作台

我做了一个给培训班经办人用的 Windows 工具。把学员名单和课表导进去，核对本期安排后，就能按原有格式制作签到表、学员手册和桌上摆放的三角座位牌。

比如开班前临时换了一位学员。签到表改好了，桌牌上却还是原来的名字。为减少这种疏漏，我把三份材料的制作放在同一个窗口：先确认名单和课表，再逐项生成、核对，少做几遍复制和排版。

![开班准备界面：左边选择名单、课表和校区，右边预览本期课程](docs/workspace.png)

*工作台实际界面，图中的班次、24 名学员和 6 项课程均为虚构示例。*

核对课表时，可以按日期、时段、课名或授课单位搜索。搜索只影响预览，生成手册时仍用完整课表。点击「材料进度」里的任一项，就能打开对应的制作页面。

## 一期培训，最后交付什么？

- **给报到处的签到表。** 选好每天要签到的时段。比如第一天只在下午报到，就不印上午的签到栏。
- **给学员的手册。** 沿用配置好的往期样式，更新班名、日期、课表和名单。经办人再确认就餐、联系人等当期安排。
- **给会场的座位牌。** 按出席名单批量排版，先试印一张，折起来检查两面姓名的方向。

## 还有一件容易算错的事：住宿

6 个人住 3 间双人房，床位刚好够。可男、女学员各 3 人，分开住就需要 4 间。工作台会先提示房间不足。经办人确认能补到房后，再重新分配。

[查看这次分房演练和现场交接单](docs/room-handoff.md) · [项目进度](ROADMAP.md)

---

<details>
<summary>安装、模板准备和测试方法</summary>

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

</details>
