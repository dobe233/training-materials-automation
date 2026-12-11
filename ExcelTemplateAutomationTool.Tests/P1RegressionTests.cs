using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;
using ExcelTemplateAutomationTool.Config.TemplateConfig;
using ExcelTemplateAutomationTool.Core.Models;
using ExcelTemplateAutomationTool.Excel.TemplateParser;
using ExcelTemplateAutomationTool.Excel.Services;
using ExcelTemplateAutomationTool.Word.Readers;
using ExcelTemplateAutomationTool.Word.Validation;

namespace ExcelTemplateAutomationTool.Tests
{
    internal static class P1RegressionTests
    {
        private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        public static void ManualTemplateImport_ResolvesMatchingLocalPackage()
        {
            var folder = Path.Combine(Path.GetTempPath(), "ETAT", "ManualImport", Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(folder);
            try
            {
                var config = Path.Combine(folder, "config.json");
                var word = Path.Combine(folder, "example.docx");
                File.WriteAllText(word, string.Empty);
                File.WriteAllText(config, @"{
                    ""TemplateId"": ""example"", ""Version"": ""1"", ""File"": ""example.docx"",
                    ""TemplatePassword"": ""fixture"", ""OutputPassword"": ""fixture"",
                    ""Anchors"": {
                        ""TrainingTitleText"": ""示例班名"", ""TrainingDateText"": ""示例日期"",
                        ""CourseHeadings"": [""课程安排""], ""MealLocationTexts"": [""示例餐厅""],
                        ""ResidentCadreHeadingTexts"": [""示例联系人""], ""ResidentCadreHeadingSuffix"": ""联系人""
                    }
                }");
                var reader = new ManualTemplateConfigReader();
                string resolvedConfig;
                string resolvedWord;
                reader.ReadPackage(word, out resolvedConfig, out resolvedWord);
                Equal(config, resolvedConfig, "选 Word 文件应自动找到配套配置");
                reader.ReadPackage(config, out resolvedConfig, out resolvedWord);
                Equal(word, resolvedWord, "选配置应找到对应的 Word 文件");
                Throws<InvalidDataException>(() => reader.ReadPackage(
                    Path.Combine(folder, "other.docx"), out _, out _), "不一致");
                File.Delete(word);
                Throws<FileNotFoundException>(() => reader.ReadPackage(config, out _, out _), "不存在");
            }
            finally
            {
                Directory.Delete(folder, true);
            }
        }

        public static void SignInColumns_DetectsRoomBeforePhone()
        {
            var cells = new string[3, 7];
            cells[2, 0] = "序号";
            cells[2, 1] = "姓名";
            cells[2, 2] = "性别";
            cells[2, 3] = "单位、职务";
            cells[2, 4] = "房号";
            cells[2, 5] = "联系方式";
            cells[2, 6] = "签名";

            var mapping = SignInColumnDetector.Detect(cells);

            True(mapping.HeaderDetected, "应识别签到表表头");
            Equal(3, mapping.HeaderRow, "表头行识别错误");
            Equal(5, mapping.RoomNoColumn, "房号列识别错误");
            Equal(6, mapping.PhoneColumn, "联系方式列识别错误");
        }

        public static void SignInColumns_PreservesPhoneBeforeRoomLayout()
        {
            var cells = new string[3, 7];
            cells[2, 0] = "学号";
            cells[2, 1] = "姓名";
            cells[2, 2] = "性别";
            cells[2, 3] = "单位";
            cells[2, 4] = "联系电话";
            cells[2, 5] = "房间号";

            var mapping = SignInColumnDetector.Detect(cells);

            True(mapping.HeaderDetected, "应识别旧版签到表表头");
            Equal(5, mapping.PhoneColumn, "旧版联系电话列应保持第5列");
            Equal(6, mapping.RoomNoColumn, "旧版房号列应保持第6列");
        }

        public static void SignInColumns_TreatsLegacyPositionHeaderAsUnitField()
        {
            var cells = new string[3, 7];
            cells[2, 0] = "学号";
            cells[2, 1] = "姓名";
            cells[2, 2] = "性别";
            cells[2, 3] = "职务";
            cells[2, 4] = "联系电话";
            cells[2, 5] = "房号";
            cells[2, 6] = "签名";

            var mapping = SignInColumnDetector.Detect(cells);

            True(mapping.HeaderDetected, "应识别使用旧版物理表头的签到表");
            Equal(4, mapping.PositionColumn, "职务物理列应作为手册单位业务列读取");
        }

        public static void CourseSchedule_ParsesStandardTable()
        {
            WithDocx(
                new[]
                {
                    Paragraph("培训课程表"),
                    Table(
                        Row(Cell("日期"), Cell("时间"), Cell("课程"), Cell("授课人"), Cell("单位")),
                        Row(Cell("7月13日"), Cell("08:30-10:00"), Cell("现场执法"), Cell("张老师"), Cell("培训处")))
                },
                path =>
                {
                    var result = new DocxCourseScheduleReader().Read(path);
                    Equal(1, result.Sessions.Count, "标准课程表应读取一条课程");
                    Equal("07-13", result.Sessions[0].DateKey, "中文日期解析错误");
                    Equal(new TimeSpan(8, 30, 0), result.Sessions[0].StartTime.Value, "开始时间解析错误");
                    Equal("张老师 培训处", result.Sessions[0].TeachingUnit, "授课人和单位映射错误");
                });
        }

        public static void CourseSchedule_InheritsVerticallyMergedDate()
        {
            WithDocx(
                new[]
                {
                    Paragraph("培训课程表"),
                    Table(
                        Row(Cell("日期"), Cell("时间"), Cell("课程")),
                        Row(Cell("7月14日", merge: "restart"), Cell("08:30"), Cell("课程一")),
                        Row(Cell(string.Empty, merge: "continue"), Cell("14:30"), Cell("课程二")))
                },
                path =>
                {
                    var result = new DocxCourseScheduleReader().Read(path);
                    Equal(2, result.Sessions.Count, "纵向合并日期下应读取两条课程");
                    True(result.Sessions.All(item => item.DateKey == "07-14"), "纵向合并日期未向下继承");
                });
        }

        public static void CourseSchedule_AcceptsSupportedDateFormats()
        {
            foreach (var date in new[] { "7月13日", "7/13", "7.13", "7-13", "2026-7-13" })
            {
                WithDocx(
                    new[]
                    {
                        Paragraph("培训课程表"),
                        Table(
                            Row(Cell("日期时间"), Cell("课程")),
                            Row(Cell(date + " 08:30-10:00"), Cell("课程")))
                    },
                    path =>
                    {
                        var result = new DocxCourseScheduleReader().Read(path);
                        Equal("07-13", result.Sessions[0].DateKey, date + " 未被识别");
                        Equal(new TimeSpan(8, 30, 0), result.Sessions[0].StartTime.Value, date + " 的时间未被识别");
                    });
            }
        }

        public static void CourseSchedule_KeepsNotesOutsideTable()
        {
            WithDocx(
                new[]
                {
                    Paragraph("培训课程表"),
                    Table(
                        Row(Cell("日期"), Cell("时间"), Cell("课程")),
                        Row(Cell("7月15日"), Cell("09:00"), Cell("课程"))),
                    Paragraph("备注：上课地点另行通知")
                },
                path =>
                {
                    var result = new DocxCourseScheduleReader().Read(path);
                    Equal(1, result.Sessions.Count, "表外备注不能被当作课程");
                    True(result.Notes.Any(item => item.Contains("上课地点")), "表外备注应单独保留");
                });
        }

        public static void CourseSchedule_RejectsMissingHeaders()
        {
            WithDocx(
                new[]
                {
                    Paragraph("培训课程表"),
                    Table(Row(Cell("序号"), Cell("事项")), Row(Cell("1"), Cell("报到")))
                },
                path => Throws<InvalidDataException>(() => new DocxCourseScheduleReader().Read(path), "未找到可识别的课程表表头"));
        }

        public static void TemplatePreflight_RejectsUnsafeOrAmbiguousConfig()
        {
            var parent = CreateTempDirectory();
            var root = Path.Combine(parent, "template");
            Directory.CreateDirectory(root);
            File.WriteAllText(Path.Combine(parent, "outside.xls"), "test");
            try
            {
                var definition = new TemplateDefinition
                {
                    TemplateId = "test",
                    Version = "1.0",
                    File = "..\\outside.xls",
                    Fields = new List<FieldDefinition>
                    {
                        new FieldDefinition { Name = "Title", Target = "Target" },
                        new FieldDefinition { Name = "Date", Target = "Target" }
                    },
                    Tables = new List<TableDefinition>
                    {
                        new TableDefinition
                        {
                            Name = "People",
                            Start = "PeopleStart",
                            TemplateRows = 1,
                            Columns = new List<TableColumnDefinition>
                            {
                                new TableColumnDefinition { Name = "Name", Offset = 0 },
                                new TableColumnDefinition { Name = "Gender", Offset = 2 }
                            }
                        }
                    }
                };

                var result = new TemplateValidator().Validate(definition, root);
                True(result.Errors.Any(item => item.Contains("inside the template directory")), "应拦截模板目录越界");
                True(result.Errors.Any(item => item.Contains("Duplicate field target")), "应拦截重复字段目标");
                True(result.Errors.Any(item => item.Contains("continuous from zero")), "应拦截不连续列偏移");
            }
            finally
            {
                DeleteDirectory(parent);
            }
        }

        public static void SeatCardPreflight_AcceptsCurrentTemplate()
        {
            var root = FindProjectRoot();
            var directory = Path.Combine(root, "Templates", "SeatCard");
            var definition = new SeatCardConfigReader().Read(Path.Combine(directory, "config.json"));
            var result = new SeatCardTemplateValidator().Validate(definition, Path.Combine(directory, definition.File));
            True(result.IsValid, "当前座位牌模板预检失败：" + string.Join("；", result.Errors));
        }

        public static void SeatCardPreflight_RejectsMalformedTemplate()
        {
            WithDocx(
                new[] { Table(Row(Cell("一"), Cell("二"), Cell("三"))) },
                path =>
                {
                    var definition = new SeatCardTemplateDefinition
                    {
                        TemplateId = "test",
                        Version = "1.0",
                        File = Path.GetFileName(path),
                        OutputSuffix = "座位牌",
                        StaffMarker = "工作人员",
                        PreserveNameWhitespace = true,
                        SkipBlankRows = true
                    };
                    var result = new SeatCardTemplateValidator().Validate(definition, path);
                    True(!result.IsValid && result.Errors.Any(item => item.Contains("单元格数")), "损坏的三列表格必须被预检拦截");
                });
        }

        public static void SignInPreflight_LoadsVisualLayoutRules()
        {
            var directory = Path.Combine(FindProjectRoot(), "Templates", "SignIn");
            var definition = new JsonTemplateConfigReader().Read(Path.Combine(directory, "config.json"));
            var result = new TemplateValidator().Validate(definition, directory);
            True(result.IsValid, "当前签到表配置预检失败：" + string.Join("；", result.Errors));
            True(definition.WorksheetLayout != null && definition.WorksheetLayout.WorksheetIndex == 1,
                "签到表目标工作表配置错误");
            True(definition.WorksheetLayout.ExportOnlyTargetWorksheet && definition.WorksheetLayout.LimitPrintAreaToData,
                "签到表 PDF 必须仅导出实际数据区域");
            True(definition.WorksheetLayout.FitToOnePageWide && definition.WorksheetLayout.PrintZoom == 0,
                "签到表必须按一页宽度打印，并允许按行分页");
            True(definition.WorksheetLayout.KeepOnlyTargetWorksheet,
                "签到表成品必须只保留目标工作表");
            var nameColumn = definition.Tables.Single().Columns.Single(column => column.Name == "Name");
            Equal(16d, nameColumn.Width, "签到表姓名列宽配置错误");
            Equal("宋体", nameColumn.FontName, "签到表姓名字体配置错误");
            Equal(11d, nameColumn.FontSize, "签到表姓名字号配置错误");
            var studentNoColumn = definition.Tables.Single().Columns.Single(column => column.Name == "StudentNo");
            Equal("等线", studentNoColumn.NonNumericFontName, "工作人员学号字体配置错误");
            Equal(12d, studentNoColumn.NonNumericFontSize, "工作人员学号字号配置错误");
        }

        private static void WithDocx(IEnumerable<XElement> bodyElements, Action<string> assertion)
        {
            var directory = CreateTempDirectory();
            var path = Path.Combine(directory, "course.docx");
            try
            {
                using (var archive = ZipFile.Open(path, ZipArchiveMode.Create))
                {
                    var entry = archive.CreateEntry("word/document.xml");
                    using (var stream = entry.Open())
                    {
                        var body = new XElement(W + "body", bodyElements);
                        body.Add(new XElement(W + "sectPr"));
                        new XDocument(new XElement(W + "document", body)).Save(stream);
                    }
                }
                assertion(path);
            }
            finally
            {
                DeleteDirectory(directory);
            }
        }

        private static XElement Table(params XElement[] rows)
        {
            var columnCount = rows.SelectMany(row => row.Elements(W + "tc"))
                .Select(cell => (int?)cell.Element(W + "tcPr")?.Element(W + "gridSpan")?.Attribute(W + "val") ?? 1)
                .DefaultIfEmpty(1)
                .Sum();
            return new XElement(
                W + "tbl",
                new XElement(W + "tblGrid", Enumerable.Range(0, columnCount).Select(_ => new XElement(W + "gridCol"))),
                rows);
        }

        private static XElement Row(params XElement[] cells)
        {
            return new XElement(W + "tr", cells);
        }

        private static XElement Cell(string text, int span = 1, string merge = null)
        {
            var properties = new XElement(W + "tcPr");
            if (span > 1) properties.Add(new XElement(W + "gridSpan", new XAttribute(W + "val", span)));
            if (merge != null)
            {
                properties.Add(merge == "continue"
                    ? new XElement(W + "vMerge")
                    : new XElement(W + "vMerge", new XAttribute(W + "val", merge)));
            }
            return new XElement(W + "tc", properties, Paragraph(text));
        }

        private static XElement Paragraph(string text)
        {
            return new XElement(W + "p", new XElement(W + "r", new XElement(W + "t", text ?? string.Empty)));
        }

        private static string FindProjectRoot()
        {
            var directory = new DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory);
            while (directory != null)
            {
                if (File.Exists(Path.Combine(directory.FullName, "ExcelTemplateAutomationTool.sln"))) return directory.FullName;
                directory = directory.Parent;
            }
            throw new DirectoryNotFoundException("无法定位测试项目根目录。");
        }

        private static string CreateTempDirectory()
        {
            var path = Path.Combine(Path.GetTempPath(), "ETAT", "Tests", Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(path);
            return path;
        }

        private static void DeleteDirectory(string path)
        {
            if (Directory.Exists(path)) Directory.Delete(path, true);
        }

        private static void Equal<T>(T expected, T actual, string message)
        {
            if (!EqualityComparer<T>.Default.Equals(expected, actual))
            {
                throw new InvalidOperationException(message + "。预期：" + expected + "，实际：" + actual);
            }
        }

        private static void True(bool condition, string message)
        {
            if (!condition) throw new InvalidOperationException(message);
        }

        private static void Throws<TException>(Action action, string messagePart) where TException : Exception
        {
            try
            {
                action();
            }
            catch (TException ex)
            {
                if (!string.IsNullOrWhiteSpace(messagePart) && ex.Message.IndexOf(messagePart, StringComparison.Ordinal) < 0)
                {
                    throw new InvalidOperationException("异常信息不符合预期：" + ex.Message);
                }
                return;
            }
            throw new InvalidOperationException("预期抛出 " + typeof(TException).Name + "，但操作成功。");
        }
    }
}
