using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using ExcelTemplateAutomationTool.Core.Models;
using ExcelTemplateAutomationTool.Core.Services;
using ExcelTemplateAutomationTool.Excel.Services;
using ExcelTemplateAutomationTool.Word.Readers;

namespace ExcelTemplateAutomationTool.Tests
{
    internal static class Program
    {
        private static readonly List<KeyValuePair<string, Action>> Tests = new List<KeyValuePair<string, Action>>
        {
            Test("RoomAllocation_MixedGenderNeverShares", RoomAllocation_MixedGenderNeverShares),
            Test("RoomAllocation_SingleRoomNeverHasTwoPeople", RoomAllocation_SingleRoomNeverHasTwoPeople),
            Test("RoomAllocation_OddDoubleGroupLeavesOneAlone", RoomAllocation_OddDoubleGroupLeavesOneAlone),
            Test("RoomAllocation_UsesPriorityThenHighFloor", RoomAllocation_UsesPriorityThenHighFloor),
            Test("RoomAllocation_IgnoresLockedRooms", RoomAllocation_IgnoresLockedRooms),
            Test("RoomAllocation_RejectsInsufficientCapacity", RoomAllocation_RejectsInsufficientCapacity),
            Test("RoomAllocation_RecheckAfterAddingRoom", () => RunRoomDemo(TextWriter.Null)),
            Test("RoomAllocation_RejectsUnknownGender", RoomAllocation_RejectsUnknownGender),
            Test("RoomAllocation_RejectsMixedCampuses", RoomAllocation_RejectsMixedCampuses),
            Test("PersonnelMapping_UsesConfigurableAliases", PersonnelMapping_UsesConfigurableAliases),
            Test("PersonnelMapping_PrefersUnitWhenSeparated", PersonnelMapping_PrefersUnitWhenSeparated),
            Test("PersonnelMapping_UsesPositionWhenUnitMissing", PersonnelMapping_UsesPositionWhenUnitMissing),
            Test("PersonnelMapping_RequiresIgnoredPositionConfirmation", PersonnelMapping_RequiresIgnoredPositionConfirmation),
            Test("PersonnelMapping_AppendsLeaderOnce", PersonnelMapping_AppendsLeaderOnce),
            Test("WorkflowState_TracksSequentialReadiness", WorkflowState_TracksSequentialReadiness),
            Test("SignInColumns_DetectsRoomBeforePhone", P1RegressionTests.SignInColumns_DetectsRoomBeforePhone),
            Test("SignInColumns_PreservesPhoneBeforeRoomLayout", P1RegressionTests.SignInColumns_PreservesPhoneBeforeRoomLayout),
            Test("SignInColumns_TreatsLegacyPositionHeaderAsUnitField", P1RegressionTests.SignInColumns_TreatsLegacyPositionHeaderAsUnitField),
            Test("CourseSchedule_ParsesStandardTable", P1RegressionTests.CourseSchedule_ParsesStandardTable),
            Test("CourseSchedule_InheritsVerticallyMergedDate", P1RegressionTests.CourseSchedule_InheritsVerticallyMergedDate),
            Test("CourseSchedule_AcceptsSupportedDateFormats", P1RegressionTests.CourseSchedule_AcceptsSupportedDateFormats),
            Test("CourseSchedule_KeepsNotesOutsideTable", P1RegressionTests.CourseSchedule_KeepsNotesOutsideTable),
            Test("CourseSchedule_RejectsMissingHeaders", P1RegressionTests.CourseSchedule_RejectsMissingHeaders),
            Test("TemplatePreflight_RejectsUnsafeOrAmbiguousConfig", P1RegressionTests.TemplatePreflight_RejectsUnsafeOrAmbiguousConfig),
            Test("SeatCardPreflight_AcceptsCurrentTemplate", P1RegressionTests.SeatCardPreflight_AcceptsCurrentTemplate),
            Test("SeatCardPreflight_RejectsMalformedTemplate", P1RegressionTests.SeatCardPreflight_RejectsMalformedTemplate),
            Test("SignInPreflight_LoadsVisualLayoutRules", P1RegressionTests.SignInPreflight_LoadsVisualLayoutRules),
            Test("ManualTemplateImport_ResolvesMatchingLocalPackage", P1RegressionTests.ManualTemplateImport_ResolvesMatchingLocalPackage),
            Test("OutputVersion_AutoNumbersAcrossExtensions", P2RegressionTests.OutputVersion_AutoNumbersAcrossExtensions),
            Test("OutputVersion_ArchivesExistingFiles", P2RegressionTests.OutputVersion_ArchivesExistingFiles),
            Test("AppSettings_RoundTrips", P2RegressionTests.AppSettings_RoundTrips),
            Test("RoomPlan_RoundTripsAndDeletes", P2RegressionTests.RoomPlan_RoundTripsAndDeletes),
            Test("RoomBackup_RestoresAndProtectsCurrentData", P2RegressionTests.RoomBackup_RestoresAndProtectsCurrentData),
            Test("RoomBackup_RejectsInvalidData", P2RegressionTests.RoomBackup_RejectsInvalidData),
            Test("TaskHistory_SkipsMalformedJsonLines", P2RegressionTests.TaskHistory_SkipsMalformedJsonLines),
            Test("GenerationControl_CancelsAtCheckpoint", P2RegressionTests.GenerationControl_CancelsAtCheckpoint),
        };

        private static int Main(string[] args)
        {
            if (args.Length == 1 && args[0] == "--room-demo")
            {
                try
                {
                    RunRoomDemo(Console.Out);
                    return 0;
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("FAIL " + ex.Message);
                    return 1;
                }
            }
            if (args.Length > 0 && string.Equals(args[0], "--course-regression", StringComparison.OrdinalIgnoreCase))
            {
                return RunCourseRegression(args.Skip(1));
            }
            if (args.Length == 3 && string.Equals(args[0], "--seat-card-regression", StringComparison.OrdinalIgnoreCase))
            {
                return ArtifactRegressionRunner.CompareSeatCards(args[1], args[2]);
            }
            if ((args.Length == 3 || args.Length == 4) && string.Equals(args[0], "--visual-regression", StringComparison.OrdinalIgnoreCase))
            {
                var threshold = args.Length == 4
                    ? double.Parse(args[3], CultureInfo.InvariantCulture)
                    : 0.025;
                return ArtifactRegressionRunner.CompareRenderedPages(args[1], args[2], threshold);
            }
            if (args.Length == 5 && string.Equals(args[0], "--generate-signin-sample", StringComparison.OrdinalIgnoreCase))
            {
                return SignInSampleGenerator.Generate(args[1], args[2], args[3], args[4]);
            }
            if (args.Length == 5 && string.Equals(args[0], "--generate-daily-signin-sample", StringComparison.OrdinalIgnoreCase))
            {
                return SignInSampleGenerator.Generate(args[1], args[2], args[3], args[4], daily: true);
            }
            if (args.Length == 4 && string.Equals(args[0], "--manual-regression", StringComparison.OrdinalIgnoreCase))
            {
                return ManualSampleRegressionRunner.Run(args[1], args[2], args[3]);
            }
            if (args.Length == 4 && string.Equals(args[0], "--export-word-pdf", StringComparison.OrdinalIgnoreCase))
            {
                return LegacyWordPdfRunner.Export(args[1], args[2], args[3]);
            }

            var failures = new List<string>();
            foreach (var test in Tests)
            {
                try
                {
                    test.Value();
                    Console.WriteLine("PASS " + test.Key);
                }
                catch (Exception ex)
                {
                    failures.Add(test.Key + ": " + ex.Message);
                    Console.WriteLine("FAIL " + test.Key + " - " + ex.Message);
                }
            }

            Console.WriteLine();
            Console.WriteLine("Total: " + Tests.Count + ", Passed: " + (Tests.Count - failures.Count) + ", Failed: " + failures.Count);
            if (failures.Count == 0)
            {
                return 0;
            }

            foreach (var failure in failures)
            {
                Console.Error.WriteLine(failure);
            }
            return 1;
        }

        private static int RunCourseRegression(IEnumerable<string> paths)
        {
            var files = paths.Where(path => !string.IsNullOrWhiteSpace(path)).Select(Path.GetFullPath).ToList();
            if (files.Count == 0)
            {
                Console.Error.WriteLine("未提供课程表回归样本。");
                return 2;
            }

            var reader = new CourseScheduleReader(new ComCourseScheduleWorkbookReader());
            var failures = new List<string>();
            foreach (var file in files)
            {
                try
                {
                    var result = reader.Read(file);
                    if (result.Sessions.Count == 0 || result.Sessions.All(item => string.IsNullOrWhiteSpace(item.DateKey)))
                    {
                        throw new InvalidDataException("没有包含有效日期的课程记录。");
                    }
                    Console.WriteLine("PASS " + Path.GetFileName(file) + " - " + result.Sessions.Count + " 节课程");
                }
                catch (Exception ex)
                {
                    failures.Add(Path.GetFileName(file) + "：" + ex.Message);
                    Console.WriteLine("FAIL " + Path.GetFileName(file) + " - " + ex.Message);
                }
            }

            Console.WriteLine("课程样本：" + files.Count + "，通过：" + (files.Count - failures.Count) + "，失败：" + failures.Count);
            foreach (var failure in failures) Console.Error.WriteLine(failure);
            return failures.Count == 0 ? 0 : 1;
        }

        private static void WorkflowState_TracksSequentialReadiness()
        {
            var state = new TrainingWorkflowState
            {
                PersonnelFilePath = "people.xlsx",
                PersonnelCount = 30,
                CourseFilePath = "course.xlsx",
                CourseCount = 12,
                Campus = "示例甲校区"
            };

            Equal(true, state.PreparationComplete, "人员、课程和校区齐全后第一步应完成");
            state.SignInOutputPath = "class-signin.xlsx";
            state.ManualOutputPath = "class-manual.docx";
            state.SeatCardOutputPath = "class-seat-card.docx";
            Equal(true, state.SignInComplete, "签到表成品应标记第二步完成");
            Equal(true, state.ManualComplete, "手册成品应标记第三步完成");
            Equal(true, state.SeatCardComplete, "座位牌成品应标记第四步完成");
        }

        private static KeyValuePair<string, Action> Test(string name, Action action)
        {
            return new KeyValuePair<string, Action>(name, action);
        }

        private static void RoomAllocation_MixedGenderNeverShares()
        {
            var result = Allocate(
                new[]
                {
                    Student("1", "女甲", "女", "Double"), Student("2", "女乙", "女", "Double"),
                    Student("3", "男甲", "男", "Double"), Student("4", "男乙", "男", "Double")
                },
                new[] { DoubleRoom("1601", 16, 1), DoubleRoom("1602", 16, 2) });

            foreach (var room in result.Assignments.GroupBy(item => item.RoomNumber))
            {
                Equal(1, room.Select(item => item.Gender).Distinct().Count(), room.Key + " 出现混住");
            }
            Equal("1601", result.Assignments.First(item => item.Gender == "女").RoomNumber, "女生未优先使用第一间房");
        }

        private static void RoomAllocation_SingleRoomNeverHasTwoPeople()
        {
            var result = Allocate(
                new[] { Student("1", "甲", "男", "Single"), Student("2", "乙", "男", "Single") },
                new[] { SingleRoom("B601", 6, 1), DoubleRoom("A1601", 16, 1) });

            Equal(2, result.UsedRoomCount, "两名单住人员应使用两间房");
            Equal(1, result.Assignments.Count(item => item.RoomNumber == "B601"), "单人间不能入住两人");
            Equal(1, result.Assignments.Count(item => item.RoomNumber == "A1601"), "双人间应允许单人入住");
        }

        private static void RoomAllocation_OddDoubleGroupLeavesOneAlone()
        {
            var result = Allocate(
                new[]
                {
                    Student("1", "甲", "男", "Double"), Student("2", "乙", "男", "Double"),
                    Student("3", "丙", "男", "Double")
                },
                new[] { DoubleRoom("1601", 16, 1), DoubleRoom("1602", 16, 2) });

            Equal(2, result.Assignments.Count(item => item.RoomNumber == "1601"), "首间双人房应住两人");
            Equal(1, result.Assignments.Count(item => item.RoomNumber == "1602"), "奇数剩余人员应单住下一间双人房");
            Equal(1, result.EmptyBedCount, "奇数双人分配应空余一个床位");
        }

        private static void RoomAllocation_UsesPriorityThenHighFloor()
        {
            var preferredLowFloor = DoubleRoom("P301", 3, 1, 0, 1);
            var laterHighFloor = DoubleRoom("L1601", 16, 1, 1, 1);
            var preferredHighFloor = DoubleRoom("P601", 6, 1, 0, 1);
            var result = Allocate(
                new[] { Student("1", "甲", "女", "Double"), Student("2", "乙", "女", "Double") },
                new[] { preferredLowFloor, laterHighFloor, preferredHighFloor });

            Equal("P601", result.Assignments[0].RoomNumber, "应先按校区/楼栋优先级，再从高楼层分配");
        }

        private static void RoomAllocation_IgnoresLockedRooms()
        {
            var locked = DoubleRoom("1601", 16, 1);
            locked.IsLocked = true;
            var result = Allocate(
                new[] { Student("1", "甲", "男", "Double") },
                new[] { locked, DoubleRoom("1602", 16, 2) });
            Equal("1602", result.Assignments[0].RoomNumber, "锁定房间不应参与分配");
        }

        private static void RoomAllocation_RejectsInsufficientCapacity()
        {
            Throws<InvalidDataException>(() => Allocate(
                new[]
                {
                    Student("1", "甲", "男", "Double"), Student("2", "乙", "男", "Double"),
                    Student("3", "丙", "男", "Double")
                },
                new[] { DoubleRoom("1601", 16, 1) }), "可用房间不足");
        }

        private static void RunRoomDemo(TextWriter log)
        {
            var people = Enumerable.Range(1, 6)
                .Select(i => Student("P" + i, "学员" + i, i <= 3 ? "女" : "男", "Double"))
                .ToArray();
            var rooms = Enumerable.Range(1, 4).Select(i => DoubleRoom("30" + i, 3, i)).ToList();
            rooms.Single(r => r.RoomNumber == "304").IsLocked = true;
            var available = rooms.Where(r => !r.IsLocked).ToList();
            Equal(people.Length, available.Sum(r => r.Capacity), "案例要求可用床位数等于人数");
            log.WriteLine("虚构案例：{0} 人，{1} 间可用双人房，304 停用。", people.Length, available.Count);
            try
            {
                Allocate(people, rooms);
                throw new InvalidOperationException("房间不足时不应生成分配结果");
            }
            catch (InvalidDataException ex)
            {
                if (!ex.Message.Contains("需要 4 间双人房") || !ex.Message.Contains("当前只有 3 间")) throw;
                log.WriteLine("初核暂停：" + ex.Message);
            }

            log.WriteLine("模拟人工确认：增补 305，304 仍停用。");
            rooms.Add(DoubleRoom("305", 3, 5));
            var result = Allocate(people, rooms);
            var assignments = result.Assignments;
            Equal(true, people.Select(p => p.Key).OrderBy(k => k)
                .SequenceEqual(assignments.Select(a => a.StudentKey).OrderBy(k => k)), "名单有遗漏或重复");
            Equal(true, rooms.Where(r => !r.IsLocked).Select(r => r.RoomNumber).OrderBy(n => n)
                .SequenceEqual(assignments.Select(a => a.RoomNumber).Distinct().OrderBy(n => n)), "分配房号与可用房间不符");
            Equal(4, result.UsedRoomCount, "用房数不符");
            Equal(2, result.EmptyBedCount, "余床数不符");
            foreach (var room in assignments.GroupBy(a => a.RoomNumber).OrderBy(g => g.Key))
            {
                Equal(1, room.Select(a => a.Gender).Distinct().Count(), "分组不符");
                Equal(true, room.Count() <= 2, "超过双人房容量");
                log.WriteLine("{0}：{1}", room.Key, string.Join("、", room.Select(a => a.StudentKey)));
            }
            log.WriteLine("复核通过：{0} 人，使用 {1} 间，余 {2} 床。", assignments.Count, result.UsedRoomCount, result.EmptyBedCount);
        }

        private static void RoomAllocation_RejectsUnknownGender()
        {
            Throws<InvalidDataException>(() => Allocate(
                new[] { Student("1", "甲", string.Empty, "Double") },
                new[] { DoubleRoom("1601", 16, 1) }), "性别为空或无法识别");
        }

        private static void RoomAllocation_RejectsMixedCampuses()
        {
            var first = DoubleRoom("6101", 1, 1);
            first.Campus = "示例甲校区";
            var second = DoubleRoom("A1601", 16, 1);
            second.Campus = "示例乙校区";

            Throws<InvalidDataException>(() => Allocate(
                new[] { Student("1", "甲", "男", "Double") },
                new[] { first, second }), "一次只能使用一个校区");
        }

        private static void PersonnelMapping_UsesConfigurableAliases()
        {
            var headers = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase)
            {
                [PersonnelRecordMapper.NormalizeHeader("所属 单位")] = 4,
                [PersonnelRecordMapper.NormalizeHeader("岗位")] = 5
            };
            Equal(4, PersonnelRecordMapper.FindColumn(headers, new[] { "单位", "所属单位" }), "应按配置别名找到单位列");
            Equal(5, PersonnelRecordMapper.FindColumn(headers, new[] { "职务", "岗位" }), "应按配置别名找到职务列");
        }

        private static void PersonnelMapping_PrefersUnitWhenSeparated()
        {
            var definition = new PersonnelMappingDefinition { LeaderSuffix = "（领队）" };
            var value = PersonnelRecordMapper.ComposePosition("某市公安局", "支队长", string.Empty, definition);
            Equal("某市公安局", value, "单位和职务分开时只应保留单位");
        }

        private static void PersonnelMapping_UsesPositionWhenUnitMissing()
        {
            var definition = new PersonnelMappingDefinition { LeaderSuffix = "（领队）" };
            var value = PersonnelRecordMapper.ComposePosition(string.Empty, "支队长", string.Empty, definition);
            Equal("支队长", value, "名单没有单位时应使用职务作为缺省值");
        }

        private static void PersonnelMapping_RequiresIgnoredPositionConfirmation()
        {
            Equal(true,
                PersonnelRecordMapper.RequiresIgnoredPositionConfirmation("某市公安局", "支队长"),
                "忽略独立职务前必须人工确认");
            Equal(false,
                PersonnelRecordMapper.RequiresIgnoredPositionConfirmation("某市公安局", string.Empty),
                "没有具体职务时不应要求确认");
        }

        private static void PersonnelMapping_AppendsLeaderOnce()
        {
            var definition = new PersonnelMappingDefinition { LeaderSuffix = "（领队）" };
            Equal("某市公安局（领队）",
                PersonnelRecordMapper.ComposePosition("某市公安局", string.Empty, "是", definition),
                "领队后缀应追加");
            Equal("某市公安局（领队）",
                PersonnelRecordMapper.ComposePosition("某市公安局（领队）", string.Empty, "是", definition),
                "领队后缀不能重复追加");
        }

        private static RoomAllocationResult Allocate(
            IEnumerable<RoomAllocationStudent> students,
            IEnumerable<RoomAllocationRoom> rooms)
        {
            return new RoomAllocationService().Allocate(students, rooms);
        }

        private static RoomAllocationStudent Student(string key, string name, string gender, string preference)
        {
            return new RoomAllocationStudent { Key = key, Name = name, Gender = gender, RoomPreference = preference };
        }

        private static RoomAllocationRoom SingleRoom(string number, int floor, int index)
        {
            return new RoomAllocationRoom
            {
                RoomNumber = number, Campus = "校区", BuildingName = "单人楼", CampusPriority = 0,
                BuildingPriority = 0, FloorNumber = floor, RoomIndex = index, Capacity = 1, IsSingle = true
            };
        }

        private static RoomAllocationRoom DoubleRoom(
            string number,
            int floor,
            int index,
            int campusPriority = 0,
            int buildingPriority = 0)
        {
            return new RoomAllocationRoom
            {
                RoomNumber = number, Campus = "校区", BuildingName = buildingPriority.ToString(),
                CampusPriority = campusPriority, BuildingPriority = buildingPriority, FloorNumber = floor,
                RoomIndex = index, Capacity = 2, IsSingle = false
            };
        }

        private static void Equal<T>(T expected, T actual, string message)
        {
            if (!EqualityComparer<T>.Default.Equals(expected, actual))
            {
                throw new InvalidOperationException(message + "。预期：" + expected + "，实际：" + actual);
            }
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
