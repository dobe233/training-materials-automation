using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using ExcelTemplateAutomationTool.Config.TemplateConfig;
using ExcelTemplateAutomationTool.Core.IO;
using ExcelTemplateAutomationTool.Core.Models;
using ExcelTemplateAutomationTool.Data.Repository;

namespace ExcelTemplateAutomationTool.Tests
{
    internal static class P2RegressionTests
    {
        public static void OutputVersion_AutoNumbersAcrossExtensions()
        {
            WithTemporaryDirectory(directory =>
            {
                File.WriteAllText(Path.Combine(directory, "培训班签到表.xlsx"), "first");
                var name = OutputVersionManager.ResolveBaseName(
                    directory,
                    "培训班签到表",
                    new[] { ".xlsx", ".pdf" },
                    OutputConflictPolicy.AutoNumber);
                Equal("培训班签到表（2）", name, "存在任一同名成品时应自动编号");
            });
        }

        public static void OutputVersion_ArchivesExistingFiles()
        {
            WithTemporaryDirectory(directory =>
            {
                var original = Path.Combine(directory, "培训班学员手册.docx");
                File.WriteAllText(original, "old-content");
                OutputVersionManager.ArchiveExistingFiles(directory, "培训班学员手册", new[] { ".docx", ".pdf" });

                var archived = Directory.GetFiles(Path.Combine(directory, "历史版本"), "*.docx");
                Equal(1, archived.Length, "应保留一个历史版本");
                Equal("old-content", File.ReadAllText(archived[0]), "历史版本内容必须与旧文件一致");
            });
        }

        public static void AppSettings_RoundTrips()
        {
            WithTemporaryDirectory(directory =>
            {
                var path = Path.Combine(directory, "app-settings.json");
                var repository = new FileAppSettingsRepository(path);
                repository.Save(new ApplicationSettings
                {
                    OutputConflictPolicy = OutputConflictPolicy.ArchiveExisting.ToString(),
                    UseSoftwareRendering = false
                });

                var loaded = repository.Load();
                Equal(OutputConflictPolicy.ArchiveExisting.ToString(), loaded.OutputConflictPolicy, "输出版本策略应持久化");
                Equal(false, loaded.UseSoftwareRendering, "渲染模式应持久化");
            });
        }

        public static void RoomPlan_RoundTripsAndDeletes()
        {
            WithTemporaryDirectory(directory =>
            {
                var repository = new FileRoomSelectionPlanRepository(directory);
                repository.Save(new RoomSelectionPlan
                {
                    Name = "测试班",
                    Campus = "示例乙校区",
                    SelectedRoomKeys = new List<string> { "示例乙校区|A栋|A1601" },
                    LockedRoomKeys = new List<string> { "示例乙校区|A栋|A1602" },
                    BuildingPriorities = new List<BuildingPrioritySetting>
                    {
                        new BuildingPrioritySetting { BuildingName = "A栋", Priority = 1 }
                    }
                });

                var loaded = repository.GetAll().Single();
                Equal("测试班", loaded.Name, "方案名称应恢复");
                Equal("示例乙校区|A栋|A1601", loaded.SelectedRoomKeys.Single(), "勾选房间应恢复");
                Equal("示例乙校区|A栋|A1602", loaded.LockedRoomKeys.Single(), "锁定房间应恢复");
                Equal(1, loaded.BuildingPriorities.Single().Priority, "楼栋优先级应恢复");

                repository.Delete("测试班");
                Equal(0, repository.GetAll().Count, "方案应可删除");
            });
        }

        public static void RoomBackup_RestoresAndProtectsCurrentData()
        {
            WithTemporaryDirectory(directory =>
            {
                var active = Path.Combine(directory, "building_rooms.csv");
                var exported = Path.Combine(directory, "exported.csv");
                var backups = Path.Combine(directory, "backups");
                var repository = new CsvBuildingRoomRepository(active);
                repository.SaveAll(new[] { Room("6101") });

                var service = new BuildingRoomBackupService(active, backups);
                service.Export(exported);
                repository.SaveAll(new[] { Room("6102") });
                var protectedFile = service.Restore(exported);

                Equal("6101", repository.GetAll().Single().RoomNumber, "应恢复选定备份");
                Equal(true, File.Exists(protectedFile), "恢复前应自动备份当前数据");
                Equal("6102", new CsvBuildingRoomRepository(protectedFile).GetAll().Single().RoomNumber, "自动备份应保存恢复前内容");
            });
        }

        public static void RoomBackup_RejectsInvalidData()
        {
            Throws<InvalidDataException>(() => BuildingRoomBackupService.Validate(new[]
            {
                new BuildingRoom { Campus = "示例甲校区", BuildingName = "示例甲栋", RoomNumber = "6101", Beds = 3 }
            }), "床位数不合法");
        }

        public static void TaskHistory_SkipsMalformedJsonLines()
        {
            WithTemporaryDirectory(directory =>
            {
                var path = Path.Combine(directory, "TaskHistory.jsonl");
                var repository = new FileTaskHistoryRepository(path);
                repository.Add(new TaskHistory { Id = "valid", TaskType = "签到表", StartTime = DateTime.Now, Status = "Success" });
                File.AppendAllText(path, "{broken-json" + Environment.NewLine);

                var recent = repository.GetRecent(10);
                Equal(1, recent.Count, "损坏历史行应被跳过");
                Equal("valid", recent[0].Id, "有效历史记录应继续显示");
            });
        }

        public static void GenerationControl_CancelsAtCheckpoint()
        {
            var source = new CancellationTokenSource();
            source.Cancel();
            Throws<OperationCanceledException>(
                () => GenerationControl.Checkpoint(source.Token, null, 50, "安全取消点"),
                string.Empty);
        }

        private static BuildingRoom Room(string number)
        {
            return new BuildingRoom
            {
                Id = 1,
                Campus = "示例甲校区",
                BuildingName = "示例甲栋",
                RoomNumber = number,
                Floor = "一楼",
                RoomIndex = 1,
                RoomType = "双人间",
                Beds = 2
            };
        }

        private static string FindProjectRoot()
        {
            var directory = new DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory);
            while (directory != null && !File.Exists(Path.Combine(directory.FullName, "ExcelTemplateAutomationTool.sln")))
            {
                directory = directory.Parent;
            }
            if (directory == null) throw new DirectoryNotFoundException("无法定位解决方案根目录。");
            return directory.FullName;
        }

        private static void WithTemporaryDirectory(Action<string> action)
        {
            var directory = Path.Combine(Path.GetTempPath(), "ExcelTemplateAutomationTool-P2-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);
            try
            {
                action(directory);
            }
            finally
            {
                if (Directory.Exists(directory)) Directory.Delete(directory, true);
            }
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
