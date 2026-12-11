using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ExcelTemplateAutomationTool.Config.AppConfig;
using ExcelTemplateAutomationTool.Core.IO;
using ExcelTemplateAutomationTool.Data.Repository;

namespace ExcelTemplateAutomationTool.UI.Services
{
    public static class AppServices
    {
        static AppServices()
        {
            Paths = new AppPaths(AppDomain.CurrentDomain.BaseDirectory);
            AppLogger.Initialize(Paths.LogsDirectory);
            MigrateDevelopmentTaskHistory(Paths);
            GenerationGate = new GenerationCooldownGate(Paths.GenerationStateFile, TimeSpan.FromMinutes(2));
            Settings = new ApplicationSettingsService(new FileAppSettingsRepository(Paths.AppSettingsFile));
            TaskHistory = new TaskHistoryService(new FileTaskHistoryRepository(Paths.TaskHistoryFile));
        }

        public static AppPaths Paths { get; }

        public static GenerationCooldownGate GenerationGate { get; }

        public static ApplicationSettingsService Settings { get; }

        public static TaskHistoryService TaskHistory { get; }

        private static void MigrateDevelopmentTaskHistory(AppPaths paths)
        {
            try
            {
                var directory = new DirectoryInfo(paths.BaseDirectory);
                while (directory != null && !File.Exists(Path.Combine(directory.FullName, "ExcelTemplateAutomationTool.sln")))
                {
                    directory = directory.Parent;
                }

                if (directory == null)
                {
                    return;
                }

                var legacyFile = Path.Combine(directory.FullName, "Data", "TaskHistory.jsonl");
                if (!File.Exists(legacyFile) ||
                    string.Equals(Path.GetFullPath(legacyFile), Path.GetFullPath(paths.TaskHistoryFile), StringComparison.OrdinalIgnoreCase))
                {
                    return;
                }

                var lines = new List<string>();
                lines.AddRange(File.ReadAllLines(legacyFile).Where(line => !string.IsNullOrWhiteSpace(line)));
                if (File.Exists(paths.TaskHistoryFile))
                {
                    lines.AddRange(File.ReadAllLines(paths.TaskHistoryFile).Where(line => !string.IsNullOrWhiteSpace(line)));
                }

                var mergedLines = lines.Distinct(StringComparer.Ordinal).ToArray();
                var temporaryFile = Path.Combine(paths.DataDirectory, ".task-history-migration." + Guid.NewGuid().ToString("N") + ".tmp");
                File.WriteAllLines(temporaryFile, mergedLines);
                SafeFilePromoter.Promote(temporaryFile, paths.TaskHistoryFile);
            }
            catch
            {
                // History migration must not prevent the application from starting.
            }
        }
    }
}
