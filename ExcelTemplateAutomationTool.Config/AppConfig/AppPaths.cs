using System;
using System.IO;

namespace ExcelTemplateAutomationTool.Config.AppConfig
{
    public sealed class AppPaths
    {
        public AppPaths(string baseDirectory)
        {
            BaseDirectory = Path.GetFullPath(baseDirectory ?? AppDomain.CurrentDomain.BaseDirectory);
            TemplatesDirectory = Path.Combine(BaseDirectory, "Templates");
            DataDirectory = Path.Combine(BaseDirectory, "Data");
            LogsDirectory = Path.Combine(BaseDirectory, "Logs");
            OutputDirectory = ResolveOutputDirectory(BaseDirectory);
            TaskHistoryFile = Path.Combine(DataDirectory, "TaskHistory.jsonl");
            BuildingRoomsFile = Path.Combine(DataDirectory, "building_rooms.csv");
            GenerationStateFile = Path.Combine(DataDirectory, "generation-state.txt");
            AppSettingsFile = Path.Combine(DataDirectory, "app-settings.json");
            RoomPlansDirectory = Path.Combine(DataDirectory, "RoomPlans");
            RoomBackupsDirectory = Path.Combine(DataDirectory, "Backups");

            Directory.CreateDirectory(DataDirectory);
            Directory.CreateDirectory(LogsDirectory);
            Directory.CreateDirectory(OutputDirectory);
        }

        public string BaseDirectory { get; }

        public string TemplatesDirectory { get; }

        public string DataDirectory { get; }

        public string LogsDirectory { get; }

        public string OutputDirectory { get; }

        public string TaskHistoryFile { get; }

        public string BuildingRoomsFile { get; }

        public string GenerationStateFile { get; }

        public string AppSettingsFile { get; }

        public string RoomPlansDirectory { get; }

        public string RoomBackupsDirectory { get; }

        public string SignInTemplateDirectory => Path.Combine(TemplatesDirectory, "SignIn");

        public string SeatCardTemplateDirectory => Path.Combine(TemplatesDirectory, "SeatCard");

        public string CampusBManualTemplateDirectory => Path.Combine(TemplatesDirectory, "Manual", "CampusB");

        public string CampusAManualTemplateDirectory => Path.Combine(TemplatesDirectory, "Manual", "CampusA");

        private static string ResolveOutputDirectory(string baseDirectory)
        {
            return Path.Combine(Path.GetFullPath(baseDirectory), "自动化生成成品");
        }
    }
}
