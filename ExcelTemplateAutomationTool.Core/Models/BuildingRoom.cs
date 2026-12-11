namespace ExcelTemplateAutomationTool.Core.Models
{
    public sealed class BuildingRoom
    {
        public int Id { get; set; }

        public string BuildingName { get; set; }

        public string Campus { get; set; }

        public string FormerName { get; set; }

        public string SourceFile { get; set; }

        public string RoomNumber { get; set; }

        public string Floor { get; set; }

        public int RoomIndex { get; set; }

        public string RoomType { get; set; }

        public int Beds { get; set; }

        public bool IsLocked { get; set; }

        public string Notes { get; set; }
    }
}
