using System.Collections.Generic;

namespace ExcelTemplateAutomationTool.Core.Models
{
    public sealed class RoomAllocationStudent
    {
        public string Key { get; set; }

        public string Name { get; set; }

        public string Gender { get; set; }

        public string RoomPreference { get; set; }
    }

    public sealed class RoomAllocationRoom
    {
        public string RoomNumber { get; set; }

        public string Campus { get; set; }

        public string BuildingName { get; set; }

        public int CampusPriority { get; set; }

        public int BuildingPriority { get; set; }

        public int FloorNumber { get; set; }

        public int RoomIndex { get; set; }

        public int Capacity { get; set; }

        public bool IsSingle { get; set; }

        public bool IsLocked { get; set; }
    }

    public sealed class RoomAssignment
    {
        public string StudentKey { get; set; }

        public string StudentName { get; set; }

        public string Gender { get; set; }

        public string RoomPreference { get; set; }

        public string RoomNumber { get; set; }

        public string Campus { get; set; }

        public string BuildingName { get; set; }

        public int RoomCapacity { get; set; }
    }

    public sealed class RoomAllocationResult
    {
        public IList<RoomAssignment> Assignments { get; } = new List<RoomAssignment>();

        public int StudentCount => Assignments.Count;

        public int UsedRoomCount { get; set; }

        public int EmptyBedCount { get; set; }

        public int SinglePersonInDoubleRoomCount { get; set; }
    }
}
