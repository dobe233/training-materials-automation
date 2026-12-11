using System;
using System.Collections.Generic;
using System.Runtime.Serialization;

namespace ExcelTemplateAutomationTool.Core.Models
{
    [DataContract]
    public sealed class RoomSelectionPlan
    {
        [DataMember]
        public string Name { get; set; }

        [DataMember]
        public string Campus { get; set; }

        [DataMember]
        public DateTime UpdatedTime { get; set; }

        [DataMember]
        public IList<string> SelectedRoomKeys { get; set; } = new List<string>();

        [DataMember]
        public IList<string> LockedRoomKeys { get; set; } = new List<string>();

        [DataMember]
        public IList<BuildingPrioritySetting> BuildingPriorities { get; set; } = new List<BuildingPrioritySetting>();
    }

    [DataContract]
    public sealed class BuildingPrioritySetting
    {
        [DataMember]
        public string BuildingName { get; set; }

        [DataMember]
        public int Priority { get; set; }
    }
}
