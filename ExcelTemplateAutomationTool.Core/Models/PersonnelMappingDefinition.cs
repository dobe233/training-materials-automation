using System.Collections.Generic;
using System.Runtime.Serialization;

namespace ExcelTemplateAutomationTool.Core.Models
{
    [DataContract]
    public sealed class PersonnelMappingDefinition
    {
        [DataMember]
        public IList<string> NameHeaders { get; set; } = new List<string>();

        [DataMember]
        public IList<string> GenderHeaders { get; set; } = new List<string>();

        [DataMember]
        public IList<string> UnitHeaders { get; set; } = new List<string>();

        [DataMember]
        public IList<string> PositionHeaders { get; set; } = new List<string>();

        [DataMember]
        public IList<string> PhoneHeaders { get; set; } = new List<string>();

        [DataMember]
        public IList<string> LeaderHeaders { get; set; } = new List<string>();

        [DataMember]
        public IList<string> RoomPreferenceHeaders { get; set; } = new List<string>();

        [DataMember]
        public string LeaderSuffix { get; set; } = "（领队）";
    }
}
