using System.Runtime.Serialization;

namespace ExcelTemplateAutomationTool.Core.Models
{
    [DataContract]
    public sealed class FieldDefinition
    {
        [DataMember]
        public string Name { get; set; }

        [DataMember]
        public string Type { get; set; }

        [DataMember]
        public string Target { get; set; }

        [DataMember]
        public bool Required { get; set; }

        [DataMember]
        public string Format { get; set; }

        [DataMember]
        public string Options { get; set; }

        [DataMember]
        public bool? WrapText { get; set; }
    }
}
