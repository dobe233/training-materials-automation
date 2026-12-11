using System.Collections.Generic;
using System.Runtime.Serialization;

namespace ExcelTemplateAutomationTool.Core.Models
{
    [DataContract]
    public sealed class TemplateDefinition
    {
        [DataMember]
        public string TemplateId { get; set; }

        [DataMember]
        public string Name { get; set; }

        [DataMember]
        public string Version { get; set; }

        [DataMember]
        public string File { get; set; }

        [DataMember]
        public List<FieldDefinition> Fields { get; set; } = new List<FieldDefinition>();

        [DataMember]
        public List<TableDefinition> Tables { get; set; } = new List<TableDefinition>();

        [DataMember]
        public WorksheetLayoutDefinition WorksheetLayout { get; set; }
    }
}
