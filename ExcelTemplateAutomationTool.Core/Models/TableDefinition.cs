using System.Collections.Generic;
using System.Runtime.Serialization;

namespace ExcelTemplateAutomationTool.Core.Models
{
    [DataContract]
    public sealed class TableDefinition
    {
        [DataMember]
        public string Name { get; set; }

        [DataMember]
        public string Start { get; set; }

        [DataMember]
        public int TemplateRows { get; set; }

        [DataMember]
        public List<TableColumnDefinition> Columns { get; set; } = new List<TableColumnDefinition>();
    }
}
