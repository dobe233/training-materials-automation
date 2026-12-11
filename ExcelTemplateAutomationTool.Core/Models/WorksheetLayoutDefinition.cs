using System.Runtime.Serialization;

namespace ExcelTemplateAutomationTool.Core.Models
{
    [DataContract]
    public sealed class WorksheetLayoutDefinition
    {
        [DataMember]
        public int WorksheetIndex { get; set; } = 1;

        [DataMember]
        public int PrintZoom { get; set; }

        [DataMember]
        public bool FitToOnePageWide { get; set; }

        [DataMember]
        public bool ExportOnlyTargetWorksheet { get; set; }

        [DataMember]
        public bool KeepOnlyTargetWorksheet { get; set; }

        [DataMember]
        public bool LimitPrintAreaToData { get; set; }
    }
}
