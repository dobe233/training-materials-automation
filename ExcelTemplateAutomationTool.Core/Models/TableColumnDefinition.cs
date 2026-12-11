using System.Runtime.Serialization;

namespace ExcelTemplateAutomationTool.Core.Models
{
    [DataContract]
    public sealed class TableColumnDefinition
    {
        [DataMember]
        public string Name { get; set; }

        [DataMember]
        public string Target { get; set; }

        [DataMember]
        public int Offset { get; set; }

        [DataMember]
        public double Width { get; set; }

        [DataMember]
        public string FontName { get; set; }

        [DataMember]
        public double FontSize { get; set; }

        [DataMember]
        public string NonNumericFontName { get; set; }

        [DataMember]
        public double NonNumericFontSize { get; set; }
    }
}
