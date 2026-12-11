using System.Runtime.Serialization;

namespace ExcelTemplateAutomationTool.Core.Models
{
    public enum OutputConflictPolicy
    {
        AutoNumber,
        Overwrite,
        ArchiveExisting
    }

    [DataContract]
    public sealed class ApplicationSettings
    {
        [DataMember]
        public string OutputConflictPolicy { get; set; } = "AutoNumber";

        [DataMember]
        public bool UseSoftwareRendering { get; set; } = true;
    }
}
