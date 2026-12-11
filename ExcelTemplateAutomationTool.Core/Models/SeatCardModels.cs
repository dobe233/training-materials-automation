using System.Collections.Generic;
using System.Runtime.Serialization;
using System;
using System.Threading;

namespace ExcelTemplateAutomationTool.Core.Models
{
    [DataContract]
    public sealed class SeatCardTemplateDefinition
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
        public string OutputSuffix { get; set; }

        [DataMember]
        public string StaffMarker { get; set; }

        [DataMember]
        public bool PreserveNameWhitespace { get; set; }

        [DataMember]
        public bool SkipBlankRows { get; set; }
    }

    public sealed class SeatCardGenerationRequest
    {
        public SeatCardTemplateDefinition Template { get; set; }

        public string TemplatePath { get; set; }

        public string OutputDirectory { get; set; }

        public string LogDirectory { get; set; }

        public string OutputFileName { get; set; }

        public OutputConflictPolicy OutputConflictPolicy { get; set; } = OutputConflictPolicy.AutoNumber;

        public CancellationToken CancellationToken { get; set; }

        public Action<GenerationProgress> Progress { get; set; }

        public IList<ManualPerson> People { get; set; } = new List<ManualPerson>();
    }

    public sealed class SeatCardGenerationResult
    {
        public bool Success { get; set; }

        public bool Cancelled { get; set; }

        public string OutputFile { get; set; }

        public string ErrorMessage { get; set; }

        public int GeneratedCount { get; set; }

        public int PageCount { get; set; }
    }
}
