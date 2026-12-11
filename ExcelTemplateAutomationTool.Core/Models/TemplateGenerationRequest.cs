using System.Collections.Generic;
using System;
using System.Threading;

namespace ExcelTemplateAutomationTool.Core.Models
{
    public sealed class TemplateGenerationRequest
    {
        public TemplateDefinition Template { get; set; }

        public string TemplateRootPath { get; set; }

        public string OutputDirectory { get; set; }

        public string OutputFileName { get; set; }

        public bool ExportPdf { get; set; }
        public IList<SignInDay> SignInDays { get; set; }


        public OutputConflictPolicy OutputConflictPolicy { get; set; } = OutputConflictPolicy.AutoNumber;

        public CancellationToken CancellationToken { get; set; }

        public Action<GenerationProgress> Progress { get; set; }

        public Dictionary<string, object> FieldValues { get; } = new Dictionary<string, object>();

        public Dictionary<string, List<Dictionary<string, object>>> TableValues { get; } =
            new Dictionary<string, List<Dictionary<string, object>>>();
    }
}
