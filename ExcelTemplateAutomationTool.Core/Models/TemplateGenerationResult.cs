namespace ExcelTemplateAutomationTool.Core.Models
{
    public sealed class TemplateGenerationResult
    {
        public bool Success { get; set; }

        public bool Cancelled { get; set; }

        public string OutputFile { get; set; }

        public string PdfFile { get; set; }

        public string ErrorMessage { get; set; }
    }
}
