using System.IO;

namespace ExcelTemplateAutomationTool.Excel.OpenXmlEngine
{
    public sealed class OpenXmlTemplateInspector
    {
        public bool CanInspect(string templatePath)
        {
            return File.Exists(templatePath)
                   && Path.GetExtension(templatePath).ToLowerInvariant() == ".xlsx";
        }
    }
}
