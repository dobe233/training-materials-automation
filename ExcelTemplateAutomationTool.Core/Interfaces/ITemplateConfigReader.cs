using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Core.Interfaces
{
    public interface ITemplateConfigReader
    {
        TemplateDefinition Read(string configPath);
    }
}
