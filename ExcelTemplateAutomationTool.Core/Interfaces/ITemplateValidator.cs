using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Core.Interfaces
{
    public interface ITemplateValidator
    {
        TemplateValidationResult Validate(TemplateDefinition template, string templateRootPath);
    }
}
