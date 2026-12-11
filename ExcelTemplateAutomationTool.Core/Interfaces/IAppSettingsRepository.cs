using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Core.Interfaces
{
    public interface IAppSettingsRepository
    {
        ApplicationSettings Load();

        void Save(ApplicationSettings settings);
    }
}
