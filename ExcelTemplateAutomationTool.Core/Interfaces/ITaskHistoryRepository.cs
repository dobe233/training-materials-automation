using System.Collections.Generic;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Core.Interfaces
{
    public interface ITaskHistoryRepository
    {
        void Add(TaskHistory history);

        IList<TaskHistory> GetRecent(int count);
    }
}
