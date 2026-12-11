using System.Collections.Generic;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Core.Interfaces
{
    public interface IRoomSelectionPlanRepository
    {
        IList<RoomSelectionPlan> GetAll();

        void Save(RoomSelectionPlan plan);

        void Delete(string name);
    }
}
