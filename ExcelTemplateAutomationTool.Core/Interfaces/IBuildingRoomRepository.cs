using System.Collections.Generic;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Core.Interfaces
{
    public interface IBuildingRoomRepository
    {
        IList<BuildingRoom> GetAll();

        void SaveAll(IEnumerable<BuildingRoom> rooms);
    }
}
