using System.Collections.Generic;
using ExcelTemplateAutomationTool.Core.Interfaces;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Word.Readers
{
    public sealed class EmptyDutyRosterReader : IDutyRosterReader
    {
        public IList<DutyAssignment> Read(string path)
        {
            return new List<DutyAssignment>();
        }
    }
}
