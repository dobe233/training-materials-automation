using System;
using System.Collections.Generic;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Core.Interfaces
{
    public interface IExcelEngine : IDisposable
    {
        bool OpenTemplate(string templatePath);

        bool ValidateNamedRanges(IList<string> rangeNames);

        bool ApplyWorksheetLayout(WorksheetLayoutDefinition layout);

        bool WriteNamedRange(string rangeName, object value, FieldDefinition field);

        bool WriteTable(string startRangeName, int templateRows, IList<IDictionary<string, object>> rows, IList<TableColumnDefinition> columns);

        bool ExportPdf(string outputPath, bool overwrite);

        bool SaveAs(string outputPath, bool overwrite);

        void Close();
    }
}
