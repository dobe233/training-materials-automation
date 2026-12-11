using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.Data;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.UI.ViewModels
{
    public sealed class TableInputViewModel : ObservableObject
    {
        public TableInputViewModel(TableDefinition definition)
        {
            Definition = definition;
            Data = new DataTable(definition.Name);
            foreach (var column in definition.Columns)
            {
                Data.Columns.Add(column.Name, typeof(string));
            }

            if (!Data.Columns.Contains("RoomPreference"))
            {
                Data.Columns.Add("RoomPreference", typeof(string));
            }

            Data.Rows.Add(Data.NewRow());
        }

        public TableDefinition Definition { get; }

        public string Name => Definition.Name;

        public DataTable Data { get; }

        public void AddRow()
        {
            Data.Rows.Add(Data.NewRow());
        }
    }
}
