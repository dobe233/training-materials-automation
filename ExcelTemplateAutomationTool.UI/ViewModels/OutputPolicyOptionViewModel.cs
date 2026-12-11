using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.UI.ViewModels
{
    public sealed class OutputPolicyOptionViewModel
    {
        public OutputPolicyOptionViewModel(OutputConflictPolicy value, string displayName, string description)
        {
            Value = value;
            DisplayName = displayName;
            Description = description;
        }

        public OutputConflictPolicy Value { get; }

        public string DisplayName { get; }

        public string Description { get; }

        public override string ToString()
        {
            return DisplayName;
        }
    }
}
