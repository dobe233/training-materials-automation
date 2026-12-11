using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.UI.ViewModels
{
    public sealed class FieldInputViewModel : ObservableObject
    {
        private object _value;

        public FieldInputViewModel(FieldDefinition definition)
        {
            Definition = definition;
        }

        public FieldDefinition Definition { get; }

        public string Name => Definition.Name;

        public string Type => Definition.Type;

        public bool Required => Definition.Required;

        public object Value
        {
            get => _value;
            set => SetProperty(ref _value, value);
        }
    }
}
