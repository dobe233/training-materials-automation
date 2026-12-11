using System;
using ExcelTemplateAutomationTool.Core.Interfaces;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.UI.Services
{
    public sealed class ApplicationSettingsService
    {
        private readonly IAppSettingsRepository _repository;

        public ApplicationSettingsService(IAppSettingsRepository repository)
        {
            _repository = repository ?? throw new ArgumentNullException(nameof(repository));
            Current = _repository.Load() ?? new ApplicationSettings();
        }

        public ApplicationSettings Current { get; }

        public event EventHandler Changed;

        public OutputConflictPolicy OutputConflictPolicy
        {
            get
            {
                OutputConflictPolicy policy;
                return Enum.TryParse(Current.OutputConflictPolicy, true, out policy)
                    ? policy
                    : OutputConflictPolicy.AutoNumber;
            }
            set
            {
                Current.OutputConflictPolicy = value.ToString();
                Save();
            }
        }

        public bool UseSoftwareRendering
        {
            get => Current.UseSoftwareRendering;
            set
            {
                Current.UseSoftwareRendering = value;
                Save();
            }
        }

        private void Save()
        {
            _repository.Save(Current);
            Changed?.Invoke(this, EventArgs.Empty);
        }
    }
}
