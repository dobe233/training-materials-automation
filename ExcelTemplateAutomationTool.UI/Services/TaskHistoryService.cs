using System;
using System.Collections.Generic;
using ExcelTemplateAutomationTool.Core.Interfaces;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.UI.Services
{
    public sealed class TaskHistoryService
    {
        private readonly ITaskHistoryRepository _repository;

        public TaskHistoryService(ITaskHistoryRepository repository)
        {
            _repository = repository ?? throw new ArgumentNullException(nameof(repository));
        }

        public event EventHandler Changed;

        public void Add(TaskHistory history)
        {
            _repository.Add(history);
            Changed?.Invoke(this, EventArgs.Empty);
        }

        public IList<TaskHistory> GetRecent(int count)
        {
            return _repository.GetRecent(count);
        }
    }
}
