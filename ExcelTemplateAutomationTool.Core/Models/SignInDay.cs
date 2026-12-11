using System;
using System.Collections.Generic;

namespace ExcelTemplateAutomationTool.Core.Models
{
    public sealed class SignInDay
    {
        public DateTime Date { get; set; }
        public bool Morning { get; set; } = true;
        public bool Afternoon { get; set; } = true;
        public bool Evening { get; set; }

        public IEnumerable<string> GetPeriods()
        {
            if (Morning) yield return "上午";
            if (Afternoon) yield return "下午";
            if (Evening) yield return "晚上";
        }
    }
}
