using System.Collections.Generic;
using System.Linq;

namespace ExcelTemplateAutomationTool.Core.Models
{
    public sealed class TemplateValidationResult
    {
        public bool IsValid => Errors.Count == 0;

        public IList<string> Errors { get; } = new List<string>();

        public IList<string> Warnings { get; } = new List<string>();

        public override string ToString()
        {
            if (IsValid)
            {
                return Warnings.Count == 0
                    ? "模板检查通过。"
                    : "模板检查通过，警告：" + string.Join("; ", Warnings);
            }

            return "模板检查失败：" + string.Join("; ", Errors.Concat(Warnings));
        }
    }
}
