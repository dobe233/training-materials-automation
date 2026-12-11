using System;
using System.Runtime.Serialization;

namespace ExcelTemplateAutomationTool.Core.Models
{
    [DataContract]
    public sealed class TaskHistory
    {
        [DataMember]
        public string Id { get; set; }

        [DataMember]
        public string TemplateId { get; set; }

        [DataMember(EmitDefaultValue = false)]
        public string TaskType { get; set; }

        [DataMember(EmitDefaultValue = false)]
        public string InputFile { get; set; }

        [DataMember]
        public DateTime StartTime { get; set; }

        [DataMember]
        public DateTime? EndTime { get; set; }

        [DataMember]
        public string Status { get; set; }

        [DataMember]
        public string OutputFile { get; set; }

        [DataMember]
        public string PdfFile { get; set; }

        [DataMember]
        public string ErrorMessage { get; set; }

        public string TaskTypeDisplay
        {
            get
            {
                if (!string.IsNullOrWhiteSpace(TaskType)) return TaskType;
                var id = TemplateId ?? string.Empty;
                if (id.IndexOf("seat", StringComparison.OrdinalIgnoreCase) >= 0) return "座位牌";
                if (id.IndexOf("manual", StringComparison.OrdinalIgnoreCase) >= 0) return "学员手册";
                return "签到表";
            }
        }

        public string StatusDisplay
        {
            get
            {
                if (string.Equals(Status, "Success", StringComparison.OrdinalIgnoreCase)) return "成功";
                if (string.Equals(Status, "Cancelled", StringComparison.OrdinalIgnoreCase)) return "已取消";
                if (string.Equals(Status, "Failed", StringComparison.OrdinalIgnoreCase)) return "失败";
                return Status ?? string.Empty;
            }
        }

        public string InputFileDisplay => string.IsNullOrWhiteSpace(InputFile) ? "-" : InputFile;

        public string OutputFileDisplay => string.IsNullOrWhiteSpace(OutputFile) ? "-" : OutputFile;
    }
}
