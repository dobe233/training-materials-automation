using System;
using System.IO;
using ExcelTemplateAutomationTool.Core.Interfaces;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Word.Readers
{
    public sealed class CourseScheduleReader : ICourseScheduleReader
    {
        private readonly ICourseScheduleReader _docxReader;
        private readonly ICourseScheduleReader _docReader;
        private readonly ICourseScheduleReader _spreadsheetReader;

        public CourseScheduleReader(ICourseScheduleReader spreadsheetReader = null)
        {
            _docxReader = new DocxCourseScheduleReader();
            _docReader = new LegacyDocCourseScheduleReader(_docxReader);
            _spreadsheetReader = spreadsheetReader;
        }

        public CourseScheduleData Read(string path)
        {
            var extension = Path.GetExtension(path ?? string.Empty);
            if (string.Equals(extension, ".docx", StringComparison.OrdinalIgnoreCase)) return _docxReader.Read(path);
            if (string.Equals(extension, ".doc", StringComparison.OrdinalIgnoreCase)) return _docReader.Read(path);
            if (string.Equals(extension, ".xls", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(extension, ".xlsx", StringComparison.OrdinalIgnoreCase))
            {
                if (_spreadsheetReader == null)
                {
                    throw new InvalidOperationException("当前未配置 Excel/WPS 课程表读取器。");
                }
                return _spreadsheetReader.Read(path);
            }
            throw new InvalidDataException("课程表仅支持 .docx、.doc、.xls 和 .xlsx 文件。");
        }
    }
}
