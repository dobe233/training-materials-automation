using System;
using System.IO;
using System.Linq;
using System.Runtime.Serialization.Json;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Config.TemplateConfig
{
    public sealed class ManualTemplateConfigReader
    {
        public ManualTemplateDefinition ReadPackage(string selectedPath, out string configPath, out string templatePath)
        {
            var selected = Path.GetFullPath(selectedPath);
            var directory = Path.GetDirectoryName(selected);
            var selectedConfig = string.Equals(Path.GetExtension(selected), ".json", StringComparison.OrdinalIgnoreCase);
            configPath = selectedConfig ? selected : Path.Combine(directory, "config.json");
            var definition = Read(configPath);
            if (!string.Equals(Path.GetFileName(definition.File), definition.File, StringComparison.Ordinal))
                throw new InvalidDataException("母版配置中的 File 必须是同一文件夹内的文件名。");

            templatePath = Path.Combine(directory, definition.File);
            var extension = Path.GetExtension(templatePath);
            if (!string.Equals(extension, ".docx", StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(extension, ".doc", StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("手册母版须为 Word DOCX 或 DOC 文件。");
            if (!selectedConfig && !string.Equals(selected, templatePath, StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("所选 Word 文件与同目录 config.json 指定的文件不一致。");
            if (!File.Exists(templatePath))
                throw new FileNotFoundException("手册母版配置指定的 Word 文件不存在。", templatePath);
            return definition;
        }

        public ManualTemplateDefinition Read(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
            {
                throw new FileNotFoundException("学员手册模板配置不存在。", path);
            }

            var serializer = new DataContractJsonSerializer(typeof(ManualTemplateDefinition));
            using (var stream = File.OpenRead(path))
            {
                var definition = (ManualTemplateDefinition)serializer.ReadObject(stream);
                Validate(definition);
                return definition;
            }
        }

        private static void Validate(ManualTemplateDefinition definition)
        {
            if (definition == null) throw new InvalidDataException("学员手册模板配置为空。");
            if (string.IsNullOrWhiteSpace(definition.TemplateId)) throw new InvalidDataException("学员手册 TemplateId 不能为空。");
            if (string.IsNullOrWhiteSpace(definition.Version)) throw new InvalidDataException("学员手册模板版本不能为空。");
            if (string.IsNullOrWhiteSpace(definition.File)) throw new InvalidDataException("学员手册模板文件名不能为空。");
            if (string.IsNullOrWhiteSpace(definition.TemplatePassword) || string.IsNullOrWhiteSpace(definition.OutputPassword))
            {
                throw new InvalidDataException("学员手册模板和成品密码不能为空。");
            }
            var anchors = definition.Anchors;
            if (anchors == null || string.IsNullOrWhiteSpace(anchors.TrainingTitleText) ||
                string.IsNullOrWhiteSpace(anchors.TrainingDateText) ||
                anchors.CourseHeadings == null || !anchors.CourseHeadings.Any(item => !string.IsNullOrWhiteSpace(item)))
            {
                throw new InvalidDataException("学员手册封面或课程章节锚点配置不完整。");
            }
            if (anchors.MealLocationTexts == null || !anchors.MealLocationTexts.Any(item => !string.IsNullOrWhiteSpace(item)))
            {
                throw new InvalidDataException("学员手册就餐地点锚点配置不完整。");
            }
            if (anchors.ResidentCadreHeadingTexts == null ||
                !anchors.ResidentCadreHeadingTexts.Any(item => !string.IsNullOrWhiteSpace(item)) ||
                string.IsNullOrWhiteSpace(anchors.ResidentCadreHeadingSuffix))
            {
                throw new InvalidDataException("学员手册驻班干部单位标题锚点配置不完整。");
            }
        }
    }
}
