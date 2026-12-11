using System;
using System.IO;
using System.Linq;
using System.Runtime.Serialization.Json;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Config.TemplateConfig
{
    public sealed class ManualTemplateConfigReader
    {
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
