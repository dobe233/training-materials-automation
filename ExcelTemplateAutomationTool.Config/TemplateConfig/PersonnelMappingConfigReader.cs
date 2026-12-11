using System;
using System.IO;
using System.Runtime.Serialization.Json;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Config.TemplateConfig
{
    public sealed class PersonnelMappingConfigReader
    {
        public PersonnelMappingDefinition Read(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
            {
                throw new FileNotFoundException("人员名单字段映射配置不存在。", path);
            }

            var serializer = new DataContractJsonSerializer(typeof(PersonnelMappingDefinition));
            using (var stream = File.OpenRead(path))
            {
                var definition = (PersonnelMappingDefinition)serializer.ReadObject(stream);
                if (definition == null || definition.NameHeaders == null || definition.NameHeaders.Count == 0)
                {
                    throw new InvalidDataException("人员名单字段映射配置无效。");
                }
                return definition;
            }
        }
    }
}
