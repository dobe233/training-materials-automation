using System;
using System.IO;
using System.Runtime.Serialization.Json;
using ExcelTemplateAutomationTool.Core.Interfaces;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Config.TemplateConfig
{
    public sealed class SeatCardConfigReader : ISeatCardConfigReader
    {
        public SeatCardTemplateDefinition Read(string configPath)
        {
            if (string.IsNullOrWhiteSpace(configPath))
            {
                throw new ArgumentException("座位牌配置路径不能为空。", nameof(configPath));
            }

            if (!File.Exists(configPath))
            {
                throw new FileNotFoundException("座位牌配置文件不存在。", configPath);
            }

            var serializer = new DataContractJsonSerializer(typeof(SeatCardTemplateDefinition));
            using (var stream = File.OpenRead(configPath))
            {
                var definition = (SeatCardTemplateDefinition)serializer.ReadObject(stream);
                if (definition == null)
                {
                    throw new InvalidDataException("座位牌配置文件内容为空。");
                }

                return definition;
            }
        }
    }
}
