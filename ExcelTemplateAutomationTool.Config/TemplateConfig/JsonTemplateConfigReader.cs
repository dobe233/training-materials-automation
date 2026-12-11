using System;
using System.IO;
using System.Runtime.Serialization.Json;
using ExcelTemplateAutomationTool.Core.Interfaces;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Config.TemplateConfig
{
    public sealed class JsonTemplateConfigReader : ITemplateConfigReader
    {
        public TemplateDefinition Read(string configPath)
        {
            if (string.IsNullOrWhiteSpace(configPath))
            {
                throw new ArgumentException("Config path cannot be empty.", nameof(configPath));
            }

            if (!File.Exists(configPath))
            {
                throw new FileNotFoundException("Template config file was not found.", configPath);
            }

            var serializer = new DataContractJsonSerializer(typeof(TemplateDefinition));
            using (var stream = File.OpenRead(configPath))
            {
                var template = (TemplateDefinition)serializer.ReadObject(stream);
                if (template == null)
                {
                    throw new InvalidDataException("Template config is empty.");
                }

                return template;
            }
        }
    }
}
