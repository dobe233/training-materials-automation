using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Word.Validation
{
    public sealed class SeatCardTemplateValidator
    {
        private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        public TemplateValidationResult Validate(SeatCardTemplateDefinition definition, string templatePath)
        {
            var result = new TemplateValidationResult();
            if (definition == null)
            {
                result.Errors.Add("座位牌配置未加载。");
                return result;
            }
            if (string.IsNullOrWhiteSpace(definition.TemplateId)) result.Errors.Add("座位牌 TemplateId 不能为空。");
            if (string.IsNullOrWhiteSpace(definition.Version)) result.Errors.Add("座位牌模板版本不能为空。");
            if (string.IsNullOrWhiteSpace(definition.File)) result.Errors.Add("座位牌模板文件名不能为空。");
            if (string.IsNullOrWhiteSpace(definition.OutputSuffix)) result.Errors.Add("座位牌输出后缀不能为空。");
            if (string.IsNullOrWhiteSpace(definition.StaffMarker)) result.Errors.Add("工作人员标记不能为空。");
            if (!definition.PreserveNameWhitespace) result.Errors.Add("座位牌必须启用姓名内部空白保留规则。");
            if (!definition.SkipBlankRows) result.Errors.Add("座位牌必须启用空行跳过规则。");
            if (string.IsNullOrWhiteSpace(templatePath) || !File.Exists(templatePath))
            {
                result.Errors.Add("座位牌模板不存在：" + templatePath);
                return result;
            }
            if (!string.Equals(Path.GetExtension(templatePath), ".docx", StringComparison.OrdinalIgnoreCase))
            {
                result.Errors.Add("座位牌模板必须是 DOCX 文件。");
                return result;
            }

            try
            {
                using (var archive = ZipFile.OpenRead(templatePath))
                {
                    var entry = archive.GetEntry("word/document.xml");
                    if (entry == null)
                    {
                        result.Errors.Add("座位牌模板缺少 Word 主文档结构。");
                        return result;
                    }

                    XDocument document;
                    using (var stream = entry.Open()) document = XDocument.Load(stream);
                    var body = document.Root?.Element(W + "body");
                    var tables = body?.Elements(W + "tbl").ToList() ?? new List<XElement>();
                    if (tables.Count != 1)
                    {
                        result.Errors.Add("座位牌模板必须且只能包含一个格式表格，当前为 " + tables.Count + " 个。");
                        return result;
                    }
                    var cells = tables[0].Descendants(W + "tc").ToList();
                    if (cells.Count != 4)
                    {
                        result.Errors.Add("座位牌模板必须是一行四列，当前单元格数为 " + cells.Count + "。");
                    }
                    for (var index = 0; index < cells.Count; index++)
                    {
                        if (!cells[index].Descendants(W + "t").Any())
                        {
                            result.Errors.Add("座位牌模板第 " + (index + 1) + " 个单元格缺少可替换文字节点。");
                        }
                    }
                    if (body?.Element(W + "sectPr") == null)
                    {
                        result.Errors.Add("座位牌模板缺少页面设置。");
                    }
                }
            }
            catch (Exception ex)
            {
                result.Errors.Add("座位牌模板结构无法读取：" + ex.Message);
            }
            return result;
        }
    }
}
