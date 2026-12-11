using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ExcelTemplateAutomationTool.Core.Interfaces;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Excel.TemplateParser
{
    public sealed class TemplateValidator : ITemplateValidator
    {
        public TemplateValidationResult Validate(TemplateDefinition template, string templateRootPath)
        {
            var result = new TemplateValidationResult();

            if (template == null)
            {
                result.Errors.Add("Template config is empty.");
                return result;
            }

            if (string.IsNullOrWhiteSpace(template.TemplateId))
            {
                result.Errors.Add("TemplateId cannot be empty.");
            }

            if (string.IsNullOrWhiteSpace(template.Version))
            {
                result.Errors.Add("Version cannot be empty.");
            }

            if (string.IsNullOrWhiteSpace(template.File))
            {
                result.Errors.Add("File cannot be empty.");
            }
            else
            {
                var root = Path.GetFullPath(templateRootPath ?? string.Empty)
                    .TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) + Path.DirectorySeparatorChar;
                var templateFile = Path.GetFullPath(Path.Combine(root, template.File));
                if (!templateFile.StartsWith(root, StringComparison.OrdinalIgnoreCase))
                {
                    result.Errors.Add("Template file must stay inside the template directory.");
                }
                else if (!File.Exists(templateFile))
                {
                    result.Errors.Add("Template file does not exist: " + templateFile);
                }
            }

            var fieldNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var fieldTargets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var field in template.Fields ?? Enumerable.Empty<FieldDefinition>())
            {
                if (string.IsNullOrWhiteSpace(field.Name))
                {
                    result.Errors.Add("Field Name cannot be empty.");
                }

                if (string.IsNullOrWhiteSpace(field.Target))
                {
                    result.Errors.Add("Field " + field.Name + " Target cannot be empty.");
                }

                if (!string.IsNullOrWhiteSpace(field.Name) && !fieldNames.Add(field.Name))
                {
                    result.Errors.Add("Duplicate field name: " + field.Name);
                }
                if (!string.IsNullOrWhiteSpace(field.Target) && !fieldTargets.Add(field.Target))
                {
                    result.Errors.Add("Duplicate field target: " + field.Target);
                }
            }

            var tableNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var tableStarts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var table in template.Tables ?? Enumerable.Empty<TableDefinition>())
            {
                if (string.IsNullOrWhiteSpace(table.Name))
                {
                    result.Errors.Add("Table Name cannot be empty.");
                }

                if (string.IsNullOrWhiteSpace(table.Start))
                {
                    result.Errors.Add("Table " + table.Name + " Start cannot be empty.");
                }

                if (table.Columns == null || table.Columns.Count == 0)
                {
                    result.Errors.Add("Table " + table.Name + " must define columns.");
                }
                if (!string.IsNullOrWhiteSpace(table.Name) && !tableNames.Add(table.Name))
                {
                    result.Errors.Add("Duplicate table name: " + table.Name);
                }
                if (!string.IsNullOrWhiteSpace(table.Start) && !tableStarts.Add(table.Start))
                {
                    result.Errors.Add("Duplicate table start range: " + table.Start);
                }
                if (table.TemplateRows <= 0)
                {
                    result.Errors.Add("Table " + table.Name + " TemplateRows must be greater than zero.");
                }

                var columnNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                var offsets = new HashSet<int>();
                foreach (var column in table.Columns ?? new List<TableColumnDefinition>())
                {
                    if (string.IsNullOrWhiteSpace(column.Name))
                    {
                        result.Errors.Add("Table " + table.Name + " contains an empty column name.");
                    }
                    else if (!columnNames.Add(column.Name))
                    {
                        result.Errors.Add("Table " + table.Name + " contains duplicate column: " + column.Name);
                    }
                    if (column.Offset < 0 || !offsets.Add(column.Offset))
                    {
                        result.Errors.Add("Table " + table.Name + " contains an invalid or duplicate offset: " + column.Offset);
                    }
                    if (column.Width < 0)
                    {
                        result.Errors.Add("Table " + table.Name + " column " + column.Name + " Width cannot be negative.");
                    }
                    if (column.FontSize < 0)
                    {
                        result.Errors.Add("Table " + table.Name + " column " + column.Name + " FontSize cannot be negative.");
                    }
                    if (column.NonNumericFontSize < 0)
                    {
                        result.Errors.Add("Table " + table.Name + " column " + column.Name + " NonNumericFontSize cannot be negative.");
                    }
                }
                if (offsets.Count > 0 && !offsets.OrderBy(offset => offset).SequenceEqual(Enumerable.Range(0, offsets.Count)))
                {
                    result.Errors.Add("Table " + table.Name + " column offsets must be continuous from zero.");
                }
            }

            if (template.Fields == null || template.Fields.Count == 0)
            {
                result.Warnings.Add("Template config has no fields.");
            }

            var layout = template.WorksheetLayout;
            if (layout != null)
            {
                if (layout.WorksheetIndex <= 0)
                {
                    result.Errors.Add("WorksheetLayout WorksheetIndex must be greater than zero.");
                }
                if (layout.PrintZoom != 0 && (layout.PrintZoom < 10 || layout.PrintZoom > 400))
                {
                    result.Errors.Add("WorksheetLayout PrintZoom must be zero or between 10 and 400.");
                }
            }

            return result;
        }
    }
}
