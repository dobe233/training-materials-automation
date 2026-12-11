using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using ExcelTemplateAutomationTool.Core.IO;
using ExcelTemplateAutomationTool.Core.Models;
using ExcelTemplateAutomationTool.Excel.ExcelInteropEngine;

namespace ExcelTemplateAutomationTool.Excel.Services
{
    public sealed class TemplateGenerationService
    {
        public TemplateGenerationResult Generate(TemplateGenerationRequest request)
        {
            var result = new TemplateGenerationResult();
            string tempDirectory = null;
            string tempOutputFile = null;
            string tempPdfFile = null;

            try
            {
                ValidateRequest(request);
                if (request.SignInDays != null)
                {
                    if (request.SignInDays.Count == 0)
                        throw new InvalidDataException("请至少勾选一个签到时段。");
                    if (request.SignInDays.Any(day => day == null || !day.GetPeriods().Any()) ||
                        request.SignInDays.Select(day => day.Date.Date).Distinct().Count() != request.SignInDays.Count)
                        throw new InvalidDataException("签到日期须唯一，且每天至少有一个签到时段。");
                }
                GenerationControl.Checkpoint(request.CancellationToken, request.Progress, 3, "正在校验签到表输入");

                var templatePath = Path.Combine(request.TemplateRootPath, request.Template.File);
                Directory.CreateDirectory(request.OutputDirectory);

                var stamp = DateTime.Now.ToString("yyyyMMdd_HHmmss", CultureInfo.InvariantCulture);
                var extension = Path.GetExtension(request.Template.File);
                var outputBaseName = SanitizeFileName(request.OutputFileName);
                if (string.IsNullOrWhiteSpace(outputBaseName))
                {
                    outputBaseName = request.Template.TemplateId + "_" + stamp;
                }
                tempDirectory = Path.Combine(Path.GetTempPath(), "ETAT", "Excel", Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(tempDirectory);
                var tempBaseName = request.Template.TemplateId + "_" + stamp + "_" + Guid.NewGuid().ToString("N");
                tempOutputFile = Path.Combine(tempDirectory, tempBaseName + extension);
                tempPdfFile = Path.Combine(tempDirectory, tempBaseName + ".pdf");

                using (var engine = new ComExcelEngine())
                {
                    GenerationControl.Checkpoint(request.CancellationToken, request.Progress, 12, "正在启动 Excel 或 WPS 表格");
                    engine.OpenTemplate(templatePath);
                    GenerationControl.Checkpoint(request.CancellationToken, request.Progress, 22, "正在校验模板命名区域");
                    engine.ValidateNamedRanges((request.Template.Fields ?? new List<FieldDefinition>())
                        .Select(field => field.Target)
                        .Concat((request.Template.Tables ?? new List<TableDefinition>()).Select(table => table.Start))
                        .ToList());
                    engine.ApplyWorksheetLayout(request.Template.WorksheetLayout);

                    GenerationControl.Checkpoint(request.CancellationToken, request.Progress, 34, "正在写入班名和培训日期");
                    foreach (var field in request.Template.Fields ?? new List<FieldDefinition>())
                    {
                        object value;
                        if (request.FieldValues.TryGetValue(field.Name, out value))
                        {
                            engine.WriteNamedRange(field.Target, NormalizeValue(field, value), field);
                        }
                    }

                    GenerationControl.Checkpoint(request.CancellationToken, request.Progress, 50, "正在写入人员、房号和签到明细");
                    foreach (var table in request.Template.Tables ?? new List<TableDefinition>())
                    {
                        List<Dictionary<string, object>> rows;
                        if (!request.TableValues.TryGetValue(table.Name, out rows))
                        {
                            continue;
                        }

                        var tableRows = rows.Select(row => (IDictionary<string, object>)row).ToList();
                        engine.WriteTable(table.Start, table.TemplateRows, tableRows, table.Columns);
                    }

                    if (request.SignInDays != null)
                    {
                        var signInTable = request.Template.Tables.Single(table => table.Name == "SignInRows");
                        engine.ApplyDailySignIn(signInTable, request.TableValues[signInTable.Name],
                            request.SignInDays, request.CancellationToken);
                    }

                    GenerationControl.Checkpoint(request.CancellationToken, request.Progress, 70, "正在保存签到表", false);
                    engine.SaveAs(tempOutputFile, true);

                    if (request.ExportPdf)
                    {
                        GenerationControl.Checkpoint(request.CancellationToken, request.Progress, 82, "正在导出签到表 PDF", false);
                        engine.ExportPdf(tempPdfFile, true);
                    }
                }

                GenerationControl.Checkpoint(request.CancellationToken, request.Progress, 91, "正在验证并整理成品文件");
                var extensions = request.ExportPdf ? new[] { extension, ".pdf" } : new[] { extension };
                outputBaseName = OutputVersionManager.ResolveBaseName(
                    request.OutputDirectory, outputBaseName, extensions, request.OutputConflictPolicy);
                if (request.OutputConflictPolicy == OutputConflictPolicy.ArchiveExisting)
                {
                    OutputVersionManager.ArchiveExistingFiles(request.OutputDirectory, outputBaseName, extensions);
                }
                var outputFile = Path.Combine(request.OutputDirectory, outputBaseName + extension);
                var pdfFile = Path.Combine(request.OutputDirectory, outputBaseName + ".pdf");
                SafeFilePromoter.Promote(tempOutputFile, outputFile);
                if (request.ExportPdf && File.Exists(tempPdfFile))
                {
                    SafeFilePromoter.Promote(tempPdfFile, pdfFile);
                    result.PdfFile = pdfFile;
                }

                result.Success = true;
                result.OutputFile = outputFile;
                DeleteDirectoryIfExists(tempDirectory);
                request.Progress?.Invoke(new GenerationProgress(100, "签到表生成完成", false));
                return result;
            }
            catch (OperationCanceledException)
            {
                DeleteIfExists(tempOutputFile);
                DeleteIfExists(tempPdfFile);
                DeleteDirectoryIfExists(tempDirectory);
                result.Cancelled = true;
                result.ErrorMessage = "生成已取消，未写入新的成品文件。";
                return result;
            }
            catch (Exception ex)
            {
                DeleteIfExists(tempOutputFile);
                DeleteIfExists(tempPdfFile);
                DeleteDirectoryIfExists(tempDirectory);
                result.Success = false;
                result.ErrorMessage = ex.Message;
                return result;
            }
        }

        private static void DeleteIfExists(string path)
        {
            if (!string.IsNullOrWhiteSpace(path) && File.Exists(path))
            {
                File.Delete(path);
            }
        }

        private static void DeleteDirectoryIfExists(string path)
        {
            try
            {
                if (!string.IsNullOrWhiteSpace(path) && Directory.Exists(path))
                {
                    Directory.Delete(path, true);
                }
            }
            catch
            {
            }
        }

        private static string SanitizeFileName(string fileName)
        {
            if (string.IsNullOrWhiteSpace(fileName))
            {
                return string.Empty;
            }

            var invalidCharacters = Path.GetInvalidFileNameChars();
            var characters = fileName.Trim()
                .Select(character => invalidCharacters.Contains(character) ? '_' : character)
                .ToArray();
            return new string(characters).Trim().TrimEnd('.');
        }

        private static void ValidateRequest(TemplateGenerationRequest request)
        {
            if (request == null)
            {
                throw new ArgumentNullException(nameof(request));
            }

            if (request.Template == null)
            {
                throw new InvalidOperationException("Template definition is required.");
            }

            if (string.IsNullOrWhiteSpace(request.TemplateRootPath))
            {
                throw new InvalidOperationException("Template root path is required.");
            }

            if (string.IsNullOrWhiteSpace(request.OutputDirectory))
            {
                throw new InvalidOperationException("Output directory is required.");
            }

            foreach (var field in request.Template.Fields ?? new List<FieldDefinition>())
            {
                object value;
                if (field.Required &&
                    (!request.FieldValues.TryGetValue(field.Name, out value) || string.IsNullOrWhiteSpace(Convert.ToString(value))))
                {
                    throw new InvalidOperationException("必填模板字段未填写：" + field.Name + "。");
                }
            }
        }

        private static object NormalizeValue(FieldDefinition field, object value)
        {
            if (value == null)
            {
                return null;
            }

            var text = Convert.ToString(value, CultureInfo.CurrentCulture);
            if (string.IsNullOrWhiteSpace(text))
            {
                return null;
            }

            var type = (field.Type ?? "String").Trim();
            if (type.Equals("Number", StringComparison.OrdinalIgnoreCase))
            {
                decimal number;
                return decimal.TryParse(text, out number) ? (object)number : text;
            }

            if (type.Equals("Date", StringComparison.OrdinalIgnoreCase))
            {
                DateTime date;
                return DateTime.TryParse(text, out date) ? (object)date : text;
            }

            return text;
        }
    }
}
