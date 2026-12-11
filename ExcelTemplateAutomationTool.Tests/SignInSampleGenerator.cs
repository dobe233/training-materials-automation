using System;
using System.Collections.Generic;
using System.IO;
using ExcelTemplateAutomationTool.Config.TemplateConfig;
using ExcelTemplateAutomationTool.Core.Models;
using ExcelTemplateAutomationTool.Excel.Services;

namespace ExcelTemplateAutomationTool.Tests
{
    internal static class SignInSampleGenerator
    {
        public static int Generate(string sourcePath, string templateDirectory, string outputDirectory, string outputName, bool daily = false)
        {
            try
            {
                sourcePath = Path.GetFullPath(sourcePath);
                templateDirectory = Path.GetFullPath(templateDirectory);
                outputDirectory = Path.GetFullPath(outputDirectory);
                var source = new ComSignInWorkbookReader().Read(sourcePath);
                var template = new JsonTemplateConfigReader().Read(Path.Combine(templateDirectory, "config.json"));
                var request = new TemplateGenerationRequest
                {
                    Template = template,
                    TemplateRootPath = templateDirectory,
                    OutputDirectory = outputDirectory,
                    OutputFileName = outputName,
                    ExportPdf = true,
                    SignInDays = daily ? new List<SignInDay>
                    {
                        new SignInDay { Date = source.StartDate.Value },
                        new SignInDay { Date = source.EndDate.Value, Morning = false, Evening = true }
                    } : null
                };
                request.FieldValues["TrainingTitle"] = source.TrainingTitle + "签到表";
                request.FieldValues["TrainingDate"] = FormatDateRange(source.StartDate.Value, source.EndDate.Value);

                var rows = new List<Dictionary<string, object>>();
                foreach (var person in source.People)
                {
                    rows.Add(new Dictionary<string, object>
                    {
                        ["StudentNo"] = person.StudentNo,
                        ["Name"] = person.Name,
                        ["Gender"] = person.Gender,
                        ["Position"] = person.Position,
                        ["Phone"] = person.Phone,
                        ["RoomNo"] = person.RoomNo,
                        ["Signature"] = string.Empty
                    });
                }
                request.TableValues["SignInRows"] = rows;

                var result = new TemplateGenerationService().Generate(request);
                if (!result.Success)
                {
                    Console.Error.WriteLine("FAIL sign-in sample generation - " + result.ErrorMessage);
                    return 1;
                }
                Console.WriteLine("PASS sign-in sample generation - " + source.People.Count + " people");
                Console.WriteLine(result.OutputFile);
                Console.WriteLine(result.PdfFile);
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("FAIL sign-in sample generation - " + ex.Message);
                return 1;
            }
        }

        private static string FormatDateRange(DateTime start, DateTime end)
        {
            return start.Date == end.Date
                ? start.ToString("yyyy年M月d日")
                : start.ToString("yyyy年M月d日") + "-" + end.ToString("M月d日");
        }
    }
}
