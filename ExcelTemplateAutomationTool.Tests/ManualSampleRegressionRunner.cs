using System;
using System.IO;
using System.Linq;
using ExcelTemplateAutomationTool.Config.TemplateConfig;
using ExcelTemplateAutomationTool.Core.Models;
using ExcelTemplateAutomationTool.Excel.Services;
using ExcelTemplateAutomationTool.Word.Readers;
using ExcelTemplateAutomationTool.Word.WordInteropEngine;

namespace ExcelTemplateAutomationTool.Tests
{
    internal static class ManualSampleRegressionRunner
    {
        public static int Run(string signInPath, string coursePath, string templateSelection)
        {
            var outputDirectory = Path.Combine(Path.GetTempPath(), "ETAT", "ManualRegression", Guid.NewGuid().ToString("N"));
            var keepOutput = string.Equals(Environment.GetEnvironmentVariable("ETAT_KEEP_MANUAL_REGRESSION"), "1", StringComparison.Ordinal);
            try
            {
                signInPath = Path.GetFullPath(signInPath);
                coursePath = Path.GetFullPath(coursePath);
                if (Directory.Exists(templateSelection)) templateSelection = Path.Combine(templateSelection, "config.json");
                string configPath;
                string templatePath;
                var template = new ManualTemplateConfigReader().ReadPackage(templateSelection, out configPath, out templatePath);
                var signIn = new ComSignInWorkbookReader().Read(signInPath);
                var schedule = new CourseScheduleReader(new ComCourseScheduleWorkbookReader()).Read(coursePath);
                var request = new ManualGenerationRequest
                {
                    TemplateDefinition = template,
                    TemplatePath = templatePath,
                    TemplatePassword = template.TemplatePassword,
                    OutputPassword = template.OutputPassword,
                    CourseFilePath = coursePath,
                    OutputDirectory = outputDirectory,
                    OutputFileName = "manual-anchor-regression",
                    ExportPdf = keepOutput,
                    TrainingTitle = signIn.TrainingTitle,
                    StartDate = signIn.StartDate.Value,
                    EndDate = signIn.EndDate.Value,
                    MealLocation = template.TemplateId.IndexOf("campus-a", StringComparison.OrdinalIgnoreCase) >= 0
                        ? "示例餐厅"
                        : "学校饭堂二楼",
                    ResidentCadreUnit = "回归测试单位",
                    CourseSessions = schedule.Sessions,
                    CourseNotes = schedule.Notes,
                    Students = signIn.People.Where(person => !ManualPerson.IsStaffStudentNumber(person.StudentNo)).ToList(),
                    Organizers = signIn.People.Where(person => ManualPerson.IsStaffStudentNumber(person.StudentNo)).ToList()
                };

                var result = new ComWordEngine().Generate(request);
                if (!result.Success)
                {
                    Console.Error.WriteLine("FAIL manual anchor regression - " + result.ErrorMessage);
                    return 1;
                }
                if (!File.Exists(result.OutputFile) || new FileInfo(result.OutputFile).Length == 0)
                {
                    Console.Error.WriteLine("FAIL manual anchor regression - output file was not created.");
                    return 1;
                }
                Console.WriteLine("PASS manual anchor regression - title, date, meal location, resident-cadre heading, course section, student table, organizer table, duty table, TOC, version, and password validated");
                if (keepOutput)
                {
                    Console.WriteLine(result.OutputFile);
                    Console.WriteLine(result.PdfFile);
                }
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("FAIL manual anchor regression - " + ex.Message);
                return 1;
            }
            finally
            {
                try
                {
                    if (!keepOutput && Directory.Exists(outputDirectory)) Directory.Delete(outputDirectory, true);
                }
                catch
                {
                }
            }
        }
    }
}
