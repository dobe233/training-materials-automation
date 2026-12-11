using System;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using ExcelTemplateAutomationTool.Core.Interfaces;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Excel.Services
{
    public sealed class ComSignInWorkbookReader : ISignInWorkbookReader
    {
        public SignInSourceData Read(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
            {
                throw new FileNotFoundException("签到表文件不存在。", path);
            }

            object application = null;
            object workbooks = null;
            object workbook = null;
            object worksheets = null;
            object worksheet = null;
            object usedRange = null;
            object usedRows = null;
            object usedColumns = null;
            try
            {
                var type = Type.GetTypeFromProgID("Excel.Application") ?? Type.GetTypeFromProgID("Ket.Application");
                if (type == null)
                {
                    throw new InvalidOperationException("未检测到 Microsoft Excel 或 WPS 表格。\n");
                }

                application = Activator.CreateInstance(type);
                dynamic app = application;
                app.Visible = false;
                app.DisplayAlerts = false;
                workbooks = app.Workbooks;
                workbook = ((dynamic)workbooks).Open(path, 0, true);
                dynamic book = workbook;
                worksheets = book.Worksheets;
                worksheet = ((dynamic)worksheets).Item(1);
                dynamic sheet = worksheet;
                usedRange = sheet.UsedRange;
                dynamic used = usedRange;
                usedRows = used.Rows;
                usedColumns = used.Columns;

                var result = new SignInSourceData
                {
                    TrainingTitle = NormalizeTitle(GetCellText(sheet, 1, 1))
                };
                DateTime? startDate;
                DateTime? endDate;
                var dateSource = string.Join(" ", EnumerableCells(sheet, 2, 1, 7));
                ParseDateRange(dateSource, out startDate, out endDate);
                if (!startDate.HasValue)
                {
                    dateSource = string.Join(" ", EnumerableCells(sheet, 1, 1, 35));
                    ParseDateRange(dateSource, out startDate, out endDate);
                }
                result.StartDate = startDate;
                result.EndDate = endDate;

                var maxRow = Math.Min((int)((dynamic)usedRows).Count + (int)used.Row - 1, 5000);
                var maxColumn = Math.Min((int)((dynamic)usedColumns).Count + (int)used.Column - 1, 20);
                var headerRowCount = Math.Min(maxRow, 10);
                var headerCells = new string[headerRowCount, maxColumn];
                for (var headerRow = 1; headerRow <= headerRowCount; headerRow++)
                {
                    for (var headerColumn = 1; headerColumn <= maxColumn; headerColumn++)
                    {
                        headerCells[headerRow - 1, headerColumn - 1] = GetCellText(sheet, headerRow, headerColumn);
                    }
                }

                var columns = SignInColumnDetector.Detect(headerCells);
                for (var row = columns.HeaderRow + 1; row <= maxRow; row++)
                {
                    var number = GetMappedCellText(sheet, row, columns.StudentNoColumn);
                    var name = GetMappedCellText(sheet, row, columns.NameColumn);
                    if (string.IsNullOrWhiteSpace(number) && string.IsNullOrWhiteSpace(name))
                    {
                        continue;
                    }

                    if (string.IsNullOrWhiteSpace(name)) continue;
                    result.People.Add(new ManualPerson
                    {
                        StudentNo = number,
                        Name = name,
                        Gender = GetMappedCellText(sheet, row, columns.GenderColumn),
                        Position = GetMappedCellText(sheet, row, columns.PositionColumn),
                        Phone = GetMappedCellText(sheet, row, columns.PhoneColumn),
                        RoomNo = GetMappedCellText(sheet, row, columns.RoomNoColumn)
                    });
                }

                if (string.IsNullOrWhiteSpace(result.TrainingTitle))
                {
                    throw new InvalidDataException("无法从签到表第1行读取培训班名称。\n");
                }
                if (!result.StartDate.HasValue || !result.EndDate.HasValue)
                {
                    throw new InvalidDataException("无法从签到表第2行读取培训日期。\n");
                }
                return result;
            }
            finally
            {
                Release(usedColumns);
                Release(usedRows);
                Release(usedRange);
                Release(worksheet);
                Release(worksheets);
                if (workbook != null)
                {
                    try { ((dynamic)workbook).Close(false); } catch { }
                }
                Release(workbook);
                Release(workbooks);
                if (application != null)
                {
                    try { ((dynamic)application).Quit(); } catch { }
                }
                Release(application);
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        private static string GetMappedCellText(dynamic sheet, int row, int column)
        {
            return column > 0 ? GetCellText(sheet, row, column) : string.Empty;
        }

        private static string GetCellText(dynamic sheet, int row, int column)
        {
            object cell = null;
            try
            {
                cell = sheet.Cells[row, column];
                var rawText = (object)((dynamic)cell).Text;
                var text = Convert.ToString(rawText, CultureInfo.CurrentCulture).Trim();
                if (string.IsNullOrWhiteSpace(text) || text.All(character => character == '#'))
                {
                    var rawValue = (object)((dynamic)cell).Value2;
                    text = Convert.ToString(rawValue, CultureInfo.CurrentCulture).Trim();
                }
                return text;
            }
            finally
            {
                Release(cell);
            }
        }

        private static string NormalizeTitle(string value)
        {
            var title = (value ?? string.Empty).Trim();
            return title.EndsWith("签到表", StringComparison.Ordinal)
                ? title.Substring(0, title.Length - 3).Trim()
                : title;
        }

        private static string[] EnumerableCells(dynamic sheet, int startRow, int startColumn, int count)
        {
            var values = new string[count];
            for (var index = 0; index < count; index++)
            {
                var offset = startColumn - 1 + index;
                values[index] = GetCellText(sheet, startRow + offset / 7, offset % 7 + 1);
            }
            return values;
        }

        private static void ParseDateRange(string value, out DateTime? start, out DateTime? end)
        {
            start = null;
            end = null;
            var matches = Regex.Matches(value ?? string.Empty, @"(?:(\d{4})年)?(\d{1,2})月(\d{1,2})日");
            if (matches.Count == 0) return;
            var year = matches[0].Groups[1].Success ? int.Parse(matches[0].Groups[1].Value) : DateTime.Today.Year;
            start = new DateTime(year, int.Parse(matches[0].Groups[2].Value), int.Parse(matches[0].Groups[3].Value));
            if (matches.Count > 1)
            {
                var endYear = matches[1].Groups[1].Success ? int.Parse(matches[1].Groups[1].Value) : year;
                end = new DateTime(endYear, int.Parse(matches[1].Groups[2].Value), int.Parse(matches[1].Groups[3].Value));
            }
            else
            {
                end = start;
            }
        }

        private static void Release(object value)
        {
            if (value != null && Marshal.IsComObject(value)) Marshal.FinalReleaseComObject(value);
        }
    }
}
