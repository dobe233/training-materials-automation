using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using ExcelTemplateAutomationTool.Core.Interfaces;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Excel.Services
{
    public sealed class ComCourseScheduleWorkbookReader : ICourseScheduleReader
    {
        public CourseScheduleData Read(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
            {
                throw new FileNotFoundException("课程表文件不存在。", path);
            }
            var extension = Path.GetExtension(path);
            if (!string.Equals(extension, ".xls", StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(extension, ".xlsx", StringComparison.OrdinalIgnoreCase))
            {
                throw new InvalidDataException("Excel 课程表必须是 .xls 或 .xlsx 文件。");
            }

            path = Path.GetFullPath(path);
            var sourceTitle = Path.GetFileNameWithoutExtension(path);
            var workDirectory = Path.Combine(Path.GetTempPath(), "ETAT", "CourseImport", Guid.NewGuid().ToString("N"));
            var stagedPath = Path.Combine(workDirectory, "source" + extension.ToLowerInvariant());
            object application = null;
            object workbooks = null;
            object workbook = null;
            object worksheets = null;
            var processId = 0;
            try
            {
                Directory.CreateDirectory(workDirectory);
                File.Copy(path, stagedPath, true);
                var type = Type.GetTypeFromProgID("Excel.Application") ?? Type.GetTypeFromProgID("Ket.Application");
                if (type == null) throw new InvalidOperationException("未检测到可用的 Microsoft Excel 或 WPS 表格组件。");

                application = Activator.CreateInstance(type);
                dynamic app = application;
                app.Visible = false;
                app.DisplayAlerts = false;
                processId = GetApplicationProcessId(app);
                workbooks = app.Workbooks;
                workbook = ((dynamic)workbooks).Open(stagedPath, 0, true);
                worksheets = ((dynamic)workbook).Worksheets;

                CourseScheduleData best = null;
                var worksheetCount = Convert.ToInt32(((dynamic)worksheets).Count, CultureInfo.InvariantCulture);
                for (var index = 1; index <= worksheetCount; index++)
                {
                    object worksheet = null;
                    try
                    {
                        worksheet = ((dynamic)worksheets).Item(index);
                        var candidate = ReadWorksheet((dynamic)worksheet, sourceTitle);
                        if (candidate != null && (best == null || candidate.Sessions.Count > best.Sessions.Count)) best = candidate;
                    }
                    finally
                    {
                        Release(worksheet);
                    }
                }

                if (best == null || best.Sessions.Count == 0)
                {
                    throw new InvalidDataException("未找到可识别的 Excel 课程表。需要包含日期和课程/培训内容表头。");
                }
                return best;
            }
            finally
            {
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
                EnsureProcessExited(processId);
                DeleteDirectory(workDirectory);
            }
        }

        private static CourseScheduleData ReadWorksheet(dynamic sheet, string fallbackTitle)
        {
            object usedRange = null;
            object rows = null;
            object columns = null;
            try
            {
                usedRange = sheet.UsedRange;
                rows = ((dynamic)usedRange).Rows;
                columns = ((dynamic)usedRange).Columns;
                var firstRow = Convert.ToInt32(((dynamic)usedRange).Row, CultureInfo.InvariantCulture);
                var firstColumn = Convert.ToInt32(((dynamic)usedRange).Column, CultureInfo.InvariantCulture);
                var lastRow = Math.Min(firstRow + Convert.ToInt32(((dynamic)rows).Count, CultureInfo.InvariantCulture) - 1, firstRow + 999);
                var lastColumn = Math.Min(firstColumn + Convert.ToInt32(((dynamic)columns).Count, CultureInfo.InvariantCulture) - 1, firstColumn + 39);
                var header = FindHeader(sheet, firstRow, lastRow, firstColumn, lastColumn);
                if (header == null) return null;

                var result = new CourseScheduleData { SourceTitle = fallbackTitle };
                var currentDateText = string.Empty;
                var currentDateKey = string.Empty;
                for (var row = header.Row + 1; row <= lastRow; row++)
                {
                    var note = ReadNoteRow(sheet, row, firstColumn, lastColumn);
                    if (!string.IsNullOrWhiteSpace(note))
                    {
                        result.Notes.Add(note);
                        continue;
                    }
                    var dateCell = GetCellText(sheet, row, header.DateColumn);
                    var courseName = GetCellText(sheet, row, header.CourseColumn);
                    var timeText = header.CombinedDateTime
                        ? dateCell
                        : header.TimeColumn > 0 ? GetCellText(sheet, row, header.TimeColumn) : ExtractTimeLabel(dateCell);
                    var dateKey = ParseDateKey(dateCell);
                    if (!string.IsNullOrWhiteSpace(dateKey))
                    {
                        currentDateText = dateCell;
                        currentDateKey = dateKey;
                    }
                    else if (!string.IsNullOrWhiteSpace(courseName))
                    {
                        dateKey = currentDateKey;
                    }

                    if (string.IsNullOrWhiteSpace(courseName) || string.IsNullOrWhiteSpace(dateKey) || IsHeaderText(courseName)) continue;
                    var teacher = header.TeacherColumn > 0 ? GetCellText(sheet, row, header.TeacherColumn) : string.Empty;
                    var unit = header.UnitColumn > 0 ? GetCellText(sheet, row, header.UnitColumn) : string.Empty;
                    result.Sessions.Add(new CourseSession
                    {
                        DateText = string.IsNullOrWhiteSpace(ParseDateKey(dateCell)) ? currentDateText : dateCell,
                        DateKey = dateKey,
                        TimeText = timeText,
                        StartTime = ParseStartTime(timeText),
                        CourseName = courseName,
                        TeachingUnit = JoinDistinct(teacher, unit)
                    });
                }
                return result;
            }
            finally
            {
                Release(columns);
                Release(rows);
                Release(usedRange);
            }
        }

        private static string ReadNoteRow(dynamic sheet, int row, int firstColumn, int lastColumn)
        {
            var values = new List<string>();
            for (var column = firstColumn; column <= lastColumn; column++)
            {
                var value = GetCellText(sheet, row, column);
                if (!string.IsNullOrWhiteSpace(value)) values.Add(value);
            }
            if (!values.Any(value => Compact(value).Contains("备注"))) return string.Empty;
            return string.Join(" ", values.Distinct(StringComparer.Ordinal));
        }

        private static HeaderMap FindHeader(dynamic sheet, int firstRow, int lastRow, int firstColumn, int lastColumn)
        {
            var scanLastRow = Math.Min(lastRow, firstRow + 29);
            for (var row = firstRow; row <= scanLastRow; row++)
            {
                var map = new HeaderMap { Row = row };
                for (var column = firstColumn; column <= lastColumn; column++)
                {
                    var text = Compact(GetCellText(sheet, row, column));
                    if (string.IsNullOrWhiteSpace(text)) continue;
                    if (text.Contains("日期") && text.Contains("时间"))
                    {
                        map.DateColumn = column;
                        map.TimeColumn = column;
                        map.CombinedDateTime = true;
                    }
                    else
                    {
                        if (map.DateColumn == 0 && (text.Contains("日期") || text == "日程")) map.DateColumn = column;
                        if (map.TimeColumn == 0 && text.Contains("时间")) map.TimeColumn = column;
                    }
                    if (map.CourseColumn == 0 && IsCourseHeader(text)) map.CourseColumn = column;
                    if (map.TeacherColumn == 0 && IsTeacherHeader(text)) map.TeacherColumn = column;
                    if (map.UnitColumn == 0 && text.Contains("单位")) map.UnitColumn = column;
                }
                if (map.DateColumn > 0 && map.CourseColumn > 0) return map;
            }
            return null;
        }

        private static bool IsCourseHeader(string text)
        {
            return text.Contains("课程") || text.Contains("培训内容") || text.Contains("内容安排") ||
                   text.Contains("教学内容") || text == "内容";
        }

        private static bool IsTeacherHeader(string text)
        {
            return text.Contains("授课人") || text.Contains("教师") || text.Contains("教官") ||
                   text.Contains("主讲") || text.Contains("讲师");
        }

        private static bool IsHeaderText(string text)
        {
            var compact = Compact(text);
            return IsCourseHeader(compact) || compact == "日期" || compact == "时间" || IsTeacherHeader(compact);
        }

        private static string GetCellText(dynamic sheet, int row, int column)
        {
            object cell = null;
            try
            {
                cell = sheet.Cells[row, column];
                object rawText = ((dynamic)cell).Text;
                string text = Convert.ToString(rawText, CultureInfo.CurrentCulture).Trim();
                if (string.IsNullOrWhiteSpace(text) || text.All(character => character == '#'))
                {
                    object rawValue = ((dynamic)cell).Value2;
                    text = Convert.ToString(rawValue, CultureInfo.CurrentCulture).Trim();
                }
                return Normalize(text);
            }
            finally
            {
                Release(cell);
            }
        }

        private static string ParseDateKey(string value)
        {
            var match = Regex.Match(value ?? string.Empty, @"(?<!\d)(\d{1,2})\s*[月/.-]\s*(\d{1,2})\s*(?:日)?");
            if (!match.Success) return string.Empty;
            return int.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture).ToString("00") + "-" +
                   int.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture).ToString("00");
        }

        private static string ExtractTimeLabel(string value)
        {
            if (string.IsNullOrWhiteSpace(value)) return string.Empty;
            if (Regex.IsMatch(value, @"\d{1,2}\s*[:：]\s*\d{2}")) return value;
            if (value.Contains("上午") || value.Contains("下午") || value.Contains("晚上")) return value;
            return string.Empty;
        }

        private static TimeSpan? ParseStartTime(string value)
        {
            var match = Regex.Match(value ?? string.Empty, @"(?<!\d)(\d{1,2})\s*[:：]\s*(\d{2})");
            if (!match.Success) return null;
            var hour = int.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture);
            var minute = int.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture);
            return hour <= 23 && minute <= 59 ? (TimeSpan?)new TimeSpan(hour, minute, 0) : null;
        }

        private static string JoinDistinct(params string[] values)
        {
            return string.Join(" ", values.Where(value => !string.IsNullOrWhiteSpace(value)).Distinct(StringComparer.Ordinal));
        }

        private static string Normalize(string value)
        {
            return Regex.Replace(value ?? string.Empty, @"\s+", " ").Trim();
        }

        private static string Compact(string value)
        {
            return Regex.Replace(value ?? string.Empty, @"[\s\u3000]+", string.Empty);
        }

        private static int GetApplicationProcessId(dynamic application)
        {
            try
            {
                uint processId;
                GetWindowThreadProcessId(new IntPtr((int)application.Hwnd), out processId);
                return (int)processId;
            }
            catch
            {
                return 0;
            }
        }

        private static void EnsureProcessExited(int processId)
        {
            if (processId <= 0) return;
            try
            {
                using (var process = Process.GetProcessById(processId))
                {
                    if (process.WaitForExit(3000)) return;
                    process.Kill();
                    process.WaitForExit(3000);
                }
            }
            catch (ArgumentException)
            {
            }
            catch
            {
            }
        }

        private static void Release(object value)
        {
            if (value != null && Marshal.IsComObject(value)) Marshal.FinalReleaseComObject(value);
        }

        private static void DeleteDirectory(string path)
        {
            try
            {
                if (Directory.Exists(path)) Directory.Delete(path, true);
            }
            catch
            {
            }
        }

        private sealed class HeaderMap
        {
            public int Row { get; set; }
            public int DateColumn { get; set; }
            public int TimeColumn { get; set; }
            public int CourseColumn { get; set; }
            public int TeacherColumn { get; set; }
            public int UnitColumn { get; set; }
            public bool CombinedDateTime { get; set; }
        }

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr windowHandle, out uint processId);
    }
}
