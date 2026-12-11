using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using ExcelTemplateAutomationTool.Core.Interfaces;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Word.Readers
{
    public sealed class DocxCourseScheduleReader : ICourseScheduleReader
    {
        private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        public CourseScheduleData Read(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
            {
                throw new FileNotFoundException("课程表文件不存在。", path);
            }
            if (!string.Equals(Path.GetExtension(path), ".docx", StringComparison.OrdinalIgnoreCase))
            {
                throw new InvalidDataException("课程表目前必须是 .docx 文件。\n");
            }

            path = Path.GetFullPath(path);

            using (var archive = ZipFile.OpenRead(path))
            {
                var entry = archive.GetEntry("word/document.xml");
                if (entry == null) throw new InvalidDataException("课程表缺少 Word 主文档结构。\n");
                XDocument document;
                using (var stream = entry.Open()) document = XDocument.Load(stream);

                var result = new CourseScheduleData();
                result.SourceTitle = document.Descendants(W + "p")
                    .Select(element => Normalize(GetText(element)).Replace(" ", string.Empty))
                    .FirstOrDefault(text => text.Contains("课程表")) ?? Path.GetFileNameWithoutExtension(path);

                XElement table = null;
                HeaderMap headerMap = null;
                List<XElement> rows = null;
                var headerRowIndex = -1;
                var columnCount = 0;
                foreach (var candidate in document.Descendants(W + "tbl"))
                {
                    var candidateRows = candidate.Elements(W + "tr").ToList();
                    var candidateColumnCount = GetColumnCount(candidate, candidateRows);
                    if (!TryFindHeader(candidateRows, candidateColumnCount, out var candidateHeaderIndex, out var candidateMap)) continue;
                    table = candidate;
                    rows = candidateRows;
                    columnCount = candidateColumnCount;
                    headerRowIndex = candidateHeaderIndex;
                    headerMap = candidateMap;
                    break;
                }
                if (table == null) throw new InvalidDataException("未找到可识别的课程表表头。需要包含日期/时间安排和课程/内容字段。");

                var inherited = new string[headerMap.Slots.Count];
                foreach (var row in rows.Skip(headerRowIndex + 1))
                {
                    var values = MapRow(row, headerMap, inherited);
                    var dateText = GetMappedText(values, headerMap.DateSlot);
                    var timeText = headerMap.CombinedDateTime
                        ? dateText
                        : GetMappedText(values, headerMap.TimeSlot);
                    var courseName = GetMappedText(values, headerMap.CourseSlot);
                    var teachingUnit = JoinDistinct(
                        GetMappedText(values, headerMap.TeacherSlot),
                        GetMappedText(values, headerMap.UnitSlot));
                    if (string.IsNullOrWhiteSpace(dateText) && string.IsNullOrWhiteSpace(courseName)) continue;
                    var session = new CourseSession
                    {
                        DateText = dateText,
                        DateKey = ParseDateKey(dateText),
                        TimeText = timeText,
                        StartTime = ParseStartTime(timeText),
                        CourseName = courseName,
                        TeachingUnit = teachingUnit
                    };
                    if (string.IsNullOrWhiteSpace(session.DateKey) || string.IsNullOrWhiteSpace(session.CourseName)) continue;
                    result.Sessions.Add(session);
                }

                var afterTable = table.ElementsAfterSelf(W + "p").Select(GetText).Where(text => !string.IsNullOrWhiteSpace(text));
                result.Notes.AddRange(afterTable);
                if (result.Sessions.Count == 0) throw new InvalidDataException("课程表中没有可识别的课程记录。\n");
                return result;
            }
        }

        private static bool TryFindHeader(
            IList<XElement> rows,
            int columnCount,
            out int headerRowIndex,
            out HeaderMap map)
        {
            headerRowIndex = -1;
            map = null;
            for (var index = 0; index < Math.Min(rows.Count, 8); index++)
            {
                var candidate = HeaderMap.Create(ReadCells(rows[index]));
                if (!candidate.IsValid) continue;
                headerRowIndex = index;
                map = candidate;
                return true;
            }
            return false;
        }

        private static string[] MapRow(XElement row, HeaderMap map, string[] inherited)
        {
            var result = new string[map.Slots.Count];
            var cells = ReadCells(row);
            var slotIndex = 0;
            for (var cellIndex = 0; cellIndex < cells.Count && slotIndex < map.Slots.Count; cellIndex++)
            {
                var cell = cells[cellIndex];
                var targetSlot = slotIndex;
                if (cellIndex == cells.Count - 1)
                {
                    if (slotIndex <= map.CourseSlot &&
                        cell.StartColumn <= map.Slots[map.CourseSlot].StartColumn &&
                        cell.EndColumn >= map.Slots[map.CourseSlot].EndColumn)
                    {
                        targetSlot = map.CourseSlot;
                    }
                    else
                    {
                        for (var candidate = slotIndex; candidate < map.Slots.Count; candidate++)
                        {
                            if (map.Slots[candidate].EndColumn <= cell.EndColumn) targetSlot = candidate;
                        }
                    }
                }

                var slot = map.Slots[targetSlot];
                var text = cell.MergeContinuation ? inherited[targetSlot] : cell.Text;
                result[targetSlot] = text ?? string.Empty;
                if ((slot.Role == HeaderRole.Date || slot.Role == HeaderRole.CombinedDateTime) &&
                    !string.IsNullOrWhiteSpace(result[targetSlot]))
                {
                    inherited[targetSlot] = result[targetSlot];
                }

                slotIndex = targetSlot + 1;
                if (cellIndex + 1 < cells.Count)
                {
                    var nextColumn = cells[cellIndex + 1].StartColumn;
                    while (slotIndex < map.Slots.Count && map.Slots[slotIndex].EndColumn <= nextColumn)
                    {
                        slotIndex++;
                    }
                }
            }

            var dateSlot = map.DateSlot;
            if (dateSlot >= 0 && string.IsNullOrWhiteSpace(result[dateSlot]))
            {
                result[dateSlot] = inherited[dateSlot] ?? string.Empty;
            }
            return result;
        }

        private static List<CellInfo> ReadCells(XElement row)
        {
            var cells = new List<CellInfo>();
            var column = 0;
            foreach (var cell in row.Elements(W + "tc"))
            {
                var properties = cell.Element(W + "tcPr");
                var spanValue = (string)properties?.Element(W + "gridSpan")?.Attribute(W + "val");
                var span = int.TryParse(spanValue, out var parsedSpan) ? parsedSpan : 1;
                var merge = properties?.Element(W + "vMerge");
                var mergeValue = (string)merge?.Attribute(W + "val");
                cells.Add(new CellInfo
                {
                    StartColumn = column,
                    Span = Math.Max(1, span),
                    Text = Normalize(GetText(cell)),
                    MergeContinuation = merge != null && !string.Equals(mergeValue, "restart", StringComparison.OrdinalIgnoreCase)
                });
                column += Math.Max(1, span);
            }
            return cells;
        }

        private static int GetColumnCount(XElement table, IList<XElement> rows)
        {
            var gridCount = table.Element(W + "tblGrid")?.Elements(W + "gridCol").Count() ?? 0;
            var rowCount = rows.Count == 0 ? 0 : rows.Max(row => ReadCells(row).Sum(cell => cell.Span));
            return Math.Max(gridCount, rowCount);
        }

        private static string GetMappedText(string[] values, int slot)
        {
            return slot >= 0 && slot < values.Length ? values[slot] ?? string.Empty : string.Empty;
        }

        private static string JoinDistinct(params string[] values)
        {
            return string.Join(" ", values
                .Where(value => !string.IsNullOrWhiteSpace(value))
                .Distinct(StringComparer.Ordinal));
        }

        private static string GetText(XElement element)
        {
            return string.Concat(element.Descendants(W + "t").Select(node => node.Value));
        }

        private static string Normalize(string value)
        {
            return Regex.Replace(value ?? string.Empty, @"\s+", " ").Trim();
        }

        private static string ParseDateKey(string value)
        {
            var match = Regex.Match(
                value ?? string.Empty,
                @"(?<!\d)(?:(?:19|20)\d{2}\s*(?:年|[./-])\s*)?(\d{1,2})\s*(?:月|[./-])\s*(\d{1,2})\s*日?");
            return match.Success
                ? int.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture).ToString("00") + "-" + int.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture).ToString("00")
                : string.Empty;
        }

        private static TimeSpan? ParseStartTime(string value)
        {
            var match = Regex.Match(value ?? string.Empty, @"(?<!\d)(\d{1,2})[:：](\d{2})");
            if (!match.Success) return null;
            var hour = int.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture);
            var minute = int.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture);
            return hour <= 23 && minute <= 59 ? (TimeSpan?)new TimeSpan(hour, minute, 0) : null;
        }

        private sealed class HeaderMap
        {
            public int DateColumn { get; private set; } = -1;
            public int TimeColumn { get; private set; } = -1;
            public int CourseColumn { get; private set; } = -1;
            public int TeacherColumn { get; private set; } = -1;
            public int UnitColumn { get; private set; } = -1;
            public bool CombinedDateTime { get; private set; }
            public List<HeaderSlot> Slots { get; } = new List<HeaderSlot>();
            public int DateSlot => FindSlot(HeaderRole.Date, HeaderRole.CombinedDateTime);
            public int TimeSlot => FindSlot(HeaderRole.Time, HeaderRole.CombinedDateTime);
            public int CourseSlot => FindSlot(HeaderRole.Course);
            public int TeacherSlot => FindSlot(HeaderRole.Teacher);
            public int UnitSlot => FindSlot(HeaderRole.Unit);
            public bool IsValid => DateColumn >= 0 && CourseColumn >= 0 && (CombinedDateTime || TimeColumn >= 0);

            public static HeaderMap Create(IEnumerable<CellInfo> cells)
            {
                var cellList = cells.ToList();
                var map = new HeaderMap();
                foreach (var cell in cellList)
                {
                    var text = Compact(cell.Text);
                    if (string.IsNullOrWhiteSpace(text)) continue;

                    if (text == "日期" && cell.Span >= 2)
                    {
                        map.DateColumn = cell.StartColumn;
                        map.TimeColumn = cell.EndColumn - 1;
                    }
                    else if (text == "时间" && cell.Span >= 2)
                    {
                        map.DateColumn = cell.StartColumn;
                        map.TimeColumn = cell.EndColumn - 1;
                    }
                    else if (text.Contains("日期") && text.Contains("时间"))
                    {
                        map.DateColumn = cell.StartColumn;
                        map.TimeColumn = cell.StartColumn;
                        map.CombinedDateTime = true;
                    }
                    else if (text.Contains("时间安排") && cell.Span >= 2)
                    {
                        map.DateColumn = cell.StartColumn;
                        map.TimeColumn = cell.StartColumn + 1;
                    }
                    else
                    {
                        if (map.DateColumn < 0 && (text.Contains("日期") || text.Contains("日程"))) map.DateColumn = cell.StartColumn;
                        if (map.TimeColumn < 0 && text.Contains("时间")) map.TimeColumn = cell.StartColumn;
                    }

                    if (map.CourseColumn < 0 &&
                        (text.Contains("课程") || text.Contains("内容安排") || text == "内容" || text.Contains("培训内容") || text.Contains("教学内容")))
                    {
                        map.CourseColumn = cell.StartColumn;
                    }
                    if (map.TeacherColumn < 0 &&
                        (text.Contains("授课人") || text.Contains("教师") || text.Contains("教官") || text.Contains("主讲")))
                    {
                        map.TeacherColumn = cell.StartColumn;
                    }
                    if (map.UnitColumn < 0 && text.Contains("单位")) map.UnitColumn = cell.StartColumn;
                }
                map.BuildSlots(cellList);
                return map;
            }

            private void BuildSlots(IEnumerable<CellInfo> cells)
            {
                foreach (var cell in cells)
                {
                    if (CombinedDateTime && cell.StartColumn == DateColumn)
                    {
                        Slots.Add(new HeaderSlot(HeaderRole.CombinedDateTime, cell.StartColumn, cell.EndColumn));
                        continue;
                    }
                    if (!CombinedDateTime && cell.StartColumn == DateColumn &&
                        TimeColumn > cell.StartColumn && TimeColumn < cell.EndColumn)
                    {
                        Slots.Add(new HeaderSlot(HeaderRole.Date, cell.StartColumn, cell.StartColumn + 1));
                        for (var column = cell.StartColumn + 1; column < TimeColumn; column++)
                        {
                            Slots.Add(new HeaderSlot(HeaderRole.Other, column, column + 1));
                        }
                        Slots.Add(new HeaderSlot(HeaderRole.Time, TimeColumn, cell.EndColumn));
                        continue;
                    }

                    var role = HeaderRole.Other;
                    if (cell.StartColumn == DateColumn) role = HeaderRole.Date;
                    else if (cell.StartColumn == TimeColumn) role = HeaderRole.Time;
                    else if (cell.StartColumn == CourseColumn) role = HeaderRole.Course;
                    else if (cell.StartColumn == TeacherColumn) role = HeaderRole.Teacher;
                    else if (cell.StartColumn == UnitColumn) role = HeaderRole.Unit;
                    Slots.Add(new HeaderSlot(role, cell.StartColumn, cell.EndColumn));
                }
            }

            private int FindSlot(params HeaderRole[] roles)
            {
                for (var index = 0; index < Slots.Count; index++)
                {
                    if (roles.Contains(Slots[index].Role)) return index;
                }
                return -1;
            }
        }

        private sealed class CellInfo
        {
            public int StartColumn { get; set; }
            public int Span { get; set; }
            public int EndColumn => StartColumn + Span;
            public string Text { get; set; }
            public bool MergeContinuation { get; set; }
        }

        private sealed class HeaderSlot
        {
            public HeaderSlot(HeaderRole role, int startColumn, int endColumn)
            {
                Role = role;
                StartColumn = startColumn;
                EndColumn = endColumn;
            }

            public HeaderRole Role { get; }
            public int StartColumn { get; }
            public int EndColumn { get; }
        }

        private enum HeaderRole
        {
            Other,
            Date,
            Time,
            CombinedDateTime,
            Course,
            Teacher,
            Unit
        }

        private static string Compact(string value)
        {
            return Regex.Replace(value ?? string.Empty, @"[\s\u3000]+", string.Empty);
        }
    }
}
