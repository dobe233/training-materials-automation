using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Threading;
using ExcelTemplateAutomationTool.Core.IO;
using ExcelTemplateAutomationTool.Core.Interfaces;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Word.WordInteropEngine
{
    public sealed class ComWordEngine : IWordEngine
    {
        private object _application;
        private object _document;
        private bool _closed = true;
        private string _diagnosticPath;
        private int _processId;
        private HashSet<int> _initialWordProcessIds = new HashSet<int>();
        private ManualTemplateDefinition _templateDefinition;

        public ManualGenerationResult Generate(ManualGenerationRequest request)
        {
            var result = new ManualGenerationResult();
            string tempDirectory = null;
            string tempTemplate = null;
            string tempDocx = null;
            string tempPdf = null;
            try
            {
                Validate(request);
                GenerationControl.Checkpoint(request.CancellationToken, request.Progress, 2, "正在校验学员手册输入");
                _templateDefinition = request.TemplateDefinition;
                _diagnosticPath = Path.Combine(ResolveLogDirectory(request.LogDirectory, request.OutputDirectory), DateTime.Now.ToString("yyyy-MM-dd") + ".log");
                Trace("开始生成手册");
                Directory.CreateDirectory(request.OutputDirectory);
                var safeName = Sanitize(request.OutputFileName);
                var token = Guid.NewGuid().ToString("N");
                tempDirectory = Path.Combine(Path.GetTempPath(), "ETAT", token);
                Directory.CreateDirectory(tempDirectory);
                tempTemplate = Path.Combine(tempDirectory, "template" + Path.GetExtension(request.TemplatePath));
                tempDocx = Path.Combine(tempDirectory, "result.docx");
                tempPdf = Path.Combine(tempDirectory, "result.pdf");

                File.Copy(request.TemplatePath, tempTemplate, true);
                Trace("准备从短临时路径打开模板");
                GenerationControl.Checkpoint(request.CancellationToken, request.Progress, 10, "正在启动 Word 或 WPS 并打开手册母版");
                Open(tempTemplate, request.TemplatePassword);
                Trace("模板已打开");
                dynamic document = _document;
                ValidateOriginalTemplateLayout(document);
                ValidateTemplateAnchors(document, request);
                GenerationControl.Checkpoint(request.CancellationToken, request.Progress, 20, "正在验证模板页面、密码和章节锚点");
                SaveAsProtectedDocx(document, tempDocx, request.OutputPassword);
                Trace("原版模板已另存为加密DOCX");
                var anchors = request.TemplateDefinition.Anchors;
                ReplaceAll(anchors.TrainingTitleText, request.TrainingTitle);
                ReplaceAll(anchors.TrainingDateText, FormatDateRange(request.StartDate, request.EndDate));
                foreach (var replacement in anchors.FixedReplacements ?? new List<ManualTextReplacement>())
                {
                    ReplaceAll(replacement.Source, replacement.Target);
                }
                ReplaceConfiguredText(
                    anchors.MealLocationTexts,
                    request.MealLocation,
                    "手册模板缺少已配置的就餐地点文本，模板版本可能不匹配。");
                ReplaceResidentCadreHeading(anchors, request.ResidentCadreUnit);
                ReplaceAssemblyTime(anchors.MorningAssemblyTimeText, request.MorningAssemblyTime);
                ReplaceAssemblyTime(anchors.AfternoonAssemblyTimeText, request.AfternoonAssemblyTime);
                ReplaceAssemblyTime(anchors.EveningAssemblyTimeText, request.EveningAssemblyTime);
                Trace("封面、就餐地点、驻班干部单位和三时段集合时间已写入");

                GenerationControl.Checkpoint(request.CancellationToken, request.Progress, 36, "正在写入班名、日期和集合时间");
                ReplaceCourseTable(request.CourseFilePath, request.CourseSessions, request.CourseNotes);
                Trace("课程表已替换");
                GenerationControl.Checkpoint(request.CancellationToken, request.Progress, 52, "正在写入课程安排");
                FillStudentTable(request.Students);
                Trace("学员表已写入");
                GenerationControl.Checkpoint(request.CancellationToken, request.Progress, 64, "正在写入学员分班和班长");
                FillOrganizerTable(request.Organizers);
                FillDutyTable(request.DutyAssignments, request.StartDate, request.EndDate);
                ExpandEvenPageNumberContainers();
                Trace("联系人和值班表已写入");
                GenerationControl.Checkpoint(request.CancellationToken, request.Progress, 74, "正在更新联系人、值班日期和页码");
                Trace("开始更新基础分页和字段");
                UpdateFieldsAndPagination();
                Trace("基础分页和字段已更新，开始更新自动目录");
                var tocEntryCount = UpdateNativeTableOfContents();
                Trace("分页、字段和目录已更新，目录条目数=" + tocEntryCount);
                GenerationControl.Checkpoint(request.CancellationToken, request.Progress, 82, "正在保存加密手册", false);
                document.Save();
                Trace("DOCX已保存");
                if (request.ExportPdf)
                {
                    request.Progress?.Invoke(new GenerationProgress(88, "正在导出学员手册 PDF", false));
                    document.ExportAsFixedFormat(tempPdf, 17);
                    Trace("PDF已导出");
                }
                Close();
                Trace("Word进程已关闭");
                EnsureEncryptedDocx(tempDocx, request.OutputPassword);

                GenerationControl.Checkpoint(request.CancellationToken, request.Progress, 94, "正在验证并整理手册成品");
                var extensions = request.ExportPdf ? new[] { ".docx", ".pdf" } : new[] { ".docx" };
                safeName = OutputVersionManager.ResolveBaseName(
                    request.OutputDirectory, safeName, extensions, request.OutputConflictPolicy);
                if (request.OutputConflictPolicy == OutputConflictPolicy.ArchiveExisting)
                {
                    OutputVersionManager.ArchiveExistingFiles(request.OutputDirectory, safeName, extensions);
                }
                var finalDocx = Path.Combine(request.OutputDirectory, safeName + ".docx");
                var finalPdf = Path.Combine(request.OutputDirectory, safeName + ".pdf");
                SafeFilePromoter.Promote(tempDocx, finalDocx);
                Delete(tempTemplate);
                result.OutputFile = finalDocx;
                if (request.ExportPdf)
                {
                    SafeFilePromoter.Promote(tempPdf, finalPdf);
                    result.PdfFile = finalPdf;
                }
                EnsureUnlocked(finalDocx);
                result.Success = true;
                DeleteDirectory(tempDirectory);
                Trace("最终文件已晋升");
                request.Progress?.Invoke(new GenerationProgress(100, "学员手册生成完成", false));
            }
            catch (OperationCanceledException)
            {
                Close();
                Delete(tempTemplate);
                Delete(tempDocx);
                Delete(tempPdf);
                DeleteDirectory(tempDirectory);
                result.Cancelled = true;
                result.ErrorMessage = "生成已取消，未写入新的成品文件。";
                Trace("手册生成已取消");
            }
            catch (Exception ex)
            {
                Close();
                Delete(tempTemplate);
                Delete(tempDocx);
                Delete(tempPdf);
                DeleteDirectory(tempDirectory);
                result.ErrorMessage = ex.Message;
                Trace("生成失败：" + ex);
            }
            return result;
        }

        public void Close()
        {
            if (_closed && _document == null && _application == null) return;
            try
            {
                if (_document != null) ((dynamic)_document).Close(false);
            }
            catch { }
            finally
            {
                Release(_document);
                _document = null;
                try { if (_application != null) ((dynamic)_application).Quit(); } catch { }
                Release(_application);
                _application = null;
                _closed = true;
                GC.Collect();
                GC.WaitForPendingFinalizers();
                EnsureProcessExited();
            }
        }

        public void Dispose() { Close(); }

        private void Open(string path, string password)
        {
            var type = Type.GetTypeFromProgID("Word.Application")
                       ?? Type.GetTypeFromProgID("KWps.Application")
                       ?? Type.GetTypeFromProgID("Wps.Application");
            if (type == null) throw new InvalidOperationException("未检测到 Microsoft Word 或 WPS 文字。\n");
            _initialWordProcessIds = GetWordProcessIds();
            _closed = false;
            _application = Activator.CreateInstance(type);
            dynamic app = _application;
            _processId = GetApplicationProcessId(app);
            app.Visible = false;
            app.DisplayAlerts = 0;
            try { app.AutomationSecurity = 3; } catch { }
            try { app.Options.UpdateLinksAtOpen = false; } catch { }
            try { app.Options.ConfirmConversions = false; } catch { }
            try { app.Options.PrintDrawingObjects = true; } catch { }
            try { app.Options.PrintBackgrounds = true; } catch { }
            try { app.Options.PrintDraft = false; } catch { }
            try { app.Options.ShowPicturePlaceHolders = false; } catch { }
            object documents = null;
            try
            {
                documents = app.Documents;
                _document = ((dynamic)documents).OpenNoRepairDialog(
                    FileName: path,
                    ConfirmConversions: false,
                    ReadOnly: false,
                    AddToRecentFiles: false,
                    PasswordDocument: password,
                    WritePasswordDocument: password,
                    Visible: false,
                    OpenAndRepair: false,
                    NoEncodingDialog: true);
                try
                {
                    if ((int)((dynamic)_document).ProtectionType != -1)
                    {
                        ((dynamic)_document).Unprotect(password);
                    }
                }
                catch
                {
                }
            }
            finally
            {
                Release(documents);
            }
        }

        private void ReplaceAll(string source, string value)
        {
            if (string.IsNullOrEmpty(source)) return;
            object range = null;
            object find = null;
            try
            {
                range = ((dynamic)_document).Content;
                find = ((dynamic)range).Find;
                dynamic f = find;
                f.ClearFormatting();
                f.Replacement.ClearFormatting();
                f.Execute(source, false, false, false, false, false, true, 1, false, value ?? string.Empty, 2);
            }
            finally
            {
                Release(find);
                Release(range);
            }
        }

        private void ReplaceAssemblyTime(string templateTime, TimeSpan? overrideTime)
        {
            if (overrideTime.HasValue)
            {
                ReplaceAll(templateTime, overrideTime.Value.ToString(@"hh\:mm"));
            }
        }

        private void ReplaceConfiguredText(IEnumerable<string> sourceTexts, string value, string missingAnchorMessage)
        {
            var replaced = false;
            foreach (var source in (sourceTexts ?? Enumerable.Empty<string>()).Where(item => !string.IsNullOrWhiteSpace(item)))
            {
                if (!ContainsText(_document, source)) continue;
                ReplaceAll(source, value);
                replaced = true;
            }

            if (!replaced) throw new InvalidDataException(missingAnchorMessage);
        }

        private void ReplaceResidentCadreHeading(ManualTemplateAnchors anchors, string unit)
        {
            var heading = (unit ?? string.Empty).Trim() + anchors.ResidentCadreHeadingSuffix;
            ReplaceConfiguredText(
                anchors.ResidentCadreHeadingTexts,
                heading,
                "手册模板缺少已配置的驻班干部单位标题，模板版本可能不匹配。");
        }

        private void ReplaceCourseTable(
            string coursePath,
            System.Collections.Generic.IList<CourseSession> sessions,
            System.Collections.Generic.IList<string> notes)
        {
            // All supported sources are parsed before generation. Rebuild the table from the
            // normalized records so DOC/DOCX page settings, column widths and direct formatting
            // cannot leak into the handbook template.
            ReplaceCourseTableFromSessions(sessions, notes);
        }

        private void ReplaceCourseTableFromSessions(
            System.Collections.Generic.IList<CourseSession> sessions,
            System.Collections.Generic.IList<string> notes)
        {
            if (sessions == null || sessions.Count == 0) throw new InvalidDataException("课程表没有可写入的课程记录。");

            object existingTable = null;
            object existingRange = null;
            object existingFont = null;
            object insertionRange = null;
            object tables = null;
            object newTable = null;
            var insertionPosition = -1;
            var styleName = string.Empty;
            var fontName = string.Empty;
            float fontSize = 0;
            var originalNotes = new List<string>();
            try
            {
                existingTable = FindCourseTable(_document);
                if (existingTable != null)
                {
                    existingRange = ((dynamic)existingTable).Range;
                    insertionPosition = (int)((dynamic)existingRange).Start;
                    try { styleName = Convert.ToString(((dynamic)existingTable).Style.NameLocal, CultureInfo.CurrentCulture); } catch { }
                    try
                    {
                        existingFont = ((dynamic)existingRange).Font;
                        fontName = Convert.ToString(((dynamic)existingFont).Name, CultureInfo.CurrentCulture);
                        fontSize = Convert.ToSingle(((dynamic)existingFont).Size, CultureInfo.InvariantCulture);
                    }
                    catch { }
                    originalNotes.AddRange(ExtractCourseNotes(Convert.ToString(((dynamic)existingRange).Text, CultureInfo.CurrentCulture)));
                    ((dynamic)existingTable).Delete();
                }
                else
                {
                    object organizerTable = null;
                    try
                    {
                        organizerTable = FindOrganizerTable(_document);
                        if (organizerTable == null) throw new InvalidDataException("手册模板缺少课程安排插入位置。");
                        var organizerStart = (int)((dynamic)organizerTable).Range.Start;
                        insertionPosition = FindCourseHeadingEndBefore(_document, organizerStart);
                    }
                    finally
                    {
                        Release(organizerTable);
                    }
                }

                if (insertionPosition < 0) throw new InvalidDataException("无法确定课程安排表的插入位置。");
                insertionRange = ((dynamic)_document).Range(insertionPosition, insertionPosition);
                tables = ((dynamic)_document).Tables;
                newTable = ((dynamic)tables).Add(insertionRange, sessions.Count + 1, 4);
                dynamic table = newTable;
                // A table inserted next to a heading can inherit that paragraph style.
                // Keep course cells at body level so they do not enter the native TOC.
                table.Range.Style = -1; // wdStyleNormal
                table.Range.ParagraphFormat.OutlineLevel = 10; // wdOutlineLevelBodyText
                if (!string.IsNullOrWhiteSpace(styleName))
                {
                    try { table.Style = styleName; } catch { }
                }
                try { table.AllowAutoFit = false; } catch { }
                try { table.Columns.Item(1).Width = 120f; } catch { }
                try { table.Columns.Item(2).Width = 124f; } catch { }
                try { table.Columns.Item(3).Width = 124f; } catch { }
                try { table.Columns.Item(4).Width = 112f; } catch { }
                try { table.Rows.LeftIndent = 0f; } catch { }
                try { table.Rows.Alignment = 0; } catch { }
                try { table.Borders.Enable = 0; } catch { }
                try { table.Rows.Item(1).HeadingFormat = 0; } catch { }
                SetCell(table, 1, 1, "时间");
                SetCell(table, 1, 2, string.Empty);
                SetCell(table, 1, 3, "课程");
                SetCell(table, 1, 4, "授课人/主持人");
                for (var index = 0; index < sessions.Count; index++)
                {
                    var session = sessions[index];
                    var row = index + 2;
                    var currentDateKey = GetCourseDateKey(session);
                    var previousDateKey = index == 0 ? null : GetCourseDateKey(sessions[index - 1]);
                    SetCell(table, row, 1, index == 0 || !string.Equals(currentDateKey, previousDateKey, StringComparison.Ordinal)
                        ? session.DateText
                        : string.Empty);
                    SetCell(table, row, 2, session.TimeText);
                    SetCell(table, row, 3, session.CourseName);
                    SetCell(table, row, 4, session.TeachingUnit);
                    try { table.Rows.Item(row).AllowBreakAcrossPages = 0; } catch { }
                }
                MergeCourseTableDateCells(table, sessions);
                MergeCourseHeaderTimeCells(table);
                if (!string.IsNullOrWhiteSpace(fontName) || fontSize > 0)
                {
                    object range = null;
                    object font = null;
                    try
                    {
                        range = table.Range;
                        font = ((dynamic)range).Font;
                        if (!string.IsNullOrWhiteSpace(fontName)) ((dynamic)font).Name = fontName;
                        if (fontSize > 0 && fontSize < 100) ((dynamic)font).Size = fontSize;
                    }
                    finally
                    {
                        Release(font);
                        Release(range);
                    }
                }
                FormatCourseTableCells(table, sessions.Count + 1);
                InsertCourseNotes(table, (notes ?? new List<string>()).Concat(originalNotes));
            }
            finally
            {
                Release(newTable);
                Release(tables);
                Release(insertionRange);
                Release(existingFont);
                Release(existingRange);
                Release(existingTable);
            }
        }

        private static IList<string> ExtractCourseNotes(string text)
        {
            return Regex.Matches(text ?? string.Empty, @"【备注】[^\r\a]*")
                .Cast<Match>()
                .Select(match => match.Value.Trim())
                .Where(value => !string.IsNullOrWhiteSpace(value))
                .Distinct(StringComparer.Ordinal)
                .ToList();
        }

        private static void MergeCourseTableDateCells(dynamic table, System.Collections.Generic.IList<CourseSession> sessions)
        {
            var start = 0;
            while (start < sessions.Count)
            {
                var key = GetCourseDateKey(sessions[start]);
                var end = start;
                while (end + 1 < sessions.Count)
                {
                    var nextKey = GetCourseDateKey(sessions[end + 1]);
                    if (!string.Equals(key, nextKey, StringComparison.Ordinal)) break;
                    end++;
                }
                if (end > start)
                {
                    object first = null;
                    object last = null;
                    try
                    {
                        first = table.Cell(start + 2, 1);
                        last = table.Cell(end + 2, 1);
                        ((dynamic)first).Merge(last);
                    }
                    finally
                    {
                        Release(last);
                        Release(first);
                    }
                }
                start = end + 1;
            }
        }

        private static string GetCourseDateKey(CourseSession session)
        {
            if (session == null) return string.Empty;
            return string.IsNullOrWhiteSpace(session.DateKey) ? session.DateText ?? string.Empty : session.DateKey;
        }

        private static void MergeCourseHeaderTimeCells(dynamic table)
        {
            object first = null;
            object second = null;
            try
            {
                first = table.Cell(1, 1);
                second = table.Cell(1, 2);
                ((dynamic)first).Merge(second);
                object range = null;
                try
                {
                    range = ((dynamic)first).Range;
                    ((dynamic)range).Text = "时间";
                }
                finally { Release(range); }
            }
            finally
            {
                Release(second);
                Release(first);
            }
        }

        private static void FormatCourseTableCells(dynamic table, int rowCount)
        {
            for (var row = 1; row <= rowCount; row++)
            {
                for (var column = 1; column <= 4; column++)
                {
                    object cell = null;
                    object range = null;
                    object paragraphFormat = null;
                    try
                    {
                        cell = table.Cell(row, column);
                        ((dynamic)cell).VerticalAlignment = 1;
                        range = ((dynamic)cell).Range;
                        paragraphFormat = ((dynamic)range).ParagraphFormat;
                        ((dynamic)paragraphFormat).Alignment = 0;
                        ((dynamic)paragraphFormat).SpaceAfter = 0f;
                    }
                    catch
                    {
                    }
                    finally
                    {
                        Release(paragraphFormat);
                        Release(range);
                        Release(cell);
                    }
                }
            }
        }

        private void InsertCourseNotes(dynamic table, IEnumerable<string> notes)
        {
            var values = (notes ?? Enumerable.Empty<string>())
                .Where(value => !string.IsNullOrWhiteSpace(value))
                .Select(value => value.Trim())
                .Distinct(StringComparer.Ordinal)
                .ToList();
            if (values.Count == 0) return;

            object tableRange = null;
            object insertionRange = null;
            try
            {
                tableRange = table.Range;
                var end = (int)((dynamic)tableRange).End;
                insertionRange = ((dynamic)_document).Range(end, end);
                ((dynamic)insertionRange).InsertAfter(string.Join("\r", values) + "\r");
            }
            finally
            {
                Release(insertionRange);
                Release(tableRange);
            }
        }

        private void FillStudentTable(System.Collections.Generic.IList<ManualPerson> students)
        {
            object table = null;
            try
            {
                table = FindTable(_document, "学号", "姓名", "性别");
                if (table == null) throw new InvalidDataException("手册模板缺少学员名单表。\n");
                dynamic t = table;
                while ((int)t.Columns.Count < 7) t.Columns.Add();
                var headers = new[] { "学号", "姓名", "性别", "单位", "房号", "班别", "备注" };
                for (var column = 1; column <= headers.Length; column++) SetCell(t, 1, column, headers[column - 1]);
                ResizeTableRowsPreservingFormat(t, Math.Max(2, students.Count + 1));
                for (var row = 2; row <= (int)t.Rows.Count; row++)
                {
                    var person = row - 2 < students.Count ? students[row - 2] : null;
                    var values = person == null ? new string[7] : new[]
                    {
                        person.StudentNo, person.Name, person.Gender, person.Position, person.RoomNo,
                        person.ClassName, person.IsClassLeader ? person.ClassName + "长" : person.Notes
                    };
                    for (var column = 1; column <= 7; column++) SetCell(t, row, column, values[column - 1]);
                    try { t.Rows.Item(row).AllowBreakAcrossPages = 0; } catch { }
                }
                try { t.Rows.Item(1).HeadingFormat = -1; } catch { }
            }
            finally { Release(table); }
        }

        private void FillOrganizerTable(System.Collections.Generic.IList<ManualPerson> organizers)
        {
            object table = null;
            try
            {
                table = FindOrganizerTable(_document);
                if (table == null) return;
                dynamic t = table;
                var count = organizers == null ? 0 : organizers.Count;
                ResizeTableRowsPreservingFormat(t, Math.Max(2, count + 1));
                for (var row = 2; row <= (int)t.Rows.Count; row++)
                {
                    var item = row - 2 < count ? organizers[row - 2] : null;
                    SetCell(t, row, 1, item == null ? string.Empty : item.Name);
                    if ((int)t.Columns.Count >= 2) SetCell(t, row, 2, item == null ? string.Empty : item.OrganizerPosition);
                    if ((int)t.Columns.Count >= 3) SetCell(t, row, 3, item == null ? string.Empty : item.Phone);
                    if ((int)t.Columns.Count >= 4) SetCell(t, row, 4, item == null ? string.Empty : item.RoomNo);
                }
            }
            finally { Release(table); }
        }

        private void FillDutyTable(
            System.Collections.Generic.IList<DutyAssignment> assignments,
            DateTime startDate,
            DateTime endDate)
        {
            object table = null;
            try
            {
                table = FindTable(_document, "日期", "值班");
                if (table == null) return;
                dynamic t = table;
                var firstDay = startDate.Date;
                var lastDay = endDate.Date;
                var dayCount = (lastDay - firstDay).Days + 1;
                ResizeTableRowsPreservingFormat(t, dayCount + 1);
                var count = assignments == null ? 0 : assignments.Count;
                for (var offset = 0; offset < dayCount; offset++)
                {
                    var row = offset + 2;
                    var date = firstDay.AddDays(offset);
                    var item = offset < count ? assignments[offset] : null;
                    var dateText = item == null || string.IsNullOrWhiteSpace(item.DateText)
                        ? date.ToString("M月d日", CultureInfo.GetCultureInfo("zh-CN"))
                        : item.DateText;
                    var weekdayText = item == null || string.IsNullOrWhiteSpace(item.DutyText)
                        ? ToChineseWeekday(date.DayOfWeek)
                        : item.DutyText;
                    if ((int)t.Columns.Count == 3)
                    {
                        SetCell(t, row, 1, dateText);
                        SetCell(t, row, 2, weekdayText);
                        SetCell(t, row, 3, item == null ? string.Empty : JoinNonBlank(item.Name, item.Phone));
                    }
                    else
                    {
                        SetCell(t, row, 1, dateText);
                        if ((int)t.Columns.Count >= 2) SetCell(t, row, 2, item == null ? string.Empty : item.Name);
                        if ((int)t.Columns.Count >= 3) SetCell(t, row, 3, item == null ? string.Empty : item.Phone);
                        if ((int)t.Columns.Count >= 4) SetCell(t, row, 4, weekdayText);
                    }
                }
            }
            finally { Release(table); }
        }

        private void ExpandEvenPageNumberContainers()
        {
            object sections = null;
            try
            {
                sections = ((dynamic)_document).Sections;
                dynamic sectionCollection = sections;
                for (var sectionIndex = 1; sectionIndex <= (int)sectionCollection.Count; sectionIndex++)
                {
                    object section = null;
                    object footers = null;
                    object footer = null;
                    object range = null;
                    object frames = null;
                    object shapes = null;
                    try
                    {
                        section = sectionCollection.Item(sectionIndex);
                        footers = ((dynamic)section).Footers;
                        footer = ((dynamic)footers).Item(3);
                        if (!(bool)((dynamic)footer).Exists) continue;

                        range = ((dynamic)footer).Range;
                        frames = ((dynamic)range).Frames;
                        dynamic frameCollection = frames;
                        for (var index = 1; index <= (int)frameCollection.Count; index++)
                        {
                            object frame = null;
                            try
                            {
                                frame = frameCollection.Item(index);
                                var width = Convert.ToDouble(((dynamic)frame).Width, CultureInfo.InvariantCulture);
                                if (width < 36d) ((dynamic)frame).Width = 36f;
                            }
                            finally { Release(frame); }
                        }

                        shapes = ((dynamic)footer).Shapes;
                        dynamic shapeCollection = shapes;
                        for (var index = 1; index <= (int)shapeCollection.Count; index++)
                        {
                            object shape = null;
                            try
                            {
                                shape = shapeCollection.Item(index);
                                if (!HasPageNumberField(shape)) continue;
                                object textFrame = null;
                                try
                                {
                                    textFrame = ((dynamic)shape).TextFrame;
                                    try { ((dynamic)textFrame).AutoSize = 0; } catch { }
                                }
                                finally { Release(textFrame); }
                                var width = Convert.ToDouble(((dynamic)shape).Width, CultureInfo.InvariantCulture);
                                if (width < 36d)
                                {
                                    try { ((dynamic)shape).LockAspectRatio = 0; } catch { }
                                    ((dynamic)shape).Width = 36f;
                                }
                            }
                            finally { Release(shape); }
                        }
                    }
                    finally
                    {
                        Release(shapes);
                        Release(frames);
                        Release(range);
                        Release(footer);
                        Release(footers);
                        Release(section);
                    }
                }
            }
            finally { Release(sections); }
        }

        private static bool HasPageNumberField(object shape)
        {
            object textFrame = null;
            object textRange = null;
            object fields = null;
            try
            {
                textFrame = ((dynamic)shape).TextFrame;
                textRange = ((dynamic)textFrame).TextRange;
                fields = ((dynamic)textRange).Fields;
                dynamic fieldCollection = fields;
                for (var index = 1; index <= (int)fieldCollection.Count; index++)
                {
                    object field = null;
                    object code = null;
                    try
                    {
                        field = fieldCollection.Item(index);
                        code = ((dynamic)field).Code;
                        var fieldCode = Convert.ToString(((dynamic)code).Text, CultureInfo.CurrentCulture);
                        if (Regex.IsMatch(fieldCode ?? string.Empty, @"\bPAGE\b", RegexOptions.IgnoreCase)) return true;
                    }
                    finally
                    {
                        Release(code);
                        Release(field);
                    }
                }
                return false;
            }
            catch
            {
                return false;
            }
            finally
            {
                Release(fields);
                Release(textRange);
                Release(textFrame);
            }
        }

        private static object FindTable(object document, string first, string second, string third = null, bool skipStudentTable = false)
        {
            dynamic tables = ((dynamic)document).Tables;
            for (var index = 1; index <= (int)tables.Count; index++)
            {
                object table = tables.Item(index);
                var text = Clean(((dynamic)table).Range.Text);
                var matches = text.Contains(first) && text.Contains(second) && (third == null || text.Contains(third));
                if (matches && (!skipStudentTable || !text.Contains("学号"))) return table;
                Release(table);
            }
            return null;
        }

        private static object FindCourseTable(object document)
        {
            dynamic tables = ((dynamic)document).Tables;
            for (var index = 1; index <= (int)tables.Count; index++)
            {
                object table = tables.Item(index);
                var text = Clean(((dynamic)table).Range.Text);
                var hasDate = text.Contains("日期") || text.Contains("时间");
                var hasCourse = text.Contains("课程") || text.Contains("内容");
                if (hasDate && hasCourse) return table;
                Release(table);
            }
            return null;
        }

        private static object FindNextTable(object document, int afterPosition)
        {
            object tablesObject = null;
            object candidate = null;
            try
            {
                tablesObject = ((dynamic)document).Tables;
                dynamic tables = tablesObject;
                var nearestStart = int.MaxValue;
                for (var index = 1; index <= (int)tables.Count; index++)
                {
                    object table = tables.Item(index);
                    var start = (int)((dynamic)table).Range.Start;
                    if (start > afterPosition && start < nearestStart)
                    {
                        Release(candidate);
                        candidate = table;
                        nearestStart = start;
                    }
                    else
                    {
                        Release(table);
                    }
                }

                var result = candidate;
                candidate = null;
                return result;
            }
            finally
            {
                Release(candidate);
                Release(tablesObject);
            }
        }

        private static int FindHeadingStartBeforeTable(object document, int searchStart, int tableStart)
        {
            object range = null;
            object paragraphs = null;
            try
            {
                range = ((dynamic)document).Range(searchStart, tableStart);
                paragraphs = ((dynamic)range).Paragraphs;
                dynamic collection = paragraphs;
                for (var index = (int)collection.Count; index >= 1; index--)
                {
                    object paragraph = null;
                    object paragraphRange = null;
                    try
                    {
                        paragraph = collection.Item(index);
                        paragraphRange = ((dynamic)paragraph).Range;
                        if (!string.IsNullOrWhiteSpace(Clean(((dynamic)paragraphRange).Text)))
                        {
                            return (int)((dynamic)paragraphRange).Start;
                        }
                    }
                    finally
                    {
                        Release(paragraphRange);
                        Release(paragraph);
                    }
                }

                return tableStart;
            }
            finally
            {
                Release(paragraphs);
                Release(range);
            }
        }

        private static int FindLastHeadingEndBefore(object document, string heading, int beforePosition)
        {
            object range = null;
            object find = null;
            object paragraphs = null;
            object paragraph = null;
            object paragraphRange = null;
            try
            {
                range = ((dynamic)document).Range(0, beforePosition);
                find = ((dynamic)range).Find;
                dynamic f = find;
                f.ClearFormatting();
                f.Text = heading;
                f.Forward = false;
                f.Wrap = 0;
                f.MatchCase = false;
                f.MatchWholeWord = false;
                f.MatchWildcards = false;
                if (!(bool)f.Execute()) return -1;

                paragraphs = ((dynamic)range).Paragraphs;
                paragraph = ((dynamic)paragraphs).Item(1);
                paragraphRange = ((dynamic)paragraph).Range;
                return (int)((dynamic)paragraphRange).End;
            }
            finally
            {
                Release(paragraphRange);
                Release(paragraph);
                Release(paragraphs);
                Release(find);
                Release(range);
            }
        }

        private int FindCourseHeadingEndBefore(object document, int beforePosition)
        {
            var headings = _templateDefinition?.Anchors?.CourseHeadings;
            if (headings == null) return -1;

            var result = -1;
            foreach (var heading in headings.Where(item => !string.IsNullOrWhiteSpace(item)))
            {
                result = Math.Max(result, FindLastHeadingEndBefore(document, heading, beforePosition));
            }

            return result;
        }

        private static bool ContainsText(object document, string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return false;

            object range = null;
            object find = null;
            try
            {
                range = ((dynamic)document).Content;
                find = ((dynamic)range).Find;
                dynamic f = find;
                f.ClearFormatting();
                f.Text = text;
                f.Forward = true;
                f.Wrap = 0;
                f.MatchCase = false;
                f.MatchWholeWord = false;
                f.MatchWildcards = false;
                return (bool)f.Execute();
            }
            finally
            {
                Release(find);
                Release(range);
            }
        }

        private void ValidateTemplateAnchors(object document, ManualGenerationRequest request)
        {
            var anchors = request.TemplateDefinition.Anchors;
            if (!ContainsText(document, anchors.TrainingTitleText))
            {
                throw new InvalidDataException("手册模板缺少培训班名称锚点，模板内容可能已被修改或版本不匹配。");
            }
            if (!ContainsText(document, anchors.TrainingDateText))
            {
                throw new InvalidDataException("手册模板缺少培训日期锚点，模板内容可能已被修改或版本不匹配。");
            }

            var timeAnchors = new[]
            {
                anchors.MorningAssemblyTimeText,
                anchors.AfternoonAssemblyTimeText,
                anchors.EveningAssemblyTimeText
            };
            foreach (var timeAnchor in timeAnchors.Where(item => !string.IsNullOrWhiteSpace(item)))
            {
                if (!ContainsText(document, timeAnchor))
                {
                    throw new InvalidDataException("手册模板缺少集合时间锚点 " + timeAnchor + "，模板内容可能已被修改或版本不匹配。");
                }
            }
            if (!(anchors.MealLocationTexts ?? new List<string>()).Any(item => ContainsText(document, item)))
            {
                throw new InvalidDataException("手册模板缺少就餐地点锚点，模板内容可能已被修改或版本不匹配。");
            }
            if (!(anchors.ResidentCadreHeadingTexts ?? new List<string>()).Any(item => ContainsText(document, item)))
            {
                throw new InvalidDataException("手册模板缺少驻班干部单位标题锚点，模板内容可能已被修改或版本不匹配。");
            }

            object organizerTable = null;
            object studentTable = null;
            object dutyTable = null;
            try
            {
                organizerTable = FindOrganizerTable(document);
                if (organizerTable == null)
                {
                    throw new InvalidDataException("手册模板缺少承办单位联系人表（姓名、职务、联系电话）。");
                }

                var organizerStart = (int)((dynamic)organizerTable).Range.Start;
                if (FindCourseHeadingEndBefore(document, organizerStart) < 0)
                {
                    throw new InvalidDataException("手册模板缺少配置中定义的课程安排章节标题。");
                }

                studentTable = FindTable(document, "学号", "姓名", "性别");
                if (studentTable == null)
                {
                    throw new InvalidDataException("手册模板缺少学员名单表（学号、姓名、性别）。");
                }

                dutyTable = FindTable(document, "日期", "值班");
                if (dutyTable == null)
                {
                    throw new InvalidDataException("手册模板缺少值班表（日期、值班）。");
                }
            }
            finally
            {
                Release(dutyTable);
                Release(studentTable);
                Release(organizerTable);
            }
        }

        private static object FindOrganizerTable(object document)
        {
            dynamic tables = ((dynamic)document).Tables;
            for (var index = 1; index <= (int)tables.Count; index++)
            {
                object table = tables.Item(index);
                var text = Clean(((dynamic)table).Range.Text);
                if (text.Contains("姓名") && text.Contains("职务") &&
                    (text.Contains("手机") || text.Contains("联系电话")) && !text.Contains("学号"))
                {
                    return table;
                }

                Release(table);
            }

            return null;
        }

        private static void ResizeTableRowsPreservingFormat(dynamic table, int requiredRowCount)
        {
            requiredRowCount = Math.Max(2, requiredRowCount);
            object templateRow = null;
            try
            {
                templateRow = table.Rows.Item(2);
                float templateHeight = 0;
                int templateHeightRule = 0;
                try { templateHeight = Convert.ToSingle(((dynamic)templateRow).Height, CultureInfo.InvariantCulture); } catch { }
                try { templateHeightRule = Convert.ToInt32(((dynamic)templateRow).HeightRule, CultureInfo.InvariantCulture); } catch { }

                while ((int)table.Rows.Count > requiredRowCount)
                {
                    object row = null;
                    try
                    {
                        row = table.Rows.Item(table.Rows.Count);
                        ((dynamic)row).Delete();
                    }
                    finally
                    {
                        Release(row);
                    }
                }

                while ((int)table.Rows.Count < requiredRowCount)
                {
                    object row = null;
                    try
                    {
                        row = table.Rows.Add();
                        if (templateHeight > 0 && templateHeight < 10000) ((dynamic)row).Height = templateHeight;
                        if (templateHeightRule >= 0) ((dynamic)row).HeightRule = templateHeightRule;
                        try { ((dynamic)row).AllowBreakAcrossPages = 0; } catch { }
                    }
                    finally
                    {
                        Release(row);
                    }
                }
            }
            finally
            {
                Release(templateRow);
            }
        }

        private static void SetCell(dynamic table, int row, int column, string value)
        {
            object cell = null;
            object range = null;
            try
            {
                cell = table.Cell(row, column);
                range = ((dynamic)cell).Range;
                ((dynamic)range).Text = value ?? string.Empty;
            }
            finally { Release(range); Release(cell); }
        }

        private void UpdateFieldsAndPagination()
        {
            dynamic document = _document;
            object collection = null;
            try { document.Repaginate(); } catch { }
            try
            {
                collection = document.Fields;
                dynamic fields = collection;
                for (var index = 1; index <= (int)fields.Count; index++)
                {
                    object field = null;
                    try
                    {
                        field = fields.Item(index);
                        if ((int)((dynamic)field).Type != 13) ((dynamic)field).Update(); // wdFieldTOC is refreshed separately.
                    }
                    finally
                    {
                        Release(field);
                    }
                }
            }
            catch { }
            finally { Release(collection); }
            try { document.Repaginate(); } catch { }
        }

        private int UpdateNativeTableOfContents()
        {
            object tables = null;
            object table = null;
            object result = null;
            try
            {
                dynamic document = _document;
                tables = document.TablesOfContents;
                if ((int)((dynamic)tables).Count != 1)
                {
                    throw new InvalidDataException("手册母版应包含一个基于正文标题的自动目录。");
                }

                table = ((dynamic)tables).Item(1);
                // Update the headings first; the refreshed directory can itself change pagination.
                ((dynamic)table).Update();
                document.Repaginate();
                ((dynamic)table).UpdatePageNumbers();

                result = ((dynamic)table).Range;
                var entries = ((string)((dynamic)result).Text ?? string.Empty)
                    .Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)
                    .Count(line => Regex.IsMatch(line, @"\t\d+\s*$", RegexOptions.CultureInvariant));
                if (entries == 0)
                {
                    throw new InvalidDataException("未从手册正文识别出带页码的目录条目。");
                }
                var expected = _templateDefinition.ExpectedTocEntryCount;
                if (expected > 0 && entries != expected)
                {
                    throw new InvalidDataException($"自动目录应包含 {expected} 个标题，实际识别到 {entries} 个；请检查母版标题。");
                }
                return entries;
            }
            finally
            {
                Release(result);
                Release(table);
                Release(tables);
            }
        }

        private static string Clean(string value)
        {
            var withoutCellMarkers = (value ?? string.Empty).Replace("\r", string.Empty).Replace("\a", string.Empty);
            return Regex.Replace(withoutCellMarkers, @"[\s\u3000]+", string.Empty);
        }
        private static string JoinNonBlank(string first, string second)
        {
            return string.Join(" ", new[] { first, second }.Where(item => !string.IsNullOrWhiteSpace(item)));
        }
        private static string ToChineseWeekday(DayOfWeek dayOfWeek)
        {
            var names = new[] { "星期日", "星期一", "星期二", "星期三", "星期四", "星期五", "星期六" };
            return names[(int)dayOfWeek];
        }
        private static string FormatDateRange(DateTime start, DateTime end) { return start.ToString("yyyy年M月d日", CultureInfo.GetCultureInfo("zh-CN")) + "--" + end.ToString("M月d日", CultureInfo.GetCultureInfo("zh-CN")); }

        private static void Validate(ManualGenerationRequest request)
        {
            if (request == null) throw new ArgumentNullException(nameof(request));
            if (request.TemplateDefinition == null) throw new InvalidDataException("未加载手册模板配置。");
            if (string.IsNullOrWhiteSpace(request.TemplateDefinition.TemplateId) ||
                string.IsNullOrWhiteSpace(request.TemplateDefinition.Version))
            {
                throw new InvalidDataException("手册模板配置缺少模板编号或版本号。");
            }
            if (request.TemplateDefinition.Anchors == null)
            {
                throw new InvalidDataException("手册模板配置缺少锚点定义。");
            }
            if (!File.Exists(request.TemplatePath)) throw new FileNotFoundException("手册模板不存在。", request.TemplatePath);
            if (!File.Exists(request.CourseFilePath)) throw new FileNotFoundException("课程表不存在。", request.CourseFilePath);
            if (string.IsNullOrWhiteSpace(request.TrainingTitle)) throw new InvalidDataException("培训班名称不能为空。\n");
            if (string.IsNullOrWhiteSpace(request.MealLocation)) throw new InvalidDataException("就餐安排地点不能为空。");
            if (string.IsNullOrWhiteSpace(request.ResidentCadreUnit)) throw new InvalidDataException("驻班干部单位来源不能为空。");
            if (request.Students == null || request.Students.Count == 0) throw new InvalidDataException("学员名单不能为空。\n");
            if (request.EndDate.Date < request.StartDate.Date) throw new InvalidDataException("培训结束日期不能早于开始日期。");
            if (!string.Equals(request.TemplatePassword, request.TemplateDefinition.TemplatePassword, StringComparison.Ordinal) ||
                !string.Equals(request.OutputPassword, request.TemplateDefinition.OutputPassword, StringComparison.Ordinal))
            {
                throw new InvalidDataException("手册模板或成品密码与当前模板配置不一致。");
            }
        }

        private static void SaveAsProtectedDocx(dynamic document, string path, string password)
        {
            document.SaveAs2(
                FileName: path,
                FileFormat: 16,
                LockComments: false,
                Password: password,
                AddToRecentFiles: false,
                WritePassword: password,
                ReadOnlyRecommended: false,
                EmbedTrueTypeFonts: true,
                SaveNativePictureFormat: false,
                SaveFormsData: false,
                SaveAsAOCELetter: false);
        }

        private static void ValidateOriginalTemplateLayout(dynamic document)
        {
            object section = null;
            object pageSetup = null;
            try
            {
                section = document.Sections.Item(1);
                pageSetup = ((dynamic)section).PageSetup;
                var width = Convert.ToDouble(((dynamic)pageSetup).PageWidth, CultureInfo.InvariantCulture);
                var height = Convert.ToDouble(((dynamic)pageSetup).PageHeight, CultureInfo.InvariantCulture);
                if (width < 590 || width > 600 || height < 802 || height > 814)
                {
                    throw new InvalidDataException("手册母版页面尺寸不是原版 210×285 mm，已停止生成以避免格式失真。");
                }
            }
            finally
            {
                Release(pageSetup);
                Release(section);
            }
        }

        private static void EnsureEncryptedDocx(string path, string password)
        {
            if (string.IsNullOrWhiteSpace(password)) return;
            var expected = new byte[] { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 };
            var actual = new byte[expected.Length];
            using (var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read))
            {
                if (stream.Read(actual, 0, actual.Length) != actual.Length || !actual.SequenceEqual(expected))
                {
                    throw new InvalidDataException("Word 未按要求给成品设置打开密码，已停止输出。");
                }
            }
        }

        private static string Sanitize(string value)
        {
            var name = string.IsNullOrWhiteSpace(value) ? "学员手册" : value.Trim();
            return new string(name.Select(ch => Path.GetInvalidFileNameChars().Contains(ch) ? '_' : ch).ToArray()).TrimEnd('.');
        }

        private static void EnsureUnlocked(string path)
        {
            using (File.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) { }
        }

        private static void Delete(string path) { if (!string.IsNullOrWhiteSpace(path) && File.Exists(path)) File.Delete(path); }
        private static void DeleteDirectory(string path)
        {
            try
            {
                if (!string.IsNullOrWhiteSpace(path) && Directory.Exists(path)) Directory.Delete(path, true);
            }
            catch
            {
            }
        }

        private static string ResolveLogDirectory(string logDirectory, string outputDirectory)
        {
            if (!string.IsNullOrWhiteSpace(logDirectory)) return logDirectory;
            var outputParent = Directory.GetParent(outputDirectory);
            return Path.Combine(outputParent == null ? outputDirectory : outputParent.FullName, "Logs");
        }
        private static void Release(object value)
        {
            try
            {
                if (value != null && Marshal.IsComObject(value)) Marshal.FinalReleaseComObject(value);
            }
            catch (InvalidComObjectException)
            {
            }
            catch (COMException)
            {
            }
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

        private void EnsureProcessExited()
        {
            var processId = _processId;
            _processId = 0;
            var candidates = GetWordProcessIds();
            if (processId > 0) candidates.Add(processId);
            candidates.ExceptWith(_initialWordProcessIds ?? new HashSet<int>());
            _initialWordProcessIds = new HashSet<int>();
            foreach (var candidate in candidates) EnsureSingleProcessExited(candidate);
        }

        private static HashSet<int> GetWordProcessIds()
        {
            var result = new HashSet<int>();
            foreach (var name in new[] { "WINWORD", "wps" })
            {
                Process[] processes;
                try { processes = Process.GetProcessesByName(name); }
                catch { continue; }
                foreach (var process in processes)
                {
                    using (process) result.Add(process.Id);
                }
            }
            return result;
        }

        private static void EnsureSingleProcessExited(int processId)
        {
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

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr windowHandle, out uint processId);

        private void Trace(string message)
        {
            if (string.IsNullOrWhiteSpace(_diagnosticPath)) return;
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(_diagnosticPath));
                File.AppendAllText(_diagnosticPath, DateTime.Now.ToString("s") + " [Word] " + message + Environment.NewLine);
            }
            catch
            {
            }
        }
    }
}
