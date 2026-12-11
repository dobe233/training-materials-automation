using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Xml.Linq;
using System.Threading;
using ExcelTemplateAutomationTool.Core.IO;
using ExcelTemplateAutomationTool.Core.Interfaces;
using ExcelTemplateAutomationTool.Core.Models;
using ExcelTemplateAutomationTool.Word.Validation;

namespace ExcelTemplateAutomationTool.Word.WordInteropEngine
{
    public sealed class ComSeatCardEngine : ISeatCardEngine
    {
        private object _application;
        private object _document;
        private bool _closed = true;
        private string _diagnosticPath;

        public SeatCardGenerationResult Generate(SeatCardGenerationRequest request)
        {
            var result = new SeatCardGenerationResult();
            string tempDirectory = null;
            string tempOutput = null;
            try
            {
                Validate(request);
                GenerationControl.Checkpoint(request.CancellationToken, request.Progress, 3, "正在校验座位牌输入");
                var people = request.People.Where(item => item != null && !string.IsNullOrWhiteSpace(item.Name)).ToList();
                _diagnosticPath = Path.Combine(ResolveLogDirectory(request.LogDirectory, request.OutputDirectory), DateTime.Now.ToString("yyyy-MM-dd") + ".log");
                Trace("开始生成座位牌，共 " + people.Count + " 人");

                Directory.CreateDirectory(request.OutputDirectory);
                tempDirectory = Path.Combine(Path.GetTempPath(), "ETAT", "SeatCard", Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(tempDirectory);
                tempOutput = Path.Combine(tempDirectory, Guid.NewGuid().ToString("N") + ".docx");
                var outputBaseName = Sanitize(request.OutputFileName);
                File.Copy(request.TemplatePath, tempOutput, true);
                GenerationControl.Checkpoint(request.CancellationToken, request.Progress, 12, "正在复制座位牌母版");
                BuildDocument(tempOutput, people, request.Template.StaffMarker, request.CancellationToken, request.Progress);
                GenerationControl.Checkpoint(request.CancellationToken, request.Progress, 52, "正在校验左右姓名和学号");
                ValidateGeneratedContent(tempOutput, people, request.Template.StaffMarker);

                GenerationControl.Checkpoint(request.CancellationToken, request.Progress, 64, "正在启动 Word 或 WPS 检查分页");
                Open(tempOutput, true);
                dynamic document = _document;
                object tablesObject = null;
                try
                {
                    tablesObject = document.Tables;
                    dynamic tables = tablesObject;
                    if ((int)tables.Count != people.Count)
                    {
                        throw new InvalidDataException("座位牌表格校验失败：应生成 " + people.Count + " 张，实际为 " + tables.Count + " 张。");
                    }
                }
                finally
                {
                    Release(tablesObject);
                }

                GenerationControl.Checkpoint(request.CancellationToken, request.Progress, 74, "正在重新分页并核对页数", false);
                try { document.Repaginate(); } catch { }
                result.PageCount = TryGetPageCount(document);
                if (result.PageCount != people.Count)
                {
                    throw new InvalidDataException("座位牌分页校验失败：应生成 " + people.Count + " 页，实际为 " + result.PageCount + " 页。");
                }

                Close();
                GenerationControl.Checkpoint(request.CancellationToken, request.Progress, 91, "正在整理座位牌成品");
                outputBaseName = OutputVersionManager.ResolveBaseName(
                    request.OutputDirectory, outputBaseName, new[] { ".docx" }, request.OutputConflictPolicy);
                if (request.OutputConflictPolicy == OutputConflictPolicy.ArchiveExisting)
                {
                    OutputVersionManager.ArchiveExistingFiles(request.OutputDirectory, outputBaseName, new[] { ".docx" });
                }
                var finalOutput = Path.Combine(request.OutputDirectory, outputBaseName + ".docx");
                SafeFilePromoter.Promote(tempOutput, finalOutput);
                tempOutput = null;
                EnsureUnlocked(finalOutput);
                DeleteDirectory(tempDirectory);
                tempDirectory = null;

                result.Success = true;
                result.OutputFile = finalOutput;
                result.GeneratedCount = people.Count;
                Trace("座位牌生成完成：" + finalOutput);
                request.Progress?.Invoke(new GenerationProgress(100, "座位牌生成完成", false));
            }
            catch (OperationCanceledException)
            {
                Close();
                Delete(tempOutput);
                DeleteDirectory(tempDirectory);
                result.Cancelled = true;
                result.ErrorMessage = "生成已取消，未写入新的成品文件。";
                Trace("座位牌生成已取消");
            }
            catch (Exception ex)
            {
                Close();
                Delete(tempOutput);
                DeleteDirectory(tempDirectory);
                result.ErrorMessage = ex.Message;
                Trace("座位牌生成失败：" + ex);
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
            catch
            {
            }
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
            }
        }

        public void Dispose()
        {
            Close();
        }

        private void Open(string path, bool readOnly)
        {
            var type = Type.GetTypeFromProgID("Word.Application")
                       ?? Type.GetTypeFromProgID("KWps.Application")
                       ?? Type.GetTypeFromProgID("Wps.Application");
            if (type == null)
            {
                throw new InvalidOperationException("未检测到 Microsoft Word 或 WPS 文字。");
            }

            _application = Activator.CreateInstance(type);
            _closed = false;
            dynamic app = _application;
            app.Visible = false;
            app.DisplayAlerts = 0;
            try { app.AutomationSecurity = 3; } catch { }

            object documents = null;
            try
            {
                documents = app.Documents;
                _document = ((dynamic)documents).Open(path, false, readOnly, false);
            }
            finally
            {
                Release(documents);
            }
        }

        private static void BuildDocument(
            string path,
            IList<ManualPerson> people,
            string staffMarker,
            CancellationToken cancellationToken,
            Action<GenerationProgress> progress)
        {
            var word = (XNamespace)"http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            XDocument documentXml;
            using (var archive = ZipFile.Open(path, ZipArchiveMode.Update))
            {
                var entry = archive.GetEntry("word/document.xml");
                if (entry == null) throw new InvalidDataException("座位牌模板缺少 Word 主文档内容。");
                using (var stream = entry.Open())
                {
                    documentXml = XDocument.Load(stream, LoadOptions.PreserveWhitespace);
                }

                var body = documentXml.Root?.Element(word + "body");
                var templateTable = body?.Elements(word + "tbl").SingleOrDefault();
                var bodySection = body?.Element(word + "sectPr");
                var finalParagraph = body?.Elements(word + "p").LastOrDefault();
                if (body == null || templateTable == null || bodySection == null)
                {
                    throw new InvalidDataException("座位牌模板必须且只能包含一个格式表格和完整页面设置。");
                }

                var generatedContent = new List<XElement>();
                for (var index = 0; index < people.Count; index++)
                {
                    if (index == 0 || index % 10 == 0)
                    {
                        var percentage = 18 + (int)Math.Round(28d * index / Math.Max(1, people.Count));
                        GenerationControl.Checkpoint(cancellationToken, progress, percentage,
                            "正在生成座位牌 " + (index + 1) + "/" + people.Count);
                    }
                    var person = people[index];
                    var table = new XElement(templateTable);
                    var cells = table.Descendants(word + "tc").Take(4).ToList();
                    if (cells.Count != 4)
                    {
                        throw new InvalidDataException("座位牌模板表格必须包含一行四列。");
                    }

                    var studentNo = string.Equals((person.StudentNo ?? string.Empty).Trim(), staffMarker ?? "工作人员", StringComparison.Ordinal)
                        ? string.Empty
                        : person.StudentNo ?? string.Empty;
                    SetCellText(cells[0], studentNo, word);
                    SetCellText(cells[1], person.Name, word);
                    SetCellText(cells[2], person.Name, word);
                    SetCellText(cells[3], studentNo, word);
                    generatedContent.Add(table);

                    if (index < people.Count - 1)
                    {
                        generatedContent.Add(CreateSectionBreak(bodySection, word));
                    }
                }

                generatedContent.Add(finalParagraph == null ? CreateFinalParagraph(word) : new XElement(finalParagraph));
                generatedContent.Add(new XElement(bodySection));
                body.RemoveNodes();
                body.Add(generatedContent);

                entry.Delete();
                var replacement = archive.CreateEntry("word/document.xml", CompressionLevel.Optimal);
                using (var stream = replacement.Open())
                {
                    documentXml.Save(stream, SaveOptions.DisableFormatting);
                }
            }
        }

        private static XElement CreateSectionBreak(XElement bodySection, XNamespace word)
        {
            var section = new XElement(bodySection);
            section.Elements(word + "type").Remove();
            return new XElement(word + "p", new XElement(word + "pPr", section));
        }

        private static XElement CreateFinalParagraph(XNamespace word)
        {
            return new XElement(word + "p",
                new XElement(word + "pPr",
                    new XElement(word + "spacing",
                        new XAttribute(word + "before", "0"),
                        new XAttribute(word + "after", "0"),
                        new XAttribute(word + "line", "20"),
                        new XAttribute(word + "lineRule", "exact")),
                    new XElement(word + "rPr",
                        new XElement(word + "sz", new XAttribute(word + "val", "2")),
                    new XElement(word + "szCs", new XAttribute(word + "val", "2")))));
        }

        private static void ValidateGeneratedContent(string path, IList<ManualPerson> people, string staffMarker)
        {
            var word = (XNamespace)"http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            XDocument documentXml;
            using (var archive = ZipFile.OpenRead(path))
            {
                var entry = archive.GetEntry("word/document.xml");
                if (entry == null) throw new InvalidDataException("座位牌内容校验失败：Word 主文档不存在。");
                using (var stream = entry.Open())
                {
                    documentXml = XDocument.Load(stream);
                }
            }

            var tables = documentXml.Root?
                .Element(word + "body")?
                .Elements(word + "tbl")
                .ToList() ?? new List<XElement>();
            if (tables.Count != people.Count)
            {
                throw new InvalidDataException("座位牌内容校验失败：应生成 " + people.Count + " 张，实际为 " + tables.Count + " 张。");
            }

            for (var index = 0; index < people.Count; index++)
            {
                var cells = tables[index].Descendants(word + "tc").Take(4).ToList();
                if (cells.Count != 4)
                {
                    throw new InvalidDataException("第 " + (index + 1) + " 张座位牌内容校验失败：表格不是四列。");
                }

                var person = people[index];
                var expectedStudentNo = string.Equals(
                    (person.StudentNo ?? string.Empty).Trim(),
                    staffMarker ?? "工作人员",
                    StringComparison.Ordinal)
                    ? string.Empty
                    : person.StudentNo ?? string.Empty;
                var expectedName = person.Name ?? string.Empty;

                var leftStudentNo = ReadCellText(cells[0], word);
                var leftName = ReadCellText(cells[1], word);
                var rightName = ReadCellText(cells[2], word);
                var rightStudentNo = ReadCellText(cells[3], word);
                if (!string.Equals(leftStudentNo, expectedStudentNo, StringComparison.Ordinal)
                    || !string.Equals(rightStudentNo, expectedStudentNo, StringComparison.Ordinal)
                    || !string.Equals(leftName, expectedName, StringComparison.Ordinal)
                    || !string.Equals(rightName, expectedName, StringComparison.Ordinal))
                {
                    throw new InvalidDataException(
                        "第 " + (index + 1) + " 张座位牌内容校验失败：左右姓名或学号不一致。");
                }
            }
        }

        private static string ReadCellText(XElement cell, XNamespace word)
        {
            return string.Concat(cell.Descendants(word + "t").Select(node => node.Value));
        }

        private static void SetCellText(XElement cell, string value, XNamespace word)
        {
            var textNodes = cell.Descendants(word + "t").ToList();
            if (textNodes.Count == 0)
            {
                throw new InvalidDataException("座位牌模板单元格缺少可替换文字。");
            }

            var cellText = value ?? string.Empty;
            if (cellText.Length == 0)
            {
                foreach (var textNode in textNodes) textNode.Remove();
                return;
            }

            textNodes[0].Value = cellText;
            textNodes[0].SetAttributeValue(XNamespace.Xml + "space", null);
            foreach (var extraText in textNodes.Skip(1)) extraText.Remove();
        }

        private static int TryGetPageCount(dynamic document)
        {
            try { return (int)document.ComputeStatistics(2); }
            catch { return 0; }
        }

        private static void Validate(SeatCardGenerationRequest request)
        {
            if (request == null) throw new ArgumentNullException(nameof(request));
            var templateValidation = new SeatCardTemplateValidator().Validate(request.Template, request.TemplatePath);
            if (!templateValidation.IsValid) throw new InvalidDataException(templateValidation.ToString());
            if (string.IsNullOrWhiteSpace(request.OutputDirectory)) throw new InvalidDataException("座位牌输出目录不能为空。");
            if (request.People == null || !request.People.Any(item => item != null && !string.IsNullOrWhiteSpace(item.Name)))
            {
                throw new InvalidDataException("签到表中没有可生成座位牌的人员。");
            }
        }

        private static string Sanitize(string value)
        {
            var name = string.IsNullOrWhiteSpace(value) ? "座位牌" : value.Trim();
            return new string(name.Select(ch => Path.GetInvalidFileNameChars().Contains(ch) ? '_' : ch).ToArray()).TrimEnd('.');
        }

        private static void EnsureUnlocked(string path)
        {
            using (File.Open(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) { }
        }

        private static void Delete(string path)
        {
            if (!string.IsNullOrWhiteSpace(path) && File.Exists(path)) File.Delete(path);
        }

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
            if (value != null && Marshal.IsComObject(value)) Marshal.FinalReleaseComObject(value);
        }

        private void Trace(string message)
        {
            if (string.IsNullOrWhiteSpace(_diagnosticPath)) return;
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(_diagnosticPath));
                File.AppendAllText(_diagnosticPath,
                    DateTime.Now.ToString("s") + " [SeatCard] " + message + Environment.NewLine);
            }
            catch
            {
            }
        }
    }
}
