using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using ExcelTemplateAutomationTool.Core.Interfaces;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Word.Readers
{
    public sealed class LegacyDocCourseScheduleReader : ICourseScheduleReader
    {
        private readonly ICourseScheduleReader _docxReader;

        public LegacyDocCourseScheduleReader(ICourseScheduleReader docxReader = null)
        {
            _docxReader = docxReader ?? new DocxCourseScheduleReader();
        }

        public CourseScheduleData Read(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
            {
                throw new FileNotFoundException("课程表文件不存在。", path);
            }
            if (!string.Equals(Path.GetExtension(path), ".doc", StringComparison.OrdinalIgnoreCase))
            {
                throw new InvalidDataException("旧版 Word 课程表必须是 .doc 文件。");
            }

            path = Path.GetFullPath(path);
            var workDirectory = Path.Combine(Path.GetTempPath(), "ETAT", "CourseImport", Guid.NewGuid().ToString("N"));
            var stagedSourcePath = Path.Combine(workDirectory, "source.doc");
            var convertedPath = Path.Combine(workDirectory, "course.docx");
            Directory.CreateDirectory(workDirectory);
            try
            {
                File.Copy(path, stagedSourcePath, true);
                ConvertToDocx(stagedSourcePath, convertedPath);
                var result = _docxReader.Read(convertedPath);
                if (string.IsNullOrWhiteSpace(result.SourceTitle) ||
                    string.Equals(result.SourceTitle, "course", StringComparison.OrdinalIgnoreCase))
                {
                    result.SourceTitle = Path.GetFileNameWithoutExtension(path);
                }
                return result;
            }
            finally
            {
                DeleteDirectory(workDirectory);
            }
        }

        private static void ConvertToDocx(string sourcePath, string destinationPath)
        {
            object application = null;
            object documents = null;
            object document = null;
            var processId = 0;
            var existingProcessIds = GetWordProcessIds();
            try
            {
                var type = Type.GetTypeFromProgID("Word.Application")
                           ?? Type.GetTypeFromProgID("KWps.Application")
                           ?? Type.GetTypeFromProgID("Wps.Application");
                if (type == null) throw new InvalidOperationException("未检测到可用的 Microsoft Word 或 WPS 文字组件，无法读取 .doc 课程表。");

                application = Activator.CreateInstance(type);
                dynamic app = application;
                app.Visible = false;
                try { app.DisplayAlerts = 0; } catch { }
                processId = GetApplicationProcessId(application);
                documents = app.Documents;
                document = ((dynamic)documents).Open(sourcePath, false, true, false);
                Exception saveError = null;
                try { ((dynamic)document).SaveAs2(destinationPath, 16); }
                catch (Exception ex) { saveError = ex; }
                if (!File.Exists(destinationPath))
                {
                    try { ((dynamic)document).SaveAs(destinationPath, 16); }
                    catch (Exception ex) { if (saveError == null) saveError = ex; }
                }
                if (!WaitForFile(destinationPath, 3000))
                {
                    throw new IOException("Word/WPS 未生成课程表转换副本。", saveError);
                }
            }
            finally
            {
                try { if (document != null) ((dynamic)document).Close(false); } catch { }
                Release(document);
                Release(documents);
                try { if (application != null) ((dynamic)application).Quit(false); } catch { }
                Release(application);
                GC.Collect();
                GC.WaitForPendingFinalizers();
                EnsureProcessExited(processId, existingProcessIds);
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

        private static void EnsureProcessExited(int processId, HashSet<int> existingProcessIds)
        {
            var candidates = GetWordProcessIds();
            if (processId > 0) candidates.Add(processId);
            candidates.ExceptWith(existingProcessIds ?? new HashSet<int>());
            foreach (var candidate in candidates)
            {
                EnsureSingleProcessExited(candidate);
            }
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

        private static bool WaitForFile(string path, int timeoutMilliseconds)
        {
            var stopwatch = Stopwatch.StartNew();
            while (stopwatch.ElapsedMilliseconds < timeoutMilliseconds)
            {
                try
                {
                    if (File.Exists(path) && new FileInfo(path).Length > 0) return true;
                }
                catch
                {
                }
                System.Threading.Thread.Sleep(100);
            }
            return false;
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

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr windowHandle, out uint processId);
    }
}
