using System;
using System.IO;
using System.Runtime.InteropServices;

namespace ExcelTemplateAutomationTool.Tests
{
    internal static class LegacyWordPdfRunner
    {
        public static int Export(string inputPath, string outputPath, string password)
        {
            object application = null;
            object documents = null;
            object document = null;
            try
            {
                inputPath = Path.GetFullPath(inputPath);
                outputPath = Path.GetFullPath(outputPath);
                Directory.CreateDirectory(Path.GetDirectoryName(outputPath));
                var type = Type.GetTypeFromProgID("Word.Application")
                           ?? Type.GetTypeFromProgID("KWps.Application")
                           ?? Type.GetTypeFromProgID("Wps.Application");
                if (type == null) throw new InvalidOperationException("未检测到 Microsoft Word 或 WPS 文字。");
                application = Activator.CreateInstance(type);
                dynamic app = application;
                app.Visible = false;
                app.DisplayAlerts = 0;
                try { app.AutomationSecurity = 3; } catch { }
                try { app.Options.UpdateLinksAtOpen = false; } catch { }
                try { app.Options.ConfirmConversions = false; } catch { }
                documents = app.Documents;
                document = ((dynamic)documents).OpenNoRepairDialog(
                    FileName: inputPath,
                    ConfirmConversions: false,
                    ReadOnly: true,
                    AddToRecentFiles: false,
                    PasswordDocument: password,
                    WritePasswordDocument: password,
                    Visible: false,
                    OpenAndRepair: false,
                    NoEncodingDialog: true);
                ((dynamic)document).ExportAsFixedFormat(outputPath, 17);
                Console.WriteLine(outputPath);
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("FAIL legacy Word PDF export - " + ex.Message);
                return 1;
            }
            finally
            {
                if (document != null)
                {
                    try { ((dynamic)document).Close(false); } catch { }
                }
                Release(document);
                Release(documents);
                if (application != null)
                {
                    try { ((dynamic)application).Quit(); } catch { }
                }
                Release(application);
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        private static void Release(object value)
        {
            if (value != null && Marshal.IsComObject(value)) Marshal.FinalReleaseComObject(value);
        }
    }
}
