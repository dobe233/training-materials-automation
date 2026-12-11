using System;
using System.IO;

namespace ExcelTemplateAutomationTool.Core.IO
{
    public static class SafeFilePromoter
    {
        public static void Promote(string temporaryFile, string finalFile)
        {
            if (string.IsNullOrWhiteSpace(temporaryFile) || !File.Exists(temporaryFile))
            {
                throw new IOException("临时输出文件未生成：" + temporaryFile);
            }

            if (string.IsNullOrWhiteSpace(finalFile))
            {
                throw new ArgumentException("最终输出路径不能为空。", nameof(finalFile));
            }

            var finalDirectory = Path.GetDirectoryName(Path.GetFullPath(finalFile));
            Directory.CreateDirectory(finalDirectory);

            var token = Guid.NewGuid().ToString("N");
            var incomingFile = Path.Combine(finalDirectory, "." + Path.GetFileName(finalFile) + ".incoming." + token);
            var backupFile = Path.Combine(finalDirectory, "." + Path.GetFileName(finalFile) + ".backup." + token);

            try
            {
                File.Copy(temporaryFile, incomingFile, true);
                FlushToDisk(incomingFile);

                if (File.Exists(finalFile))
                {
                    ReplaceExisting(incomingFile, finalFile, backupFile);
                }
                else
                {
                    File.Move(incomingFile, finalFile);
                }

                DeleteIfExists(temporaryFile);
            }
            finally
            {
                DeleteIfExists(incomingFile);
                if (File.Exists(finalFile))
                {
                    DeleteIfExists(backupFile);
                }
            }
        }

        private static void ReplaceExisting(string incomingFile, string finalFile, string backupFile)
        {
            try
            {
                File.Replace(incomingFile, finalFile, backupFile, true);
                return;
            }
            catch (PlatformNotSupportedException)
            {
            }
            catch (IOException)
            {
                if (!File.Exists(finalFile) || !File.Exists(incomingFile))
                {
                    RestoreBackupIfNeeded(finalFile, backupFile);
                    throw;
                }
            }

            File.Move(finalFile, backupFile);
            try
            {
                File.Move(incomingFile, finalFile);
            }
            catch
            {
                RestoreBackupIfNeeded(finalFile, backupFile);
                throw;
            }
        }

        private static void RestoreBackupIfNeeded(string finalFile, string backupFile)
        {
            if (!File.Exists(backupFile))
            {
                return;
            }

            if (File.Exists(finalFile))
            {
                File.Delete(finalFile);
            }

            File.Move(backupFile, finalFile);
        }

        private static void FlushToDisk(string path)
        {
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.Read))
            {
                stream.Flush(true);
            }
        }

        private static void DeleteIfExists(string path)
        {
            try
            {
                if (!string.IsNullOrWhiteSpace(path) && File.Exists(path))
                {
                    File.Delete(path);
                }
            }
            catch
            {
            }
        }
    }
}
