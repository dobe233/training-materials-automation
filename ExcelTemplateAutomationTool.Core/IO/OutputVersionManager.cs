using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Core.IO
{
    public static class OutputVersionManager
    {
        public static string ResolveBaseName(
            string outputDirectory,
            string requestedBaseName,
            IEnumerable<string> extensions,
            OutputConflictPolicy policy)
        {
            var normalizedExtensions = NormalizeExtensions(extensions);
            if (policy != OutputConflictPolicy.AutoNumber ||
                !AnyExists(outputDirectory, requestedBaseName, normalizedExtensions))
            {
                return requestedBaseName;
            }

            for (var number = 2; number < 10000; number++)
            {
                var candidate = requestedBaseName + "（" + number.ToString(CultureInfo.InvariantCulture) + "）";
                if (!AnyExists(outputDirectory, candidate, normalizedExtensions))
                {
                    return candidate;
                }
            }

            throw new IOException("同名文件自动编号已超过允许范围。");
        }

        public static void ArchiveExistingFiles(
            string outputDirectory,
            string baseName,
            IEnumerable<string> extensions)
        {
            var existingFiles = NormalizeExtensions(extensions)
                .Select(extension => Path.Combine(outputDirectory, baseName + extension))
                .Where(File.Exists)
                .ToList();
            if (existingFiles.Count == 0)
            {
                return;
            }

            var archiveDirectory = Path.Combine(outputDirectory, "历史版本");
            Directory.CreateDirectory(archiveDirectory);
            var stamp = DateTime.Now.ToString("yyyyMMdd-HHmmss", CultureInfo.InvariantCulture);
            foreach (var existingFile in existingFiles)
            {
                var archiveBase = Path.GetFileNameWithoutExtension(existingFile) + "-" + stamp;
                var extension = Path.GetExtension(existingFile);
                var archivePath = Path.Combine(archiveDirectory, archiveBase + extension);
                var number = 2;
                while (File.Exists(archivePath))
                {
                    archivePath = Path.Combine(archiveDirectory, archiveBase + "-" + number.ToString(CultureInfo.InvariantCulture) + extension);
                    number++;
                }
                File.Copy(existingFile, archivePath, false);
            }
        }

        private static IList<string> NormalizeExtensions(IEnumerable<string> extensions)
        {
            return (extensions ?? Enumerable.Empty<string>())
                .Where(extension => !string.IsNullOrWhiteSpace(extension))
                .Select(extension => extension.StartsWith(".", StringComparison.Ordinal) ? extension : "." + extension)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        private static bool AnyExists(string directory, string baseName, IEnumerable<string> extensions)
        {
            return extensions.Any(extension => File.Exists(Path.Combine(directory, baseName + extension)));
        }
    }
}
