using System;
using System.IO;
using System.Runtime.Serialization.Json;
using ExcelTemplateAutomationTool.Core.Interfaces;
using ExcelTemplateAutomationTool.Core.IO;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Data.Repository
{
    public sealed class FileAppSettingsRepository : IAppSettingsRepository
    {
        private readonly string _path;

        public FileAppSettingsRepository(string path)
        {
            _path = path ?? throw new ArgumentNullException(nameof(path));
        }

        public ApplicationSettings Load()
        {
            if (!File.Exists(_path))
            {
                return new ApplicationSettings();
            }

            try
            {
                var serializer = new DataContractJsonSerializer(typeof(ApplicationSettings));
                using (var stream = File.OpenRead(_path))
                {
                    return (ApplicationSettings)serializer.ReadObject(stream) ?? new ApplicationSettings();
                }
            }
            catch
            {
                return new ApplicationSettings();
            }
        }

        public void Save(ApplicationSettings settings)
        {
            if (settings == null) throw new ArgumentNullException(nameof(settings));
            var directory = Path.GetDirectoryName(_path);
            Directory.CreateDirectory(directory);
            var temporaryFile = Path.Combine(directory, ".app-settings." + Guid.NewGuid().ToString("N") + ".tmp");
            try
            {
                var serializer = new DataContractJsonSerializer(typeof(ApplicationSettings));
                using (var stream = File.Create(temporaryFile))
                {
                    serializer.WriteObject(stream, settings);
                    stream.Flush(true);
                }
                SafeFilePromoter.Promote(temporaryFile, _path);
            }
            finally
            {
                if (File.Exists(temporaryFile)) File.Delete(temporaryFile);
            }
        }
    }
}
