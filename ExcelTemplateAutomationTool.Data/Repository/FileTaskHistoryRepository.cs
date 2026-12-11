using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.Serialization.Json;
using System.Text;
using ExcelTemplateAutomationTool.Core.Interfaces;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Data.Repository
{
    public sealed class FileTaskHistoryRepository : ITaskHistoryRepository
    {
        private static readonly object Sync = new object();
        private readonly string _path;

        public FileTaskHistoryRepository(string path)
        {
            _path = path;
        }

        public void Add(TaskHistory history)
        {
            if (history == null)
            {
                throw new ArgumentNullException(nameof(history));
            }

            var directory = Path.GetDirectoryName(_path);
            if (!string.IsNullOrWhiteSpace(directory))
            {
                Directory.CreateDirectory(directory);
            }

            lock (Sync)
            {
                var serializer = new DataContractJsonSerializer(typeof(TaskHistory));
                using (var stream = new MemoryStream())
                {
                    serializer.WriteObject(stream, history);
                    var line = Encoding.UTF8.GetString(stream.ToArray());
                    File.AppendAllText(_path, line + Environment.NewLine, Encoding.UTF8);
                }
            }
        }

        public IList<TaskHistory> GetRecent(int count)
        {
            if (!File.Exists(_path))
            {
                return new List<TaskHistory>();
            }

            lock (Sync)
            {
                var serializer = new DataContractJsonSerializer(typeof(TaskHistory));
                var result = new List<TaskHistory>();
                foreach (var line in File.ReadAllLines(_path, Encoding.UTF8)
                             .Where(item => !string.IsNullOrWhiteSpace(item))
                             .Reverse())
                {
                    try
                    {
                        using (var stream = new MemoryStream(Encoding.UTF8.GetBytes(line)))
                        {
                            result.Add((TaskHistory)serializer.ReadObject(stream));
                        }
                    }
                    catch
                    {
                    }
                    if (result.Count >= count) break;
                }
                return result;
            }
        }
    }
}
