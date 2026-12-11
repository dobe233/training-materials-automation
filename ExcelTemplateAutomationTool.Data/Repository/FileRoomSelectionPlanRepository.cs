using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.Serialization.Json;
using ExcelTemplateAutomationTool.Core.Interfaces;
using ExcelTemplateAutomationTool.Core.IO;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Data.Repository
{
    public sealed class FileRoomSelectionPlanRepository : IRoomSelectionPlanRepository
    {
        private readonly string _directory;

        public FileRoomSelectionPlanRepository(string directory)
        {
            _directory = directory ?? throw new ArgumentNullException(nameof(directory));
        }

        public IList<RoomSelectionPlan> GetAll()
        {
            if (!Directory.Exists(_directory)) return new List<RoomSelectionPlan>();
            return Directory.GetFiles(_directory, "*.json")
                .Select(TryRead)
                .Where(plan => plan != null && !string.IsNullOrWhiteSpace(plan.Name))
                .OrderByDescending(plan => plan.UpdatedTime)
                .ThenBy(plan => plan.Name, StringComparer.CurrentCultureIgnoreCase)
                .ToList();
        }

        public void Save(RoomSelectionPlan plan)
        {
            if (plan == null || string.IsNullOrWhiteSpace(plan.Name))
            {
                throw new InvalidDataException("选房方案名称不能为空。");
            }

            Directory.CreateDirectory(_directory);
            plan.UpdatedTime = DateTime.Now;
            var finalFile = GetPath(plan.Name);
            var temporaryFile = Path.Combine(_directory, ".room-plan." + Guid.NewGuid().ToString("N") + ".tmp");
            try
            {
                var serializer = new DataContractJsonSerializer(typeof(RoomSelectionPlan));
                using (var stream = File.Create(temporaryFile))
                {
                    serializer.WriteObject(stream, plan);
                    stream.Flush(true);
                }
                SafeFilePromoter.Promote(temporaryFile, finalFile);
            }
            finally
            {
                if (File.Exists(temporaryFile)) File.Delete(temporaryFile);
            }
        }

        public void Delete(string name)
        {
            var path = GetPath(name);
            if (File.Exists(path)) File.Delete(path);
        }

        private RoomSelectionPlan TryRead(string path)
        {
            try
            {
                var serializer = new DataContractJsonSerializer(typeof(RoomSelectionPlan));
                using (var stream = File.OpenRead(path))
                {
                    return (RoomSelectionPlan)serializer.ReadObject(stream);
                }
            }
            catch
            {
                return null;
            }
        }

        private string GetPath(string name)
        {
            var invalid = Path.GetInvalidFileNameChars();
            var safeName = new string((name ?? string.Empty).Trim()
                .Select(character => invalid.Contains(character) ? '_' : character)
                .ToArray());
            if (string.IsNullOrWhiteSpace(safeName)) throw new InvalidDataException("选房方案名称无效。");
            return Path.Combine(_directory, safeName + ".json");
        }
    }
}
