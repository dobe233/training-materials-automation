using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ExcelTemplateAutomationTool.Core.IO;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Data.Repository
{
    public sealed class BuildingRoomBackupService
    {
        private readonly string _activeFile;
        private readonly string _backupDirectory;

        public BuildingRoomBackupService(string activeFile, string backupDirectory)
        {
            _activeFile = activeFile ?? throw new ArgumentNullException(nameof(activeFile));
            _backupDirectory = backupDirectory ?? throw new ArgumentNullException(nameof(backupDirectory));
        }

        public void Export(string destinationFile)
        {
            if (!File.Exists(_activeFile)) throw new FileNotFoundException("当前房间数据不存在。", _activeFile);
            if (string.Equals(Path.GetFullPath(_activeFile), Path.GetFullPath(destinationFile), StringComparison.OrdinalIgnoreCase))
            {
                throw new InvalidOperationException("备份文件不能覆盖当前正在使用的房间数据。");
            }

            var temporaryFile = Path.Combine(Path.GetDirectoryName(Path.GetFullPath(destinationFile)), ".room-export." + Guid.NewGuid().ToString("N") + ".tmp");
            Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(destinationFile)));
            File.Copy(_activeFile, temporaryFile, true);
            SafeFilePromoter.Promote(temporaryFile, destinationFile);
        }

        public string Restore(string sourceFile)
        {
            var rooms = new CsvBuildingRoomRepository(sourceFile).GetAll();
            Validate(rooms);
            Directory.CreateDirectory(_backupDirectory);
            var backupPath = Path.Combine(_backupDirectory, "building_rooms-" + DateTime.Now.ToString("yyyyMMdd-HHmmss") + ".csv");
            if (File.Exists(_activeFile)) File.Copy(_activeFile, backupPath, false);

            var temporaryFile = Path.Combine(Path.GetDirectoryName(_activeFile), ".room-restore." + Guid.NewGuid().ToString("N") + ".tmp");
            new CsvBuildingRoomRepository(temporaryFile).SaveAll(rooms);
            SafeFilePromoter.Promote(temporaryFile, _activeFile);
            return backupPath;
        }

        public static void Validate(IList<BuildingRoom> rooms)
        {
            if (rooms == null || rooms.Count == 0) throw new InvalidDataException("备份文件中没有房间数据。");
            var errors = new List<string>();
            foreach (var room in rooms)
            {
                if (string.IsNullOrWhiteSpace(room.Campus) || string.IsNullOrWhiteSpace(room.BuildingName) || string.IsNullOrWhiteSpace(room.RoomNumber))
                {
                    errors.Add("存在校区、楼栋或房号为空的记录");
                    break;
                }
                if (room.Beds < 0 || room.Beds > 2)
                {
                    errors.Add("房间 " + room.RoomNumber + " 的床位数不合法");
                    break;
                }
            }

            var duplicate = rooms.GroupBy(RoomKey, StringComparer.OrdinalIgnoreCase).FirstOrDefault(group => group.Count() > 1);
            if (duplicate != null) errors.Add("存在重复房间：" + duplicate.First().RoomNumber);
            if (errors.Count > 0) throw new InvalidDataException("房间备份校验失败：" + string.Join("；", errors) + "。");
        }

        private static string RoomKey(BuildingRoom room)
        {
            return (room.Campus ?? string.Empty).Trim() + "|" + (room.BuildingName ?? string.Empty).Trim() + "|" + (room.RoomNumber ?? string.Empty).Trim();
        }
    }
}
