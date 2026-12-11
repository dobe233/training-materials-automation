using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using ExcelTemplateAutomationTool.Core.Interfaces;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Data.Repository
{
    public sealed class CsvBuildingRoomRepository : IBuildingRoomRepository
    {
        private static readonly string[] Headers =
        {
            "Id",
            "Campus",
            "BuildingName",
            "FormerName",
            "SourceFile",
            "RoomNumber",
            "Floor",
            "RoomIndex",
            "RoomType",
            "Beds",
            "IsLocked",
            "Notes"
        };

        private readonly string _path;

        public CsvBuildingRoomRepository(string path)
        {
            _path = path ?? throw new ArgumentNullException(nameof(path));
        }

        public IList<BuildingRoom> GetAll()
        {
            if (!File.Exists(_path))
            {
                return new List<BuildingRoom>();
            }

            var lines = File.ReadAllLines(_path, Encoding.UTF8);
            if (lines.Length <= 1)
            {
                return new List<BuildingRoom>();
            }

            var headers = ParseCsvLine(lines[0]);
            return lines
                .Skip(1)
                .Where(line => !string.IsNullOrWhiteSpace(line))
                .Select(line => ParseRoom(headers, line))
                .ToList();
        }

        public void SaveAll(IEnumerable<BuildingRoom> rooms)
        {
            var directory = Path.GetDirectoryName(_path);
            if (!string.IsNullOrWhiteSpace(directory))
            {
                Directory.CreateDirectory(directory);
            }

            var lines = new List<string> { string.Join(",", Headers) };
            lines.AddRange(rooms.Select(SerializeRoom));
            File.WriteAllLines(_path, lines, new UTF8Encoding(false));
        }

        private static BuildingRoom ParseRoom(IList<string> headers, string line)
        {
            var values = ParseCsvLine(line);
            return new BuildingRoom
            {
                Id = ToInt(GetValue(headers, values, "Id")),
                Campus = GetValue(headers, values, "Campus"),
                BuildingName = GetValue(headers, values, "BuildingName"),
                FormerName = GetValue(headers, values, "FormerName"),
                SourceFile = GetValue(headers, values, "SourceFile"),
                RoomNumber = GetValue(headers, values, "RoomNumber"),
                Floor = GetValue(headers, values, "Floor"),
                RoomIndex = ToInt(GetValue(headers, values, "RoomIndex")),
                RoomType = GetValue(headers, values, "RoomType"),
                Beds = ToInt(GetValue(headers, values, "Beds")),
                IsLocked = ToBool(GetValue(headers, values, "IsLocked")),
                Notes = GetValue(headers, values, "Notes")
            };
        }

        private static string SerializeRoom(BuildingRoom room)
        {
            return string.Join(",", new[]
            {
                room.Id.ToString(CultureInfo.InvariantCulture),
                Escape(room.Campus),
                Escape(room.BuildingName),
                Escape(room.FormerName),
                Escape(room.SourceFile),
                Escape(room.RoomNumber),
                Escape(room.Floor),
                room.RoomIndex.ToString(CultureInfo.InvariantCulture),
                Escape(room.RoomType),
                room.Beds.ToString(CultureInfo.InvariantCulture),
                room.IsLocked ? "true" : "false",
                Escape(room.Notes)
            });
        }

        private static string GetValue(IList<string> headers, IList<string> values, string header)
        {
            var index = headers.IndexOf(header);
            return index >= 0 && index < values.Count ? values[index] : string.Empty;
        }

        private static int ToInt(string value)
        {
            int result;
            return int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out result)
                ? result
                : 0;
        }

        private static bool ToBool(string value)
        {
            bool result;
            return bool.TryParse(value, out result) && result;
        }

        private static string Escape(string value)
        {
            value = value ?? string.Empty;
            if (value.IndexOfAny(new[] { ',', '"', '\r', '\n' }) < 0)
            {
                return value;
            }

            return "\"" + value.Replace("\"", "\"\"") + "\"";
        }

        private static List<string> ParseCsvLine(string line)
        {
            var values = new List<string>();
            var value = new StringBuilder();
            var inQuotes = false;

            for (var i = 0; i < line.Length; i++)
            {
                var c = line[i];
                if (inQuotes)
                {
                    if (c == '"' && i + 1 < line.Length && line[i + 1] == '"')
                    {
                        value.Append('"');
                        i++;
                    }
                    else if (c == '"')
                    {
                        inQuotes = false;
                    }
                    else
                    {
                        value.Append(c);
                    }
                }
                else if (c == ',')
                {
                    values.Add(value.ToString());
                    value.Clear();
                }
                else if (c == '"')
                {
                    inQuotes = true;
                }
                else
                {
                    value.Append(c);
                }
            }

            values.Add(value.ToString());
            return values;
        }
    }
}
