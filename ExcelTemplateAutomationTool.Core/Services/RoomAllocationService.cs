using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Core.Services
{
    public sealed class RoomAllocationService
    {
        public RoomAllocationResult Allocate(
            IEnumerable<RoomAllocationStudent> students,
            IEnumerable<RoomAllocationRoom> rooms)
        {
            var studentList = (students ?? Enumerable.Empty<RoomAllocationStudent>())
                .Where(student => student != null && !string.IsNullOrWhiteSpace(student.Name))
                .Select(student => new RoomAllocationStudent
                {
                    Key = student.Key,
                    Name = student.Name.Trim(),
                    Gender = NormalizeGender(student.Gender),
                    RoomPreference = NormalizeRoomPreference(student.RoomPreference)
                })
                .ToList();
            if (studentList.Count == 0)
            {
                throw new InvalidDataException("请先导入人员名单。");
            }

            var duplicateStudentKeys = studentList
                .Where(student => string.IsNullOrWhiteSpace(student.Key))
                .Concat(studentList
                    .GroupBy(student => student.Key, StringComparer.Ordinal)
                    .Where(group => group.Count() > 1)
                    .SelectMany(group => group))
                .Select(student => student.Name)
                .Distinct(StringComparer.Ordinal)
                .ToList();
            if (duplicateStudentKeys.Count > 0)
            {
                throw new InvalidDataException("人员分配标识为空或重复：" + string.Join("、", duplicateStudentKeys.Take(5)) + "。");
            }

            var unknownGenderNames = studentList
                .Where(student => student.Gender == "未填")
                .Select(student => student.Name)
                .ToList();
            if (unknownGenderNames.Count > 0)
            {
                var preview = string.Join("、", unknownGenderNames.Take(5));
                var suffix = unknownGenderNames.Count > 5 ? "等 " + unknownGenderNames.Count + " 人" : string.Empty;
                throw new InvalidDataException(
                    "以下人员性别为空或无法识别，已停止自动分房：" + preview + suffix + "。请在人员名单中填写男或女后重新导入。");
            }

            var roomList = (rooms ?? Enumerable.Empty<RoomAllocationRoom>())
                .Where(room => room != null && !room.IsLocked && !string.IsNullOrWhiteSpace(room.RoomNumber) && room.Capacity > 0)
                .Select(room => new RoomAllocationRoom
                {
                    RoomNumber = room.RoomNumber.Trim(),
                    Campus = room.Campus,
                    BuildingName = room.BuildingName,
                    CampusPriority = room.CampusPriority,
                    BuildingPriority = room.BuildingPriority,
                    FloorNumber = room.FloorNumber,
                    RoomIndex = room.RoomIndex,
                    Capacity = room.IsSingle ? 1 : Math.Min(room.Capacity, 2),
                    IsSingle = room.IsSingle,
                    IsLocked = false
                })
                .OrderBy(room => room.CampusPriority)
                .ThenBy(room => room.BuildingPriority)
                .ThenByDescending(room => room.FloorNumber)
                .ThenBy(room => room.RoomIndex)
                .ThenBy(room => room.RoomNumber, StringComparer.OrdinalIgnoreCase)
                .ToList();
            if (roomList.Count == 0)
            {
                throw new InvalidDataException("请先勾选可用住宿房间；锁定或无床位房间不会参与分配。");
            }

            var selectedCampuses = roomList
                .Select(room => (room.Campus ?? string.Empty).Trim())
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();
            if (selectedCampuses.Count > 1)
            {
                throw new InvalidDataException("一次只能使用一个校区的房间，请先取消另一个校区的已选房间。");
            }

            var singleStudents = studentList.Where(student => student.RoomPreference == "Single").ToList();
            var doubleStudents = studentList.Where(student => student.RoomPreference == "Double").ToList();
            var singleRooms = roomList.Where(room => room.IsSingle).ToList();
            var doubleRooms = roomList.Where(room => !room.IsSingle && room.Capacity >= 2).ToList();
            var requiredDoubleRooms = doubleStudents
                .GroupBy(student => student.Gender)
                .Sum(group => (group.Count() + 1) / 2);
            var singleStudentsUsingDoubleRooms = Math.Max(0, singleStudents.Count - singleRooms.Count);
            var totalRequiredDoubleRooms = requiredDoubleRooms + singleStudentsUsingDoubleRooms;
            if (doubleRooms.Count < totalRequiredDoubleRooms)
            {
                throw new InvalidDataException(
                    "可用房间不足：双人合住需要 " + requiredDoubleRooms + " 间双人房，另有 " +
                    singleStudentsUsingDoubleRooms + " 名单独入住人员需要独占双人房；当前只有 " +
                    doubleRooms.Count + " 间可用双人房和 " + singleRooms.Count + " 间单人房。");
            }

            var result = new RoomAllocationResult();
            var singleRoomIndex = 0;
            var doubleRoomIndex = 0;
            foreach (var genderGroup in studentList
                         .GroupBy(student => student.Gender)
                         .OrderBy(group => GetGenderPriority(group.Key))
                         .ThenBy(group => group.Key, StringComparer.Ordinal))
            {
                foreach (var student in genderGroup.Where(student => student.RoomPreference == "Single"))
                {
                    var room = singleRoomIndex < singleRooms.Count
                        ? singleRooms[singleRoomIndex++]
                        : doubleRooms[doubleRoomIndex++];
                    AddAssignment(result, student, room);
                }

                var groupStudents = genderGroup
                    .Where(student => student.RoomPreference == "Double")
                    .ToList();
                var studentIndex = 0;
                while (studentIndex < groupStudents.Count)
                {
                    var room = doubleRooms[doubleRoomIndex++];
                    var take = Math.Min(room.Capacity, groupStudents.Count - studentIndex);
                    for (var index = 0; index < take; index++)
                    {
                        AddAssignment(result, groupStudents[studentIndex + index], room);
                    }
                    studentIndex += take;
                }
            }

            var usedRooms = result.Assignments
                .GroupBy(assignment => GetRoomKey(assignment.Campus, assignment.BuildingName, assignment.RoomNumber), StringComparer.OrdinalIgnoreCase)
                .ToList();
            result.UsedRoomCount = usedRooms.Count;
            result.EmptyBedCount = usedRooms.Sum(group => Math.Max(0, group.First().RoomCapacity - group.Count()));
            result.SinglePersonInDoubleRoomCount = usedRooms.Count(group => group.First().RoomCapacity >= 2 && group.Count() == 1);
            ValidateResult(result);
            return result;
        }

        public static string NormalizeGender(string gender)
        {
            var value = (gender ?? string.Empty).Trim();
            if (value == "男" || value.Equals("M", StringComparison.OrdinalIgnoreCase) || value.Equals("Male", StringComparison.OrdinalIgnoreCase))
            {
                return "男";
            }
            if (value == "女" || value.Equals("F", StringComparison.OrdinalIgnoreCase) || value.Equals("Female", StringComparison.OrdinalIgnoreCase))
            {
                return "女";
            }
            return "未填";
        }

        public static string NormalizeRoomPreference(string preference)
        {
            var value = (preference ?? string.Empty).Trim();
            if (value.IndexOf("单", StringComparison.OrdinalIgnoreCase) >= 0 ||
                value.Equals("Single", StringComparison.OrdinalIgnoreCase) ||
                value == "1")
            {
                return "Single";
            }
            return "Double";
        }

        private static void AddAssignment(RoomAllocationResult result, RoomAllocationStudent student, RoomAllocationRoom room)
        {
            result.Assignments.Add(new RoomAssignment
            {
                StudentKey = student.Key,
                StudentName = student.Name,
                Gender = student.Gender,
                RoomPreference = student.RoomPreference,
                RoomNumber = room.RoomNumber,
                Campus = room.Campus,
                BuildingName = room.BuildingName,
                RoomCapacity = room.Capacity
            });
        }

        private static void ValidateResult(RoomAllocationResult result)
        {
            foreach (var group in result.Assignments.GroupBy(
                         assignment => GetRoomKey(assignment.Campus, assignment.BuildingName, assignment.RoomNumber),
                         StringComparer.OrdinalIgnoreCase))
            {
                var first = group.First();
                if (group.Count() > first.RoomCapacity)
                {
                    throw new InvalidDataException("房间 " + first.RoomNumber + " 的入住人数超过床位数。");
                }
                if (group.Select(item => item.Gender).Distinct(StringComparer.Ordinal).Count() > 1)
                {
                    throw new InvalidDataException("房间 " + first.RoomNumber + " 出现男女混住，已停止生成。");
                }
            }
        }

        private static int GetGenderPriority(string gender)
        {
            if (gender == "女") return 0;
            if (gender == "男") return 1;
            return 2;
        }

        private static string GetRoomKey(string campus, string buildingName, string roomNumber)
        {
            return (campus ?? string.Empty) + "|" + (buildingName ?? string.Empty) + "|" + (roomNumber ?? string.Empty);
        }
    }
}
