using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace ExcelTemplateAutomationTool.Excel.Services
{
    public sealed class SignInColumnMapping
    {
        public int HeaderRow { get; set; }
        public int StudentNoColumn { get; set; }
        public int NameColumn { get; set; }
        public int GenderColumn { get; set; }
        public int PositionColumn { get; set; }
        public int PhoneColumn { get; set; }
        public int RoomNoColumn { get; set; }
        public bool HeaderDetected { get; set; }
    }

    public static class SignInColumnDetector
    {
        private static readonly HashSet<string> StudentNoHeaders = Set("序号", "学号", "编号");
        private static readonly HashSet<string> NameHeaders = Set("姓名", "名字");
        private static readonly HashSet<string> GenderHeaders = Set("性别");
        private static readonly HashSet<string> PositionHeaders = Set(
            "单位职务", "单位及职务", "单位和职务", "工作单位", "所在单位", "所属单位", "单位",
            "职务", "职位", "岗位");
        private static readonly HashSet<string> PhoneHeaders = Set(
            "联系电话", "联系方式", "手机号码", "手机号", "手机", "电话");
        private static readonly HashSet<string> RoomHeaders = Set(
            "房号", "房间号", "房间号码", "住宿房号", "宿舍房号");

        public static SignInColumnMapping Detect(string[,] cells)
        {
            if (cells == null) throw new ArgumentNullException(nameof(cells));

            SignInColumnMapping best = null;
            var bestScore = 0;
            for (var row = 0; row < cells.GetLength(0); row++)
            {
                var candidate = new SignInColumnMapping { HeaderRow = row + 1 };
                for (var column = 0; column < cells.GetLength(1); column++)
                {
                    var header = Normalize(cells[row, column]);
                    if (header.Length == 0) continue;
                    var columnNumber = column + 1;
                    if (candidate.StudentNoColumn == 0 && StudentNoHeaders.Contains(header)) candidate.StudentNoColumn = columnNumber;
                    else if (candidate.NameColumn == 0 && NameHeaders.Contains(header)) candidate.NameColumn = columnNumber;
                    else if (candidate.GenderColumn == 0 && GenderHeaders.Contains(header)) candidate.GenderColumn = columnNumber;
                    else if (candidate.PositionColumn == 0 && PositionHeaders.Contains(header)) candidate.PositionColumn = columnNumber;
                    else if (candidate.PhoneColumn == 0 && PhoneHeaders.Contains(header)) candidate.PhoneColumn = columnNumber;
                    else if (candidate.RoomNoColumn == 0 && RoomHeaders.Contains(header)) candidate.RoomNoColumn = columnNumber;
                }

                var score = Score(candidate);
                if (candidate.NameColumn > 0 && score >= 3 && score > bestScore)
                {
                    best = candidate;
                    bestScore = score;
                }
            }

            if (best != null)
            {
                best.HeaderDetected = true;
                return best;
            }

            // Compatibility fallback for historical generated sign-in workbooks.
            return new SignInColumnMapping
            {
                HeaderRow = 3,
                StudentNoColumn = 1,
                NameColumn = 2,
                GenderColumn = 3,
                PositionColumn = 4,
                PhoneColumn = 5,
                RoomNoColumn = 6,
                HeaderDetected = false
            };
        }

        private static int Score(SignInColumnMapping mapping)
        {
            var score = 0;
            if (mapping.StudentNoColumn > 0) score++;
            if (mapping.NameColumn > 0) score++;
            if (mapping.GenderColumn > 0) score++;
            if (mapping.PositionColumn > 0) score++;
            if (mapping.PhoneColumn > 0) score++;
            if (mapping.RoomNoColumn > 0) score++;
            return score;
        }

        private static string Normalize(string value)
        {
            return Regex.Replace(value ?? string.Empty, @"[\s、，,。：:；;（）()【】\[\]/\\_\-]", string.Empty)
                .Trim();
        }

        private static HashSet<string> Set(params string[] values)
        {
            return new HashSet<string>(values, StringComparer.OrdinalIgnoreCase);
        }
    }
}
