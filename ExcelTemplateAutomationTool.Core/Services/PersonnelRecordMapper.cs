using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.Core.Services
{
    public static class PersonnelRecordMapper
    {
        public static string NormalizeHeader(string value)
        {
            return Regex.Replace(value ?? string.Empty, @"[\s\u3000]+", string.Empty);
        }

        public static int FindColumn(
            IDictionary<string, int> headers,
            IEnumerable<string> aliases)
        {
            if (headers == null || aliases == null)
            {
                return 0;
            }

            foreach (var alias in aliases.Where(item => !string.IsNullOrWhiteSpace(item)))
            {
                int column;
                if (headers.TryGetValue(NormalizeHeader(alias), out column))
                {
                    return column;
                }
            }
            return 0;
        }

        public static string ComposePosition(
            string unit,
            string position,
            string leaderValue,
            PersonnelMappingDefinition definition)
        {
            definition = definition ?? new PersonnelMappingDefinition();
            var unitValue = (unit ?? string.Empty).Trim();
            var positionValue = (position ?? string.Empty).Trim();
            var result = !string.IsNullOrWhiteSpace(unitValue) ? unitValue : positionValue;
            if (IsLeader(leaderValue))
            {
                var suffix = string.IsNullOrWhiteSpace(definition.LeaderSuffix) ? "（领队）" : definition.LeaderSuffix;
                if (!result.EndsWith(suffix, StringComparison.Ordinal))
                {
                    result += suffix;
                }
            }
            return result;
        }

        public static bool RequiresIgnoredPositionConfirmation(string unit, string position)
        {
            var unitValue = (unit ?? string.Empty).Trim();
            var positionValue = (position ?? string.Empty).Trim();
            return !string.IsNullOrWhiteSpace(unitValue) &&
                   !string.IsNullOrWhiteSpace(positionValue) &&
                   !string.Equals(unitValue, positionValue, StringComparison.Ordinal);
        }

        public static bool IsLeader(string value)
        {
            var normalized = NormalizeHeader(value);
            if (string.IsNullOrWhiteSpace(normalized))
            {
                return false;
            }

            return normalized != "否" && normalized != "不是" && normalized != "无" &&
                   normalized != "0" && !normalized.Equals("No", StringComparison.OrdinalIgnoreCase) &&
                   !normalized.Equals("N", StringComparison.OrdinalIgnoreCase) &&
                   !normalized.Equals("False", StringComparison.OrdinalIgnoreCase);
        }
    }
}
