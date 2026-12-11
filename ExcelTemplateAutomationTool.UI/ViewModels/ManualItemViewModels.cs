using System;
using System.Collections.Generic;
using ExcelTemplateAutomationTool.Core.Models;

namespace ExcelTemplateAutomationTool.UI.ViewModels
{
    public sealed class ManualPersonViewModel : ObservableObject
    {
        private string _className;
        private bool _isClassLeader;
        private bool _isOrganizer;
        private string _organizerPosition;

        public ManualPersonViewModel(ManualPerson model)
        {
            Model = model;
            _isOrganizer = model.IsOrganizer || ManualPerson.IsStaffStudentNumber(model.StudentNo);
            Model.IsOrganizer = _isOrganizer;
            _organizerPosition = model.OrganizerPosition;
        }
        public ManualPerson Model { get; }
        public string StudentNo => Model.StudentNo;
        public string Name => Model.Name;
        public string Gender => Model.Gender;
        public string Position => Model.Position;
        public string Phone => Model.Phone;
        public string RoomNo => Model.RoomNo;
        public string ClassName { get => _className; set { if (SetProperty(ref _className, value)) Model.ClassName = value; } }
        public bool IsClassLeader { get => _isClassLeader; set { if (SetProperty(ref _isClassLeader, value)) Model.IsClassLeader = value; } }
        public bool IsOrganizer { get => _isOrganizer; set { if (SetProperty(ref _isOrganizer, value)) Model.IsOrganizer = value; } }
        public string OrganizerPosition { get => _organizerPosition; set { if (SetProperty(ref _organizerPosition, value)) Model.OrganizerPosition = value; } }
    }

    public sealed class CourseSessionViewModel : ObservableObject
    {
        private bool _isFirstClass;
        private string _startTimeText;
        private string _periodText;
        private static readonly IList<string> PeriodValues = new[] { "上午", "下午", "晚上" };

        public CourseSessionViewModel(CourseSession model)
        {
            Model = model;
            _isFirstClass = model.IsFirstClass;
            _startTimeText = model.StartTime.HasValue ? model.StartTime.Value.ToString(@"hh\:mm") : string.Empty;
            _periodText = NormalizePeriod(model.Period);
            if (string.IsNullOrWhiteSpace(_periodText)) _periodText = DetectPeriod(model);
            model.Period = _periodText;
        }

        public event EventHandler FirstClassChanged;
        public event EventHandler StartTimeChanged;
        public event EventHandler PeriodChanged;
        public CourseSession Model { get; }
        public string DateKey => Model.DateKey;
        public string DateText => Model.DateText;
        public string TimeText => Model.TimeText;
        public string CourseName => Model.CourseName;
        public string TeachingUnit => Model.TeachingUnit;
        public TimeSpan? StartTime => Model.StartTime;
        public IList<string> PeriodOptions => PeriodValues;
        public string PeriodText
        {
            get => _periodText;
            set
            {
                var normalized = NormalizePeriod(value);
                if (!SetProperty(ref _periodText, normalized)) return;
                Model.Period = normalized;
                PeriodChanged?.Invoke(this, EventArgs.Empty);
            }
        }
        public string StartTimeText
        {
            get => _startTimeText;
            set
            {
                if (!SetProperty(ref _startTimeText, value)) return;
                TimeSpan parsed;
                Model.StartTime = TimeSpan.TryParseExact(
                    (value ?? string.Empty).Trim(),
                    new[] { @"h\:mm", @"hh\:mm" },
                    System.Globalization.CultureInfo.InvariantCulture,
                    out parsed) && parsed.TotalHours < 24
                    ? (TimeSpan?)parsed
                    : null;
                OnPropertyChanged(nameof(StartTime));
                if (string.IsNullOrWhiteSpace(PeriodText))
                {
                    var detected = DetectPeriod(Model);
                    if (!string.IsNullOrWhiteSpace(detected)) PeriodText = detected;
                }
                StartTimeChanged?.Invoke(this, EventArgs.Empty);
            }
        }
        public bool IsFirstClass
        {
            get => _isFirstClass;
            set
            {
                if (!SetProperty(ref _isFirstClass, value)) return;
                Model.IsFirstClass = value;
                FirstClassChanged?.Invoke(this, EventArgs.Empty);
            }
        }

        public void SetFirstClassSilently(bool value)
        {
            _isFirstClass = value;
            Model.IsFirstClass = value;
            OnPropertyChanged(nameof(IsFirstClass));
        }

        private static string NormalizePeriod(string value)
        {
            var text = (value ?? string.Empty).Trim();
            if (text == "上午" || text == "下午" || text == "晚上") return text;
            return string.Empty;
        }

        private static string DetectPeriod(CourseSession model)
        {
            var source = (model.TimeText ?? string.Empty).Trim();
            if (source.Contains("晚上") || source.Contains("晚间") || source.Contains("夜间")) return "晚上";
            if (source.Contains("下午")) return "下午";
            if (source.Contains("上午") || source.Contains("早上")) return "上午";
            if (!model.StartTime.HasValue) return string.Empty;
            if (model.StartTime.Value < TimeSpan.FromHours(12)) return "上午";
            if (model.StartTime.Value >= TimeSpan.FromHours(18)) return "晚上";
            return "下午";
        }
    }
}
