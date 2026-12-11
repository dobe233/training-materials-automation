using System;
using System.Collections.Generic;
using System.Runtime.Serialization;
using System.Threading;

namespace ExcelTemplateAutomationTool.Core.Models
{
    public sealed class SignInSourceData
    {
        public string TrainingTitle { get; set; }
        public DateTime? StartDate { get; set; }
        public DateTime? EndDate { get; set; }
        public List<ManualPerson> People { get; } = new List<ManualPerson>();
    }

    public sealed class ManualPerson
    {
        public const string StaffStudentNumber = "工作人员";

        public static bool IsStaffStudentNumber(string value) =>
            string.Equals(value?.Trim(), StaffStudentNumber, StringComparison.Ordinal);

        public string StudentNo { get; set; }
        public string Name { get; set; }
        public string Gender { get; set; }
        public string Position { get; set; }
        public string Phone { get; set; }
        public string RoomNo { get; set; }
        public string ClassName { get; set; }
        public bool IsClassLeader { get; set; }
        public bool IsOrganizer { get; set; }
        public string OrganizerPosition { get; set; }
        public string Notes { get; set; }
    }

    public sealed class CourseScheduleData
    {
        public string SourceTitle { get; set; }
        public List<CourseSession> Sessions { get; } = new List<CourseSession>();
        public List<string> Notes { get; } = new List<string>();
    }

    public sealed class CourseSession
    {
        public string DateKey { get; set; }
        public string DateText { get; set; }
        public string TimeText { get; set; }
        public TimeSpan? StartTime { get; set; }
        public string Period { get; set; }
        public string CourseName { get; set; }
        public string TeachingUnit { get; set; }
        public bool IsFirstClass { get; set; }
    }

    public sealed class DutyAssignment
    {
        public string DateText { get; set; }
        public string Name { get; set; }
        public string Phone { get; set; }
        public string DutyText { get; set; }
    }

    public sealed class ManualGenerationRequest
    {
        public ManualTemplateDefinition TemplateDefinition { get; set; }

        public string TemplatePath { get; set; }
        public string TemplatePassword { get; set; } = string.Empty;
        public string CourseFilePath { get; set; }
        public string OutputDirectory { get; set; }
        public string LogDirectory { get; set; }
        public string OutputFileName { get; set; }
        public string OutputPassword { get; set; } = string.Empty;
        public bool ExportPdf { get; set; }
        public OutputConflictPolicy OutputConflictPolicy { get; set; } = OutputConflictPolicy.AutoNumber;
        public CancellationToken CancellationToken { get; set; }
        public Action<GenerationProgress> Progress { get; set; }
        public string TrainingTitle { get; set; }
        public DateTime StartDate { get; set; }
        public DateTime EndDate { get; set; }
        public TimeSpan? MorningAssemblyTime { get; set; }
        public TimeSpan? AfternoonAssemblyTime { get; set; }
        public TimeSpan? EveningAssemblyTime { get; set; }
        public string MealLocation { get; set; }
        public string ResidentCadreUnit { get; set; }
        public IList<CourseSession> CourseSessions { get; set; } = new List<CourseSession>();
        public IList<string> CourseNotes { get; set; } = new List<string>();
        public IList<ManualPerson> Students { get; set; } = new List<ManualPerson>();
        public IList<ManualPerson> Organizers { get; set; } = new List<ManualPerson>();
        public IList<DutyAssignment> DutyAssignments { get; set; } = new List<DutyAssignment>();
    }

    [DataContract]
    public sealed class ManualTemplateDefinition
    {
        [DataMember]
        public string TemplateId { get; set; }

        [DataMember]
        public string Name { get; set; }

        [DataMember]
        public string Version { get; set; }

        [DataMember]
        public string File { get; set; }

        [DataMember]
        public string TemplatePassword { get; set; }

        [DataMember]
        public string OutputPassword { get; set; }

        [DataMember]
        public string ClassNameFormat { get; set; }

        [DataMember]
        public int ExpectedTocEntryCount { get; set; }

        [DataMember]
        public ManualTemplateAnchors Anchors { get; set; } = new ManualTemplateAnchors();
    }

    [DataContract]
    public sealed class ManualTemplateAnchors
    {
        [DataMember]
        public string TrainingTitleText { get; set; }

        [DataMember]
        public string TrainingDateText { get; set; }

        [DataMember]
        public string MorningAssemblyTimeText { get; set; }

        [DataMember]
        public string AfternoonAssemblyTimeText { get; set; }

        [DataMember]
        public string EveningAssemblyTimeText { get; set; }

        [DataMember]
        public IList<string> CourseHeadings { get; set; } = new List<string>();

        [DataMember]
        public IList<string> MealLocationTexts { get; set; } = new List<string>();

        [DataMember]
        public IList<string> ResidentCadreHeadingTexts { get; set; } = new List<string>();

        [DataMember]
        public string ResidentCadreHeadingSuffix { get; set; }

        [DataMember]
        public IList<ManualTextReplacement> FixedReplacements { get; set; } = new List<ManualTextReplacement>();
    }

    [DataContract]
    public sealed class ManualTextReplacement
    {
        [DataMember]
        public string Source { get; set; }

        [DataMember]
        public string Target { get; set; }
    }

    public sealed class ManualGenerationResult
    {
        public bool Success { get; set; }
        public bool Cancelled { get; set; }
        public string OutputFile { get; set; }
        public string PdfFile { get; set; }
        public string ErrorMessage { get; set; }
    }
}
