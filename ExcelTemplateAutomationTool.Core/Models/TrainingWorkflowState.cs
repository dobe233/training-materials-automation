namespace ExcelTemplateAutomationTool.Core.Models
{
    public sealed class TrainingWorkflowState
    {
        public string PersonnelFilePath { get; set; }
        public int PersonnelCount { get; set; }
        public string CourseFilePath { get; set; }
        public int CourseCount { get; set; }
        public string Campus { get; set; }
        public string SignInOutputPath { get; set; }
        public string ManualOutputPath { get; set; }
        public string SeatCardOutputPath { get; set; }

        public bool PreparationComplete =>
            !string.IsNullOrWhiteSpace(PersonnelFilePath) &&
            PersonnelCount > 0 &&
            !string.IsNullOrWhiteSpace(CourseFilePath) &&
            CourseCount > 0 &&
            !string.IsNullOrWhiteSpace(Campus);

        public bool SignInComplete => !string.IsNullOrWhiteSpace(SignInOutputPath);

        public bool ManualComplete => !string.IsNullOrWhiteSpace(ManualOutputPath);

        public bool SeatCardComplete => !string.IsNullOrWhiteSpace(SeatCardOutputPath);
    }
}
