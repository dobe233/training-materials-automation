using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Windows.Input;
using ExcelTemplateAutomationTool.Config.AppConfig;
using ExcelTemplateAutomationTool.Config.TemplateConfig;
using ExcelTemplateAutomationTool.Core.Interfaces;
using ExcelTemplateAutomationTool.Core.Models;
using ExcelTemplateAutomationTool.Data.Repository;
using ExcelTemplateAutomationTool.Excel.Services;
using ExcelTemplateAutomationTool.UI.Services;
using ExcelTemplateAutomationTool.Word.Readers;
using ExcelTemplateAutomationTool.Word.WordInteropEngine;

namespace ExcelTemplateAutomationTool.UI.ViewModels
{
    public sealed class ManualViewModel : ObservableObject
    {
        private readonly ISignInWorkbookReader _signInReader = new ComSignInWorkbookReader();
        private readonly ICourseScheduleReader _courseReader = new CourseScheduleReader(new ComCourseScheduleWorkbookReader());
        private readonly TaskHistoryService _historyService;
        private readonly AppPaths _appPaths;
        private ManualTemplateDefinition _manualTemplate;
        private string _configPath;
        private string _templatePath;
        private string _selectedManualCampus = "示例乙校区";
        private SignInSourceData _signIn;
        private CourseScheduleData _schedule;
        private string _signInPath;
        private string _coursePath;
        private string _lastOutputFile;
        private ICommand _workflowContinueCommand;
        private string _statusText = "请导入签到表和课程表。";
        private string _morningAssemblyTimeText;
        private string _afternoonAssemblyTimeText;
        private string _eveningAssemblyTimeText;
        private string _mealLocation;
        private bool _mealLocationConfirmed;
        private string _residentCadreUnit;
        private bool _residentCadreUnitConfirmed;
        private int _classSize = 12;
        private bool _classGroupingConfirmed;
        private bool _classLeadersConfirmed;
        private bool _differentMorningFirstClassTimesConfirmed;
        private bool _differentAfternoonFirstClassTimesConfirmed;
        private bool _differentEveningFirstClassTimesConfirmed;
        private bool _exportPdf = true;
        private bool _isGenerating;
        private bool _isImporting;
        private string _busyText = "正在处理文件";
        private string _busyDetailText = "正在读取并校验文件，请稍候";
        private CancellationTokenSource _generationCancellation;
        private double _progressValue;
        private bool _canCancel;

        public ManualViewModel()
        {
            _appPaths = AppServices.Paths;
            _historyService = AppServices.TaskHistory;
            AppServices.GenerationGate.StateChanged += GenerationGate_StateChanged;
            BrowseSignInCommand = new RelayCommand(BrowseSignIn, CanImport);
            BrowseCourseCommand = new RelayCommand(BrowseCourse, CanImport);
            ApplyClassGroupingCommand = new RelayCommand(ApplyClassGrouping, () => !IsImporting && !IsGenerating && People.Count > 0 && ClassSize > 0);
            GenerateCommand = new RelayCommand(Generate, CanGenerate);
            CancelCommand = new RelayCommand(CancelGeneration, () => IsGenerating && CanCancel);
            SelectCampusATemplateCommand = new RelayCommand(() => SelectTemplateCampus("示例甲校区"), () => !IsBusy);
            SelectCampusBTemplateCommand = new RelayCommand(() => SelectTemplateCampus("示例乙校区"), () => !IsBusy);
            BrowseTemplateCommand = new RelayCommand(BrowseTemplate, CanImport);
            LoadTemplate("示例乙校区");
            RestoreImportedTemplate();
        }

        public ObservableCollection<ManualPersonViewModel> People { get; } = new ObservableCollection<ManualPersonViewModel>();
        public ObservableCollection<CourseSessionViewModel> Sessions { get; } = new ObservableCollection<CourseSessionViewModel>();
        public ObservableCollection<string> MealLocationOptions { get; } = new ObservableCollection<string>();
        public string ConfigPath { get => _configPath; private set => SetProperty(ref _configPath, value); }
        public string TemplatePath { get => _templatePath; private set => SetProperty(ref _templatePath, value); }
        public string SelectedManualCampus => _selectedManualCampus;
        public bool IsCampusATemplateSelected => _selectedManualCampus == "示例甲校区";
        public bool IsCampusBTemplateSelected => _selectedManualCampus == "示例乙校区";
        public string ManualTemplateName => _manualTemplate?.Name ?? "模板加载失败";
        public string ManualTemplateVersion => _manualTemplate?.Version ?? "-";
        public string SignInPath
        {
            get => _signInPath;
            private set
            {
                if (SetProperty(ref _signInPath, value)) OnPropertyChanged(nameof(SignInFileName));
            }
        }
        public string CoursePath
        {
            get => _coursePath;
            private set
            {
                if (SetProperty(ref _coursePath, value)) OnPropertyChanged(nameof(CourseFileName));
            }
        }
        public string SignInFileName => string.IsNullOrWhiteSpace(SignInPath) ? "尚未选择签到表" : Path.GetFileName(SignInPath);
        public string CourseFileName => string.IsNullOrWhiteSpace(CoursePath) ? "尚未选择课程表" : Path.GetFileName(CoursePath);
        public string LastOutputFile { get => _lastOutputFile; private set => SetProperty(ref _lastOutputFile, value); }
        public ICommand WorkflowContinueCommand
        {
            get => _workflowContinueCommand;
            set => SetProperty(ref _workflowContinueCommand, value);
        }
        public string TrainingTitle => _signIn?.TrainingTitle ?? "-";
        public string TrainingDate => _signIn?.StartDate.HasValue == true ? _signIn.StartDate.Value.ToString("yyyy-MM-dd") + " 至 " + _signIn.EndDate.Value.ToString("yyyy-MM-dd") : "-";
        public int PeopleCount => People.Count;
        public int CourseCount => Sessions.Count;
        public bool HasSelectedMorningFirstClass => HasSelectedFirstClass("上午");
        public bool HasSelectedAfternoonFirstClass => HasSelectedFirstClass("下午");
        public bool HasSelectedEveningFirstClass => HasSelectedFirstClass("晚上");
        public bool HasDifferentMorningFirstClassTimes => HasDifferentFirstClassTimes("上午");
        public bool HasDifferentAfternoonFirstClassTimes => HasDifferentFirstClassTimes("下午");
        public bool HasDifferentEveningFirstClassTimes => HasDifferentFirstClassTimes("晚上");
        public string StatusText { get => _statusText; private set => SetProperty(ref _statusText, value); }
        public string MorningAssemblyTimeText { get => _morningAssemblyTimeText; set { SetProperty(ref _morningAssemblyTimeText, value); RaiseCommandStates(); } }
        public string AfternoonAssemblyTimeText { get => _afternoonAssemblyTimeText; set { SetProperty(ref _afternoonAssemblyTimeText, value); RaiseCommandStates(); } }
        public string EveningAssemblyTimeText { get => _eveningAssemblyTimeText; set { SetProperty(ref _eveningAssemblyTimeText, value); RaiseCommandStates(); } }
        public string MealLocation
        {
            get => _mealLocation;
            set
            {
                if (SetProperty(ref _mealLocation, value))
                {
                    MealLocationConfirmed = false;
                    RaiseCommandStates();
                }
            }
        }
        public bool MealLocationConfirmed { get => _mealLocationConfirmed; set { SetProperty(ref _mealLocationConfirmed, value); RaiseCommandStates(); } }
        public string ResidentCadreUnit
        {
            get => _residentCadreUnit;
            set
            {
                if (SetProperty(ref _residentCadreUnit, value))
                {
                    ResidentCadreUnitConfirmed = false;
                    RaiseCommandStates();
                }
            }
        }
        public bool ResidentCadreUnitConfirmed { get => _residentCadreUnitConfirmed; set { SetProperty(ref _residentCadreUnitConfirmed, value); RaiseCommandStates(); } }
        public int ClassSize { get => _classSize; set { if (SetProperty(ref _classSize, value)) { ClassGroupingConfirmed = false; RaiseCommandStates(); } } }
        public bool ClassGroupingConfirmed { get => _classGroupingConfirmed; set { SetProperty(ref _classGroupingConfirmed, value); RaiseCommandStates(); } }
        public bool ClassLeadersConfirmed { get => _classLeadersConfirmed; set { SetProperty(ref _classLeadersConfirmed, value); RaiseCommandStates(); } }
        public bool DifferentMorningFirstClassTimesConfirmed { get => _differentMorningFirstClassTimesConfirmed; set { SetProperty(ref _differentMorningFirstClassTimesConfirmed, value); RaiseCommandStates(); } }
        public bool DifferentAfternoonFirstClassTimesConfirmed { get => _differentAfternoonFirstClassTimesConfirmed; set { SetProperty(ref _differentAfternoonFirstClassTimesConfirmed, value); RaiseCommandStates(); } }
        public bool DifferentEveningFirstClassTimesConfirmed { get => _differentEveningFirstClassTimesConfirmed; set { SetProperty(ref _differentEveningFirstClassTimesConfirmed, value); RaiseCommandStates(); } }
        public bool ExportPdf { get => _exportPdf; set => SetProperty(ref _exportPdf, value); }
        public bool IsGenerating { get => _isGenerating; private set { if (SetProperty(ref _isGenerating, value)) { OnPropertyChanged(nameof(IsBusy)); RaiseCommandStates(); } } }
        public bool IsImporting { get => _isImporting; private set { if (SetProperty(ref _isImporting, value)) { OnPropertyChanged(nameof(IsBusy)); RaiseCommandStates(); } } }
        public bool IsBusy => IsGenerating || IsImporting;
        public string BusyText { get => _busyText; private set => SetProperty(ref _busyText, value); }
        public string BusyDetailText { get => _busyDetailText; private set => SetProperty(ref _busyDetailText, value); }
        public double ProgressValue { get => _progressValue; private set => SetProperty(ref _progressValue, value); }
        public bool CanCancel
        {
            get => _canCancel;
            private set
            {
                if (SetProperty(ref _canCancel, value))
                {
                    (CancelCommand as RelayCommand)?.RaiseCanExecuteChanged();
                }
            }
        }
        public ICommand BrowseSignInCommand { get; }
        public ICommand BrowseCourseCommand { get; }
        public ICommand BrowseTemplateCommand { get; }

        private string ImportedTemplatePathFile => Path.Combine(_appPaths.DataDirectory, "manual-template-path.txt");

        private void BrowseTemplate()
        {
            using (var dialog = new OpenFileDialog
            {
                Title = "导入往期手册母版或配套配置",
                Filter = "手册母版或配置|*.docx;*.doc;*.json"
            })
            {
                if (dialog.ShowDialog() != DialogResult.OK) return;
                try
                {
                    LoadImportedTemplate(dialog.FileName, remember: true);
                }
                catch (Exception ex)
                {
                    StatusText = "母版未导入：" + FriendlyErrorFormatter.Format(ex.Message);
                }
            }
        }

        private void RestoreImportedTemplate()
        {
            if (!File.Exists(ImportedTemplatePathFile)) return;
            try
            {
                LoadImportedTemplate(File.ReadAllText(ImportedTemplatePathFile).Trim(), remember: false);
            }
            catch (Exception ex)
            {
                StatusText = "上次导入的母版无法读取，请重新选择：" + FriendlyErrorFormatter.Format(ex.Message);
            }
        }

        private void LoadImportedTemplate(string selectedPath, bool remember)
        {
            string configPath;
            string templatePath;
            var definition = new ManualTemplateConfigReader().ReadPackage(selectedPath, out configPath, out templatePath);
            if (remember) File.WriteAllText(ImportedTemplatePathFile, configPath);

            _manualTemplate = definition;
            _selectedManualCampus = "本机导入";
            ConfigPath = configPath;
            TemplatePath = templatePath;
            MealLocationOptions.Clear();
            foreach (var location in definition.Anchors.MealLocationTexts)
                MealLocationOptions.Add(location);
            MealLocation = string.Empty;
            MealLocationConfirmed = false;
            ResidentCadreUnit = string.Empty;
            ResidentCadreUnitConfirmed = false;
            StatusText = "已导入手册母版。请导入签到表和课程表并确认当期信息。";
            NotifyTemplateChanged();
        }
        public ICommand ApplyClassGroupingCommand { get; }
        public ICommand GenerateCommand { get; }
        public ICommand CancelCommand { get; }
        public ICommand SelectCampusATemplateCommand { get; }
        public ICommand SelectCampusBTemplateCommand { get; }

        public void UseWorkflowCampus(string campus)
        {
            if (IsBusy || _selectedManualCampus == "本机导入" || string.IsNullOrWhiteSpace(campus)) return;
            SelectTemplateCampus(campus);
        }

        public void ResetWorkflowOutput()
        {
            LastOutputFile = null;
        }

        private void SelectTemplateCampus(string campus)
        {
            if (IsBusy || string.Equals(_selectedManualCampus, campus, StringComparison.Ordinal)) return;
            if (File.Exists(ImportedTemplatePathFile))
            {
                try { File.Delete(ImportedTemplatePathFile); }
                catch (IOException ex) { AppLogger.Error("ManualTemplate", ex); }
                catch (UnauthorizedAccessException ex) { AppLogger.Error("ManualTemplate", ex); }
            }
            LoadTemplate(campus);
        }

        private void LoadTemplate(string campus)
        {
            var directory = string.Equals(campus, "示例甲校区", StringComparison.Ordinal)
                ? _appPaths.CampusAManualTemplateDirectory
                : _appPaths.CampusBManualTemplateDirectory;
            _selectedManualCampus = campus;
            ConfigureManualDetailOptions(campus);
            ConfigPath = Path.Combine(directory, "config.json");
            try
            {
                string configPath;
                string templatePath;
                _manualTemplate = new ManualTemplateConfigReader().ReadPackage(ConfigPath, out configPath, out templatePath);
                TemplatePath = templatePath;
                StatusText = "已选择" + campus + "手册模板。请导入签到表和课程表。";
            }
            catch (Exception ex)
            {
                _manualTemplate = null;
                TemplatePath = string.Empty;
                AppLogger.Error("ManualTemplate", ex);
                StatusText = "学员手册模板配置加载失败：" + FriendlyErrorFormatter.Format(ex);
            }

            NotifyTemplateChanged();
        }

        private void NotifyTemplateChanged()
        {
            OnPropertyChanged(nameof(SelectedManualCampus));
            OnPropertyChanged(nameof(IsCampusATemplateSelected));
            OnPropertyChanged(nameof(IsCampusBTemplateSelected));
            OnPropertyChanged(nameof(ManualTemplateName));
            OnPropertyChanged(nameof(ManualTemplateVersion));
            RaiseCommandStates();
        }

        private void ConfigureManualDetailOptions(string campus)
        {
            MealLocationOptions.Clear();
            if (string.Equals(campus, "示例甲校区", StringComparison.Ordinal))
            {
                MealLocationOptions.Add("示例餐厅");
                MealLocationOptions.Add("示例餐厅三楼");
            }
            else
            {
                MealLocationOptions.Add("学校饭堂一楼");
                MealLocationOptions.Add("学校饭堂二楼");
                MealLocationOptions.Add("学校饭堂三楼");
            }

            MealLocation = string.Empty;
            MealLocationConfirmed = false;
            ResidentCadreUnit = string.Empty;
            ResidentCadreUnitConfirmed = false;
        }

        private async void BrowseSignIn()
        {
            var path = PickFile("选择签到表", "Excel 签到表 (*.xls;*.xlsx)|*.xls;*.xlsx");
            if (path == null) return;
            await ImportSignInAsync(path);
        }

        public async Task<bool> ImportSignInAsync(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path) || IsBusy) return false;
            if (_signIn != null && string.Equals(SignInPath, path, StringComparison.OrdinalIgnoreCase)) return true;
            BusyText = "正在导入签到表";
            BusyDetailText = "正在读取学员、日期和住宿信息，请稍候";
            StatusText = "正在读取签到表，请稍候...";
            IsImporting = true;
            try
            {
                var imported = await RunOnStaThreadAsync(() => _signInReader.Read(path));
                LastOutputFile = null;
                _signIn = imported;
                People.Clear();
                foreach (var person in _signIn.People) People.Add(new ManualPersonViewModel(person));
                SignInPath = path;
                ClassGroupingConfirmed = false;
                ClassLeadersConfirmed = false;
                OnPropertyChanged(nameof(TrainingTitle));
                OnPropertyChanged(nameof(TrainingDate));
                OnPropertyChanged(nameof(PeopleCount));
                StatusText = "签到表读取完成。请确认承办人员、班级划分和班长。";
                return true;
            }
            catch (Exception ex)
            {
                AppLogger.Error("ManualSignInImport", ex);
                StatusText = "签到表读取失败：" + FriendlyErrorFormatter.Format(ex);
                return false;
            }
            finally { IsImporting = false; }
        }

        private async void BrowseCourse()
        {
            var path = PickFile("选择课程表", "课程表 (*.docx;*.doc;*.xls;*.xlsx)|*.docx;*.doc;*.xls;*.xlsx");
            if (path == null) return;
            BusyText = "正在导入课程表";
            BusyDetailText = "正在解析课程日期、时间和授课信息，请稍候";
            StatusText = "正在解析课程日期、时间和授课信息...";
            IsImporting = true;
            try
            {
                var imported = await RunOnStaThreadAsync(() => _courseReader.Read(path));
                LastOutputFile = null;
                _schedule = imported;
                Sessions.Clear();
                foreach (var session in _schedule.Sessions)
                {
                    var item = new CourseSessionViewModel(session);
                    item.FirstClassChanged += Session_FirstClassChanged;
                    item.StartTimeChanged += Session_StartTimeChanged;
                    item.PeriodChanged += Session_PeriodChanged;
                    Sessions.Add(item);
                }
                CoursePath = path;
                var autoSelectedCount = AutoSelectFirstClassesFromSchedule();
                RecalculateFirstClassRules();
                OnPropertyChanged(nameof(CourseCount));
                var missingTimeCount = Sessions.Count(item => !item.StartTime.HasValue);
                var missingPeriodCount = Sessions.Count(item => !IsKnownPeriod(item.PeriodText));
                var importStatus = "全部 " + Sessions.Count + " 项课程都会写入手册。已从课程表自动标记 " + autoSelectedCount + " 个集合首课，可直接改选。";
                if (missingPeriodCount > 0)
                {
                    importStatus += "其中 " + missingPeriodCount + " 条时段无法确定，仅在需要用其调整集合时间时选择时段。";
                }
                else if (missingTimeCount > 0)
                {
                    importStatus += "其中 " + missingTimeCount + " 条没有明确钟点，仅在用其调整集合时间时填写首课开始时间。";
                }
                StatusText = importStatus;
            }
            catch (Exception ex)
            {
                AppLogger.Error("ManualCourseImport", ex);
                StatusText = "课程表读取失败：" + FriendlyErrorFormatter.Format(ex);
            }
            finally { IsImporting = false; }
        }

        private void Session_FirstClassChanged(object sender, EventArgs e)
        {
            var changed = (CourseSessionViewModel)sender;
            if (changed.IsFirstClass)
            {
                if (!IsKnownPeriod(changed.PeriodText))
                {
                    changed.SetFirstClassSilently(false);
                    StatusText = "请先为该课程选择上午、下午或晚上，再勾选首课。";
                    return;
                }
                foreach (var item in Sessions.Where(item => item != changed && item.DateKey == changed.DateKey && item.PeriodText == changed.PeriodText))
                {
                    item.SetFirstClassSilently(false);
                }
            }
            RecalculateFirstClassRules();
        }

        private int AutoSelectFirstClassesFromSchedule()
        {
            foreach (var item in Sessions) item.SetFirstClassSilently(false);

            var indexedSessions = Sessions.Select((item, index) => new { Item = item, Index = index });
            var groups = indexedSessions
                .Where(entry => !string.IsNullOrWhiteSpace(entry.Item.DateKey) &&
                                IsKnownPeriod(entry.Item.PeriodText) &&
                                entry.Item.StartTime.HasValue)
                .GroupBy(entry => new { entry.Item.DateKey, entry.Item.PeriodText });

            var selectedCount = 0;
            foreach (var group in groups)
            {
                var first = group
                    .OrderBy(entry => entry.Item.StartTime.Value)
                    .ThenBy(entry => entry.Index)
                    .First();
                first.Item.SetFirstClassSilently(true);
                selectedCount++;
            }
            return selectedCount;
        }

        private void Session_StartTimeChanged(object sender, EventArgs e)
        {
            RecalculateFirstClassRules();
        }

        private void Session_PeriodChanged(object sender, EventArgs e)
        {
            var changed = (CourseSessionViewModel)sender;
            if (changed.IsFirstClass && IsKnownPeriod(changed.PeriodText))
            {
                foreach (var item in Sessions.Where(item => item != changed && item.DateKey == changed.DateKey && item.PeriodText == changed.PeriodText))
                {
                    item.SetFirstClassSilently(false);
                }
            }
            RecalculateFirstClassRules();
        }

        private void RecalculateFirstClassRules()
        {
            RecalculateAssemblyTime("上午", value => MorningAssemblyTimeText = value, value => DifferentMorningFirstClassTimesConfirmed = value);
            RecalculateAssemblyTime("下午", value => AfternoonAssemblyTimeText = value, value => DifferentAfternoonFirstClassTimesConfirmed = value);
            RecalculateAssemblyTime("晚上", value => EveningAssemblyTimeText = value, value => DifferentEveningFirstClassTimesConfirmed = value);
            OnPropertyChanged(nameof(HasSelectedMorningFirstClass));
            OnPropertyChanged(nameof(HasSelectedAfternoonFirstClass));
            OnPropertyChanged(nameof(HasSelectedEveningFirstClass));
            OnPropertyChanged(nameof(HasDifferentMorningFirstClassTimes));
            OnPropertyChanged(nameof(HasDifferentAfternoonFirstClassTimes));
            OnPropertyChanged(nameof(HasDifferentEveningFirstClassTimes));
            RaiseCommandStates();
        }

        private void RecalculateAssemblyTime(string period, Action<string> setTimeText, Action<bool> setConfirmation)
        {
            var times = Sessions
                .Where(item => item.IsFirstClass && item.PeriodText == period && item.StartTime.HasValue)
                .Select(item => item.StartTime.Value)
                .ToList();
            var distinctTimes = times.Distinct().ToList();
            setConfirmation(false);
            setTimeText(distinctTimes.Count == 1
                ? distinctTimes[0].Subtract(TimeSpan.FromMinutes(15)).ToString(@"hh\:mm")
                : string.Empty);
        }

        private bool HasSelectedFirstClass(string period)
        {
            return Sessions.Any(item => item.IsFirstClass && item.PeriodText == period);
        }

        private bool HasDifferentFirstClassTimes(string period)
        {
            return Sessions
                .Where(item => item.IsFirstClass && item.PeriodText == period && item.StartTime.HasValue)
                .Select(item => item.StartTime.Value)
                .Distinct()
                .Count() > 1;
        }

        private void ApplyClassGrouping()
        {
            if (ClassSize <= 0) return;
            var students = People.Where(item => !item.IsOrganizer).ToList();
            for (var index = 0; index < students.Count; index++)
            {
                students[index].ClassName = FormatClassName(index / ClassSize + 1);
                students[index].IsClassLeader = false;
            }
            ClassGroupingConfirmed = false;
            ClassLeadersConfirmed = false;
            StatusText = "已按每班 " + ClassSize + " 人生成分班预览，请检查后勾选确认，并指定每班班长。";
        }

        private async void Generate()
        {
            var error = ValidateForGeneration();
            if (error != null) { StatusText = error; return; }
            try
            {
                TimeSpan remaining;
                if (!AppServices.GenerationGate.TryStart("Manual", out remaining))
                {
                    StatusText = AppServices.GenerationGate.GetWaitMessage("Manual");
                    return;
                }
            }
            catch (Exception ex)
            {
                AppLogger.Error("ManualCooldown", ex);
                StatusText = "无法记录生成状态，已停止生成：" + FriendlyErrorFormatter.Format(ex);
                return;
            }
            BusyText = "正在生成正式手册";
            BusyDetailText = "正在写入课程、学员、页眉页脚并导出最终文件，请稍候";
            StatusText = "正在生成学员手册，请稍候...";
            IsGenerating = true;
            _generationCancellation = new CancellationTokenSource();
            ProgressValue = 0;
            CanCancel = true;
            await Task.Yield();
            var started = DateTime.Now;
            try
            {
                var request = new ManualGenerationRequest
                {
                    TemplateDefinition = _manualTemplate,
                    TemplatePath = TemplatePath,
                    TemplatePassword = _manualTemplate.TemplatePassword,
                    CourseFilePath = CoursePath,
                    OutputDirectory = _appPaths.OutputDirectory,
                    LogDirectory = _appPaths.LogsDirectory,
                    OutputFileName = TrainingTitle + "学员手册",
                    OutputPassword = _manualTemplate.OutputPassword,
                    ExportPdf = ExportPdf,
                    OutputConflictPolicy = AppServices.Settings.OutputConflictPolicy,
                    CancellationToken = _generationCancellation.Token,
                    Progress = ReportProgress,
                    TrainingTitle = TrainingTitle,
                    StartDate = _signIn.StartDate.Value,
                    EndDate = _signIn.EndDate.Value,
                    MorningAssemblyTime = ParseOptionalTime(MorningAssemblyTimeText),
                    AfternoonAssemblyTime = ParseOptionalTime(AfternoonAssemblyTimeText),
                    EveningAssemblyTime = ParseOptionalTime(EveningAssemblyTimeText),
                    MealLocation = MealLocation.Trim(),
                    ResidentCadreUnit = ResidentCadreUnit.Trim(),
                    // Every parsed course is exported. First-class flags only drive assembly-time overrides.
                    CourseSessions = Sessions.Select(item => item.Model).ToList(),
                    CourseNotes = _schedule.Notes.ToList(),
                    Students = People.Where(item => !item.IsOrganizer).Select(item => item.Model).ToList(),
                    Organizers = People.Where(item => item.IsOrganizer).Select(item => item.Model).ToList(),
                    DutyAssignments = new List<DutyAssignment>()
                };
                var result = await RunOnStaThreadAsync(() => { using (IWordEngine engine = new ComWordEngine()) return engine.Generate(request); });
                _historyService.Add(new TaskHistory
                {
                    Id = Guid.NewGuid().ToString("N"), TemplateId = _manualTemplate.TemplateId, TaskType = "学员手册",
                    InputFile = SignInPath, StartTime = started,
                    EndTime = DateTime.Now, Status = result.Success ? "Success" : (result.Cancelled ? "Cancelled" : "Failed"), OutputFile = result.OutputFile,
                    PdfFile = result.PdfFile, ErrorMessage = result.ErrorMessage
                });
                StatusText = result.Success
                    ? "手册生成完成，最终文件已保存到自动化生成成品文件夹。"
                    : (result.Cancelled ? result.ErrorMessage : "手册生成失败：" + FriendlyErrorFormatter.Format(result.ErrorMessage));
                if (result.Success) LastOutputFile = result.OutputFile;
                if (!result.Success && !result.Cancelled) AppLogger.Error("Manual", result.ErrorMessage);
            }
            catch (Exception ex)
            {
                _historyService.Add(new TaskHistory
                {
                    Id = Guid.NewGuid().ToString("N"), TemplateId = _manualTemplate?.TemplateId ?? "manual",
                    TaskType = "学员手册", InputFile = SignInPath, StartTime = started, EndTime = DateTime.Now,
                    Status = "Failed", ErrorMessage = ex.Message
                });
                AppLogger.Error("Manual", ex);
                StatusText = "手册生成失败：" + FriendlyErrorFormatter.Format(ex);
            }
            finally
            {
                CanCancel = false;
                IsGenerating = false;
                _generationCancellation?.Dispose();
                _generationCancellation = null;
            }
        }

        private bool CanGenerate() { return !IsBusy && !AppServices.GenerationGate.IsCoolingDown("Manual") && _manualTemplate != null && File.Exists(TemplatePath) && _signIn != null && _schedule != null; }
        private bool CanImport() { return !IsBusy; }

        private string ValidateForGeneration()
        {
            if (_signIn == null || _schedule == null) return "请先导入签到表和课程表。";
            if (string.IsNullOrWhiteSpace(MealLocation)) return "请选择或输入就餐安排地点。";
            if (!MealLocationConfirmed) return "请检查就餐安排地点并勾选人工确认。";
            if (string.IsNullOrWhiteSpace(ResidentCadreUnit)) return "请填写驻班干部前的单位来源。";
            if (!ResidentCadreUnitConfirmed) return "请检查驻班干部单位来源并勾选人工确认。";
            if (Sessions.Any(item => item.IsFirstClass && !IsKnownPeriod(item.PeriodText))) return "已勾选的首课中仍有课程没有明确时段，请选择上午、下午或晚上。";
            var selectedPeriodGroups = Sessions.Where(item => item.IsFirstClass).GroupBy(item => new { item.DateKey, item.PeriodText }).ToList();
            if (selectedPeriodGroups.Any(group => group.Count() > 1)) return "同一天的同一时段最多只能指定一节首课。";
            if (Sessions.Where(item => item.IsFirstClass).Any(item => item.StartTime == null)) return "所选首课没有可识别的开始时间，请在“首课开始”列人工填写 HH:mm。";
            var assemblyError = ValidateAssemblyTime("上午", MorningAssemblyTimeText, HasDifferentMorningFirstClassTimes, DifferentMorningFirstClassTimesConfirmed)
                                ?? ValidateAssemblyTime("下午", AfternoonAssemblyTimeText, HasDifferentAfternoonFirstClassTimes, DifferentAfternoonFirstClassTimesConfirmed)
                                ?? ValidateAssemblyTime("晚上", EveningAssemblyTimeText, HasDifferentEveningFirstClassTimes, DifferentEveningFirstClassTimesConfirmed);
            if (assemblyError != null) return assemblyError;
            if (!ClassGroupingConfirmed) return "请检查班级人数划分并勾选确认。";
            if (People.Where(item => !item.IsOrganizer).Any(item => string.IsNullOrWhiteSpace(item.ClassName))) return "仍有学员没有班别，请先完成班级划分。";
            if (!ClassLeadersConfirmed) return "请指定班长并勾选班长确认。";
            var classes = People.Where(item => !item.IsOrganizer).GroupBy(item => item.ClassName);
            if (classes.Any(group => group.Count(item => item.IsClassLeader) != 1)) return "每个班必须指定且只指定一名班长。";
            if (People.Any(item => item.IsOrganizer && string.IsNullOrWhiteSpace(item.OrganizerPosition))) return "承办人员职务缺失，请在名单预览中人工填写。";
            if (!File.Exists(TemplatePath)) return "当前手册母版不存在，请重新导入或选择其他母版。";
            return null;
        }

        private static bool IsKnownPeriod(string value)
        {
            return value == "上午" || value == "下午" || value == "晚上";
        }

        private string ValidateAssemblyTime(string period, string value, bool hasDifferentTimes, bool confirmed)
        {
            if (!HasSelectedFirstClass(period)) return null;
            if (!TimeSpan.TryParseExact(value, @"hh\:mm", CultureInfo.InvariantCulture, out _))
            {
                return "请填写有效的" + period + "集合时间，例如 08:15。";
            }
            if (hasDifferentTimes && !confirmed)
            {
                return "各天" + period + "首课时间不一致，请填写统一集合时间并勾选人工确认。";
            }
            return null;
        }

        private static TimeSpan? ParseOptionalTime(string value)
        {
            return TimeSpan.TryParseExact(value, @"hh\:mm", CultureInfo.InvariantCulture, out var parsed)
                ? (TimeSpan?)parsed
                : null;
        }

        private void RaiseCommandStates()
        {
            (GenerateCommand as RelayCommand)?.RaiseCanExecuteChanged();
            (ApplyClassGroupingCommand as RelayCommand)?.RaiseCanExecuteChanged();
            (BrowseSignInCommand as RelayCommand)?.RaiseCanExecuteChanged();
            (BrowseCourseCommand as RelayCommand)?.RaiseCanExecuteChanged();
            (BrowseTemplateCommand as RelayCommand)?.RaiseCanExecuteChanged();
            (CancelCommand as RelayCommand)?.RaiseCanExecuteChanged();
            (SelectCampusATemplateCommand as RelayCommand)?.RaiseCanExecuteChanged();
            (SelectCampusBTemplateCommand as RelayCommand)?.RaiseCanExecuteChanged();
        }

        private void GenerationGate_StateChanged(object sender, EventArgs e)
        {
            RaiseCommandStates();
        }

        private void ReportProgress(GenerationProgress progress)
        {
            if (progress == null) return;
            var dispatcher = System.Windows.Application.Current?.Dispatcher;
            Action update = () =>
            {
                ProgressValue = progress.Percentage;
                BusyText = progress.Stage;
                StatusText = progress.Stage;
                CanCancel = progress.CanCancel;
            };
            if (dispatcher != null && !dispatcher.CheckAccess()) dispatcher.BeginInvoke(update);
            else update();
        }

        private void CancelGeneration()
        {
            if (_generationCancellation == null || _generationCancellation.IsCancellationRequested) return;
            _generationCancellation.Cancel();
            CanCancel = false;
            BusyText = "已请求取消，正在完成当前安全步骤";
            StatusText = BusyText + "。";
        }

        private static string PickFile(string title, string filter)
        {
            using (var dialog = new OpenFileDialog { Title = title, Filter = filter })
            {
                return dialog.ShowDialog() == DialogResult.OK ? dialog.FileName : null;
            }
        }

        private static Task<T> RunOnStaThreadAsync<T>(Func<T> action)
        {
            var source = new TaskCompletionSource<T>();
            var thread = new Thread(() => { try { source.SetResult(action()); } catch (Exception ex) { source.SetException(ex); } });
            thread.SetApartmentState(ApartmentState.STA);
            thread.IsBackground = true;
            thread.Start();
            return source.Task;
        }

        private string FormatClassName(int number)
        {
            if (string.Equals(_manualTemplate?.ClassNameFormat, "Arabic", StringComparison.OrdinalIgnoreCase))
            {
                return number + "班";
            }
            var names = new[] { "一班", "二班", "三班", "四班", "五班", "六班", "七班", "八班", "九班", "十班" };
            return number >= 1 && number <= names.Length ? names[number - 1] : number + "班";
        }

    }
}
