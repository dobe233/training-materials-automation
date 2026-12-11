using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Data;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Data;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Forms;
using System.Windows.Input;
using ExcelTemplateAutomationTool.Config.AppConfig;
using ExcelTemplateAutomationTool.Config.TemplateConfig;
using ExcelTemplateAutomationTool.Core.Interfaces;
using ExcelTemplateAutomationTool.Core.Models;
using ExcelTemplateAutomationTool.Core.Services;
using ExcelTemplateAutomationTool.Data.Repository;
using ExcelTemplateAutomationTool.Excel.Services;
using ExcelTemplateAutomationTool.Excel.TemplateParser;
using ExcelTemplateAutomationTool.UI.Services;

namespace ExcelTemplateAutomationTool.UI.ViewModels
{
    public sealed class MainViewModel : ObservableObject
    {
        private readonly TemplateGenerationService _generationService = new TemplateGenerationService();
        private readonly RoomAllocationService _roomAllocationService = new RoomAllocationService();
        private readonly TaskHistoryService _historyService;
        private readonly IBuildingRoomRepository _buildingRoomRepository;
        private readonly IRoomSelectionPlanRepository _roomPlanRepository;
        private readonly BuildingRoomBackupService _roomBackupService;
        private readonly AppPaths _appPaths;
        private TemplateDefinition _template;
        private PersonnelMappingDefinition _personnelMapping;
        private string _personnelFilePath;
        private string _manualTrainingTitle;
        private string _derivedTrainingTitle;
        private string _buildingSearchText;
        private string _selectedCampus = "示例甲校区";
        private string _selectedBuilding = "示例甲栋";
        private string _roomAllocationMode = "Double";
        private string _statusText = "请选择人员名单文件。";
        private string _lastOutputFile;
        private string _allocationSummaryText = "尚未生成分房预览。";
        private bool _hasAllocationPreview;
        private bool _exportPdf;
        private bool _isGenerating;
        private bool _isImportingPersonnel;
        private bool _isEnforcingSingleCampusSelection;
        private int _ignoredPositionCount;
        private string _ignoredPositionExamples;
        private bool _ignoredPositionsConfirmed;
        private string _roomPlanName;
        private RoomSelectionPlan _selectedRoomPlan;
        private CancellationTokenSource _generationCancellation;
        private double _generationProgressValue;
        private string _generationProgressText = "正在准备生成";
        private bool _canCancelGeneration;
        private DateTime? _trainingStartDate = DateTime.Today;
        private DateTime? _trainingEndDate = DateTime.Today;
        private int _andaBuildingPriority = 1;
        private int _anshengBuildingPriority = 2;
        private int _buildingAPriority = 1;
        private int _buildingBPriority = 2;
        private int _buildingCPriority = 3;
        private int _selectedWorkspaceTabIndex;

        public MainViewModel()
        {
            _appPaths = AppServices.Paths;
            TemplateRootPath = _appPaths.SignInTemplateDirectory;
            ConfigPath = Path.Combine(TemplateRootPath, "config.json");
            TemplateFilePath = Path.Combine(TemplateRootPath, "签到表.xls");

            _historyService = AppServices.TaskHistory;
            _buildingRoomRepository = new CsvBuildingRoomRepository(_appPaths.BuildingRoomsFile);
            _roomPlanRepository = new FileRoomSelectionPlanRepository(_appPaths.RoomPlansDirectory);
            _roomBackupService = new BuildingRoomBackupService(_appPaths.BuildingRoomsFile, _appPaths.RoomBackupsDirectory);
            AppServices.GenerationGate.StateChanged += GenerationGate_StateChanged;
            _historyService.Changed += HistoryService_Changed;

            BuildingRoomsView = CollectionViewSource.GetDefaultView(BuildingRooms);
            BuildingRoomsView.Filter = FilterBuildingRoom;
            BuildingRoomsView.SortDescriptions.Add(new SortDescription(nameof(BuildingRoomViewModel.RoomNumber), ListSortDirection.Ascending));
            BuildingRoomsView.GroupDescriptions.Add(new PropertyGroupDescription(nameof(BuildingRoomViewModel.Floor)));

            Workflow = new TrainingWorkflowState { Campus = _selectedCampus };
            Manual = new ManualViewModel();
            SeatCard = new SeatCardViewModel();
            Manual.PropertyChanged += ChildWorkflowViewModel_PropertyChanged;
            SeatCard.PropertyChanged += ChildWorkflowViewModel_PropertyChanged;

            BrowsePersonnelCommand = new RelayCommand(BrowsePersonnel, () => !IsImportingPersonnel && !IsGenerating);
            ClearPersonnelCommand = new RelayCommand(ClearPersonnel, () => !IsImportingPersonnel && !string.IsNullOrWhiteSpace(PersonnelFilePath));
            GenerateCommand = new RelayCommand(Generate, CanGenerate);
            OpenDebugCommand = new RelayCommand(OpenDebug);
            AddBuildingRoomCommand = new RelayCommand(AddBuildingRoom);
            SaveBuildingRoomsCommand = new RelayCommand(SaveBuildingRooms);
            ReloadBuildingRoomsCommand = new RelayCommand(LoadBuildingRooms);
            SelectAllBuildingRoomsCommand = new RelayCommand(SelectAllVisibleBuildingRooms);
            InvertBuildingSelectionCommand = new RelayCommand(InvertVisibleBuildingSelection);
            ClearBuildingSelectionCommand = new RelayCommand(ClearBuildingSelection);
            RemoveSelectedBuildingRoomsCommand = new RelayCommand(RemoveSelectedBuildingRooms);
            AutoAssignRoomsCommand = new RelayCommand(AutoAssignRooms, CanAssignRooms);
            SetAllDoubleRoomsCommand = new RelayCommand(() => SetAllRoomPreferences("双人间"), CanSetAllRoomPreferences);
            SetAllSingleRoomsCommand = new RelayCommand(() => SetAllRoomPreferences("单人间"), CanSetAllRoomPreferences);
            ShowExampleBuildingABuildingCommand = new RelayCommand(() => SelectBuilding("示例甲栋"));
            ShowExampleBuildingBBuildingCommand = new RelayCommand(() => SelectBuilding("示例乙栋"));
            ShowBuildingACommand = new RelayCommand(() => SelectBuilding("A栋"));
            ShowBuildingBCommand = new RelayCommand(() => SelectBuilding("B栋"));
            ShowBuildingCCommand = new RelayCommand(() => SelectBuilding("C栋"));
            ShowCampusACampusCommand = new RelayCommand(() => SelectCampus("示例甲校区"));
            ShowCampusBCampusCommand = new RelayCommand(() => SelectCampus("示例乙校区"));
            SaveRoomPlanCommand = new RelayCommand(SaveRoomPlan, () => BuildingRooms.Any(room => room.IsSelected));
            RestoreRoomPlanCommand = new RelayCommand(RestoreRoomPlan, () => SelectedRoomPlan != null);
            DeleteRoomPlanCommand = new RelayCommand(DeleteRoomPlan, () => SelectedRoomPlan != null);
            ExportRoomBackupCommand = new RelayCommand(ExportRoomBackup);
            ImportRoomBackupCommand = new RelayCommand(ImportRoomBackup);
            CancelGenerationCommand = new RelayCommand(CancelGeneration, () => IsGenerating && CanCancelGeneration);
            RefreshHistoryCommand = new RelayCommand(LoadHistory);
            OpenLogsCommand = new RelayCommand(() => OpenDirectory(_appPaths.LogsDirectory));
            OpenOutputDirectoryCommand = new RelayCommand(() => OpenDirectory(_appPaths.OutputDirectory));
            OpenHistoryOutputCommand = new RelayCommand<TaskHistory>(OpenHistoryOutput);
            ContinueToSignInCommand = new RelayCommand(ContinueToSignIn, () => Workflow.PreparationComplete);
            ContinueToManualCommand = new RelayCommand(ContinueToManual, () => Workflow.SignInComplete);
            ContinueToSeatCardCommand = new RelayCommand(ContinueToSeatCard, () => Workflow.ManualComplete);
            OpenBuildingRoomsCommand = new RelayCommand(() => SelectedWorkspaceTabIndex = 4);
            Manual.WorkflowContinueCommand = ContinueToSeatCardCommand;
            Manual.UseWorkflowCampus(_selectedCampus);

            LoadTemplate();
            SyncTrainingTitleField();
            SyncTrainingDateField();
            LoadHistory();
            LoadBuildingRooms();
            LoadRoomPlans();
            StatusText = _template == null ? "内置签到表模板加载失败，请打开调试画面查看。" : "签到表已内置，请导入人员名单。";
            RefreshWorkflowState();
        }

        public ObservableCollection<FieldInputViewModel> Fields { get; } = new ObservableCollection<FieldInputViewModel>();
        public ObservableCollection<TableInputViewModel> Tables { get; } = new ObservableCollection<TableInputViewModel>();
        public ObservableCollection<TaskHistory> History { get; } = new ObservableCollection<TaskHistory>();
        public ObservableCollection<BuildingRoomViewModel> BuildingRooms { get; } = new ObservableCollection<BuildingRoomViewModel>();
        public ObservableCollection<BuildingFloorViewModel> BuildingFloors { get; } = new ObservableCollection<BuildingFloorViewModel>();
        public ObservableCollection<RoomAllocationPreviewItemViewModel> AllocationPreview { get; } = new ObservableCollection<RoomAllocationPreviewItemViewModel>();
        public ObservableCollection<RoomSelectionPlan> RoomPlans { get; } = new ObservableCollection<RoomSelectionPlan>();
        public ObservableCollection<OutputPolicyOptionViewModel> OutputPolicyOptions { get; } = new ObservableCollection<OutputPolicyOptionViewModel>
        {
            new OutputPolicyOptionViewModel(OutputConflictPolicy.AutoNumber, "自动编号", "保留现有文件，新文件追加序号"),
            new OutputPolicyOptionViewModel(OutputConflictPolicy.ArchiveExisting, "归档旧版", "旧文件复制到历史版本后使用原名称"),
            new OutputPolicyOptionViewModel(OutputConflictPolicy.Overwrite, "覆盖", "安全替换同名文件")
        };

        public ICollectionView BuildingRoomsView { get; }
        public TrainingWorkflowState Workflow { get; }
        public ManualViewModel Manual { get; }
        public SeatCardViewModel SeatCard { get; }

        public int SelectedWorkspaceTabIndex
        {
            get => _selectedWorkspaceTabIndex;
            set => SetProperty(ref _selectedWorkspaceTabIndex, value);
        }

        public string PersonnelPreparationStatus => ImportedRowCount > 0 ? "已导入 " + ImportedRowCount + " 人" : "待导入";
        public string CoursePreparationStatus => Manual.CourseCount > 0 ? "已导入 " + Manual.CourseCount + " 项课程" : "待导入";
        public string CampusPreparationStatus => string.IsNullOrWhiteSpace(_selectedCampus) ? "待选择" : _selectedCampus;
        public string SignInWorkflowStatus => Workflow.SignInComplete ? "已生成" : "待生成";
        public string ManualWorkflowStatus => Workflow.ManualComplete ? "已生成" : "待生成";
        public string SeatCardWorkflowStatus => Workflow.SeatCardComplete ? "已生成" : "待生成";
        public string ConfigPath { get; }
        public string TemplateRootPath { get; }
        public string TemplateFilePath { get; }
        public string OutputDirectory => _appPaths.OutputDirectory;
        public string TemplateVersion => _template == null ? "-" : _template.Version;
        public TableInputViewModel DebugTable => Tables.FirstOrDefault();

        public string PersonnelFilePath
        {
            get => _personnelFilePath;
            private set
            {
                if (SetProperty(ref _personnelFilePath, value))
                {
                    if (Manual != null)
                    {
                        LastOutputFile = null;
                        Manual.ResetWorkflowOutput();
                        SeatCard.ResetWorkflowOutput();
                    }
                    OnPropertyChanged(nameof(PersonnelFileName));
                    RaiseCommandStates();
                    RefreshWorkflowState();
                }
            }
        }

        public string PersonnelFileName => string.IsNullOrWhiteSpace(PersonnelFilePath)
            ? "尚未选择人员名单"
            : Path.GetFileName(PersonnelFilePath);

        public string ManualTrainingTitle
        {
            get => _manualTrainingTitle;
            set
            {
                if (SetProperty(ref _manualTrainingTitle, value))
                {
                    OnPropertyChanged(nameof(EffectiveTrainingTitle));
                    SyncTrainingTitleField();
                    if (string.IsNullOrWhiteSpace(RoomPlanName) && !string.IsNullOrWhiteSpace(value))
                    {
                        RoomPlanName = NormalizeTrainingTitle(value);
                    }
                }
            }
        }

        public string EffectiveTrainingTitle => GetEffectiveTrainingTitle();

        public string RoomPlanName
        {
            get => _roomPlanName;
            set => SetProperty(ref _roomPlanName, value);
        }

        public RoomSelectionPlan SelectedRoomPlan
        {
            get => _selectedRoomPlan;
            set
            {
                if (SetProperty(ref _selectedRoomPlan, value))
                {
                    (RestoreRoomPlanCommand as RelayCommand)?.RaiseCanExecuteChanged();
                    (DeleteRoomPlanCommand as RelayCommand)?.RaiseCanExecuteChanged();
                }
            }
        }

        public OutputPolicyOptionViewModel SelectedOutputPolicyOption
        {
            get => OutputPolicyOptions.First(option => option.Value == AppServices.Settings.OutputConflictPolicy);
            set
            {
                if (value == null || value.Value == AppServices.Settings.OutputConflictPolicy) return;
                AppServices.Settings.OutputConflictPolicy = value.Value;
                OnPropertyChanged();
                StatusText = "同名文件处理已设置为“" + value.DisplayName + "”。";
            }
        }

        public bool UseSoftwareRendering
        {
            get => AppServices.Settings.UseSoftwareRendering;
            set
            {
                if (value == AppServices.Settings.UseSoftwareRendering) return;
                AppServices.Settings.UseSoftwareRendering = value;
                RenderOptions.ProcessRenderMode = value ? RenderMode.SoftwareOnly : RenderMode.Default;
                OnPropertyChanged();
                OnPropertyChanged(nameof(RenderingModeText));
                StatusText = value ? "已启用远程显示兼容模式。" : "已恢复硬件渲染模式。";
            }
        }

        public string RenderingModeText => UseSoftwareRendering
            ? "软件渲染，适合远程控制和兼容性优先场景"
            : "硬件渲染，适合本机显示性能优先场景";

        public int[] CampusAPriorityOptions { get; } = new[] { 1, 2 };
        public int[] CampusBPriorityOptions { get; } = new[] { 1, 2, 3 };

        public int ExampleBuildingABuildingPriority
        {
            get => _andaBuildingPriority;
            set => SetCampusABuildingPriority("示例甲栋", value);
        }

        public int ExampleBuildingBBuildingPriority
        {
            get => _anshengBuildingPriority;
            set => SetCampusABuildingPriority("示例乙栋", value);
        }

        public int BuildingAPriority
        {
            get => _buildingAPriority;
            set => SetCampusBBuildingPriority("A栋", value);
        }

        public int BuildingBPriority
        {
            get => _buildingBPriority;
            set => SetCampusBBuildingPriority("B栋", value);
        }

        public int BuildingCPriority
        {
            get => _buildingCPriority;
            set => SetCampusBBuildingPriority("C栋", value);
        }

        public int ImportedRowCount => Tables.Count == 0 ? 0 : ToRows(Tables[0].Data).Count;
        public bool HasIgnoredPositionNotice => _ignoredPositionCount > 0;
        public string IgnoredPositionNotice => _ignoredPositionCount <= 0
            ? string.Empty
            : "检测到 " + _ignoredPositionCount + " 人同时填写单位和具体职务。签到表只保留单位" +
              (string.IsNullOrWhiteSpace(_ignoredPositionExamples) ? string.Empty : "；职务示例：" + _ignoredPositionExamples) + "。";
        public bool IgnoredPositionsConfirmed
        {
            get => _ignoredPositionsConfirmed;
            set
            {
                if (SetProperty(ref _ignoredPositionsConfirmed, value))
                {
                    RaiseCommandStates();
                }
            }
        }
        public int BuildingRoomCount => BuildingRooms.Count;
        public int VisibleBuildingRoomCount => BuildingRoomsView.Cast<object>().Count();
        public int SelectedBuildingRoomCount => BuildingRooms.Count(room => room.IsSelected);
        public int LockedBuildingRoomCount => BuildingRooms.Count(room => room.IsLocked);
        public int ExampleBuildingABuildingRoomCount => BuildingRooms.Count(room => IsBuilding(room, "示例甲栋"));
        public int ExampleBuildingBBuildingRoomCount => BuildingRooms.Count(room => IsBuilding(room, "示例乙栋"));
        public int ExampleBuildingASelectedRoomCount => BuildingRooms.Count(room => IsBuilding(room, "示例甲栋") && room.IsSelected);
        public int ExampleBuildingBSelectedRoomCount => BuildingRooms.Count(room => IsBuilding(room, "示例乙栋") && room.IsSelected);
        public int BuildingARoomCount => BuildingRooms.Count(room => IsBuilding(room, "A栋"));
        public int BuildingBRoomCount => BuildingRooms.Count(room => IsBuilding(room, "B栋"));
        public int BuildingCRoomCount => BuildingRooms.Count(room => IsBuilding(room, "C栋"));
        public int BuildingASelectedRoomCount => BuildingRooms.Count(room => IsBuilding(room, "A栋") && room.IsSelected);
        public int BuildingBSelectedRoomCount => BuildingRooms.Count(room => IsBuilding(room, "B栋") && room.IsSelected);
        public int BuildingCSelectedRoomCount => BuildingRooms.Count(room => IsBuilding(room, "C栋") && room.IsSelected);
        public int CampusACampusRoomCount => BuildingRooms.Count(room => room.Campus == "示例甲校区");
        public int CampusBCampusRoomCount => BuildingRooms.Count(room => room.Campus == "示例乙校区");
        public bool IsExampleBuildingABuildingSelected => _selectedBuilding == "示例甲栋";
        public bool IsExampleBuildingBBuildingSelected => _selectedBuilding == "示例乙栋";
        public bool IsBuildingASelected => _selectedBuilding == "A栋";
        public bool IsBuildingBSelected => _selectedBuilding == "B栋";
        public bool IsBuildingCSelected => _selectedBuilding == "C栋";
        public bool IsCampusACampusSelected => _selectedCampus == "示例甲校区";
        public bool IsCampusBCampusSelected => _selectedCampus == "示例乙校区";
        public string SelectedCampusName => _selectedCampus;
        public string SelectedBuildingName => _selectedBuilding == "A栋" || _selectedBuilding == "B栋" || _selectedBuilding == "C栋"
            ? "宿舍" + _selectedBuilding
            : _selectedBuilding;

        public bool IsSingleRoomMode
        {
            get => _roomAllocationMode == "Single";
            set
            {
                if (value && _roomAllocationMode != "Single")
                {
                    _roomAllocationMode = "Single";
                    OnPropertyChanged();
                    OnPropertyChanged(nameof(IsDoubleRoomMode));
                    UpdateRoomSelectionAvailability();
                    RaiseCommandStates();
                }
            }
        }

        public bool IsDoubleRoomMode
        {
            get => _roomAllocationMode == "Double";
            set
            {
                if (value && _roomAllocationMode != "Double")
                {
                    _roomAllocationMode = "Double";
                    OnPropertyChanged();
                    OnPropertyChanged(nameof(IsSingleRoomMode));
                    UpdateRoomSelectionAvailability();
                    RaiseCommandStates();
                }
            }
        }

        public string BuildingSearchText
        {
            get => _buildingSearchText;
            set
            {
                if (SetProperty(ref _buildingSearchText, value))
                {
                    BuildingRoomsView.Refresh();
                    RebuildBuildingFloors();
                    OnPropertyChanged(nameof(VisibleBuildingRoomCount));
                }
            }
        }

        public string StatusText { get => _statusText; set => SetProperty(ref _statusText, value); }
        public string LastOutputFile
        {
            get => _lastOutputFile;
            private set
            {
                if (SetProperty(ref _lastOutputFile, value)) RefreshWorkflowState();
            }
        }
        public string AllocationSummaryText { get => _allocationSummaryText; private set => SetProperty(ref _allocationSummaryText, value); }
        public bool HasAllocationPreview { get => _hasAllocationPreview; private set => SetProperty(ref _hasAllocationPreview, value); }
        public bool ExportPdf { get => _exportPdf; set => SetProperty(ref _exportPdf, value); }
        private bool _useDailySignIn;
        public bool UseDailySignIn
        {
            get => _useDailySignIn;
            set
            {
                if (SetProperty(ref _useDailySignIn, value) && value) RefreshSignInDays();
            }
        }

        public ObservableCollection<SignInDay> SignInDays { get; } = new ObservableCollection<SignInDay>();

        private void RefreshSignInDays()
        {
            var previous = SignInDays.ToDictionary(day => day.Date);
            SignInDays.Clear();
            var start = (_trainingStartDate ?? DateTime.Today).Date;
            var end = (_trainingEndDate ?? start).Date;
            for (var offset = 0; offset <= (end - start).Days; offset++)
            {
                var date = start.AddDays(offset);
                SignInDay day;
                SignInDays.Add(previous.TryGetValue(date, out day) ? day : new SignInDay { Date = date });
            }
        }
        public bool IsGenerating
        {
            get => _isGenerating;
            private set
            {
                if (SetProperty(ref _isGenerating, value))
                {
                    RaiseCommandStates();
                }
            }
        }
        public bool IsImportingPersonnel
        {
            get => _isImportingPersonnel;
            private set
            {
                if (SetProperty(ref _isImportingPersonnel, value)) RaiseCommandStates();
            }
        }
        public double GenerationProgressValue
        {
            get => _generationProgressValue;
            private set => SetProperty(ref _generationProgressValue, value);
        }

        public string GenerationProgressText
        {
            get => _generationProgressText;
            private set => SetProperty(ref _generationProgressText, value);
        }

        public bool CanCancelGeneration
        {
            get => _canCancelGeneration;
            private set
            {
                if (SetProperty(ref _canCancelGeneration, value))
                {
                    (CancelGenerationCommand as RelayCommand)?.RaiseCanExecuteChanged();
                }
            }
        }
        public DateTime MinimumTrainingDate => DateTime.Today;

        public DateTime? TrainingStartDate
        {
            get => _trainingStartDate;
            set
            {
                var normalized = NormalizeTrainingDate(value, DateTime.Today);
                if (!SetProperty(ref _trainingStartDate, normalized))
                {
                    return;
                }

                OnPropertyChanged(nameof(TrainingEndMinimumDate));
                if (!_trainingEndDate.HasValue || _trainingEndDate.Value.Date < normalized)
                {
                    TrainingEndDate = normalized;
                }
                else
                {
                    SyncTrainingDateField();
                }
            }
        }

        public DateTime? TrainingEndDate
        {
            get => _trainingEndDate;
            set
            {
                var minimum = TrainingEndMinimumDate;
                var normalized = NormalizeTrainingDate(value, minimum);
                if (SetProperty(ref _trainingEndDate, normalized))
                {
                    SyncTrainingDateField();
                }
            }
        }

        public DateTime TrainingEndMinimumDate => (_trainingStartDate ?? DateTime.Today).Date;

        public string TrainingDateDisplay => FormatTrainingDateRange(
            _trainingStartDate ?? DateTime.Today,
            _trainingEndDate ?? _trainingStartDate ?? DateTime.Today);

        public ICommand BrowsePersonnelCommand { get; }
        public ICommand ClearPersonnelCommand { get; }
        public ICommand GenerateCommand { get; }
        public ICommand OpenDebugCommand { get; }
        public ICommand AddBuildingRoomCommand { get; }
        public ICommand SaveBuildingRoomsCommand { get; }
        public ICommand ReloadBuildingRoomsCommand { get; }
        public ICommand SelectAllBuildingRoomsCommand { get; }
        public ICommand InvertBuildingSelectionCommand { get; }
        public ICommand ClearBuildingSelectionCommand { get; }
        public ICommand RemoveSelectedBuildingRoomsCommand { get; }
        public ICommand AutoAssignRoomsCommand { get; }
        public ICommand SetAllDoubleRoomsCommand { get; }
        public ICommand SetAllSingleRoomsCommand { get; }
        public ICommand ShowExampleBuildingABuildingCommand { get; }
        public ICommand ShowExampleBuildingBBuildingCommand { get; }
        public ICommand ShowBuildingACommand { get; }
        public ICommand ShowBuildingBCommand { get; }
        public ICommand ShowBuildingCCommand { get; }
        public ICommand ShowCampusACampusCommand { get; }
        public ICommand ShowCampusBCampusCommand { get; }
        public ICommand SaveRoomPlanCommand { get; }
        public ICommand RestoreRoomPlanCommand { get; }
        public ICommand DeleteRoomPlanCommand { get; }
        public ICommand ExportRoomBackupCommand { get; }
        public ICommand ImportRoomBackupCommand { get; }
        public ICommand CancelGenerationCommand { get; }
        public ICommand RefreshHistoryCommand { get; }
        public ICommand OpenLogsCommand { get; }
        public ICommand OpenOutputDirectoryCommand { get; }
        public ICommand OpenHistoryOutputCommand { get; }
        public ICommand ContinueToSignInCommand { get; }
        public ICommand ContinueToManualCommand { get; }
        public ICommand ContinueToSeatCardCommand { get; }
        public ICommand OpenBuildingRoomsCommand { get; }

        private void ContinueToSignIn()
        {
            if (!Workflow.PreparationComplete) return;
            SelectedWorkspaceTabIndex = 1;
            StatusText = "资料准备完成，请设置住宿并生成签到表。";
        }

        private async void ContinueToManual()
        {
            if (!Workflow.SignInComplete || !File.Exists(Workflow.SignInOutputPath)) return;
            Manual.UseWorkflowCampus(_selectedCampus);
            SelectedWorkspaceTabIndex = 2;
            await Manual.ImportSignInAsync(Workflow.SignInOutputPath);
        }

        private async void ContinueToSeatCard()
        {
            if (!Workflow.ManualComplete) return;
            var signInPath = !string.IsNullOrWhiteSpace(Manual.SignInPath)
                ? Manual.SignInPath
                : Workflow.SignInOutputPath;
            SelectedWorkspaceTabIndex = 3;
            if (!string.IsNullOrWhiteSpace(signInPath) && File.Exists(signInPath))
            {
                await SeatCard.ImportSignInAsync(signInPath);
            }
        }

        private void ChildWorkflowViewModel_PropertyChanged(object sender, PropertyChangedEventArgs e)
        {
            if (ReferenceEquals(sender, Manual) &&
                e.PropertyName != nameof(ManualViewModel.CoursePath) &&
                e.PropertyName != nameof(ManualViewModel.CourseCount) &&
                e.PropertyName != nameof(ManualViewModel.LastOutputFile))
            {
                return;
            }
            if (ReferenceEquals(sender, SeatCard) && e.PropertyName != nameof(SeatCardViewModel.LastOutputFile))
            {
                return;
            }
            RefreshWorkflowState();
        }

        private void RefreshWorkflowState()
        {
            if (Workflow == null || Manual == null || SeatCard == null) return;
            Workflow.PersonnelFilePath = PersonnelFilePath;
            Workflow.PersonnelCount = ImportedRowCount;
            Workflow.CourseFilePath = Manual.CoursePath;
            Workflow.CourseCount = Manual.CourseCount;
            Workflow.Campus = _selectedCampus;
            Workflow.SignInOutputPath = LastOutputFile;
            Workflow.ManualOutputPath = Manual.LastOutputFile;
            Workflow.SeatCardOutputPath = SeatCard.LastOutputFile;

            OnPropertyChanged(nameof(PersonnelPreparationStatus));
            OnPropertyChanged(nameof(CoursePreparationStatus));
            OnPropertyChanged(nameof(CampusPreparationStatus));
            OnPropertyChanged(nameof(SignInWorkflowStatus));
            OnPropertyChanged(nameof(ManualWorkflowStatus));
            OnPropertyChanged(nameof(SeatCardWorkflowStatus));
            (ContinueToSignInCommand as RelayCommand)?.RaiseCanExecuteChanged();
            (ContinueToManualCommand as RelayCommand)?.RaiseCanExecuteChanged();
            (ContinueToSeatCardCommand as RelayCommand)?.RaiseCanExecuteChanged();
        }

        private void LoadTemplate()
        {
            try
            {
                _template = new JsonTemplateConfigReader().Read(ConfigPath);
                _personnelMapping = new PersonnelMappingConfigReader().Read(Path.Combine(TemplateRootPath, "personnel-mapping.json"));
                Fields.Clear();
                foreach (var existingTable in Tables)
                {
                    existingTable.Data.ColumnChanged -= PersonnelTableColumnChanged;
                }
                Tables.Clear();
                foreach (var field in _template.Fields ?? new List<FieldDefinition>())
                {
                    Fields.Add(new FieldInputViewModel(field));
                }
                foreach (var table in _template.Tables ?? new List<TableDefinition>())
                {
                    var tableViewModel = new TableInputViewModel(table);
                    tableViewModel.Data.ColumnChanged += PersonnelTableColumnChanged;
                    Tables.Add(tableViewModel);
                }
                ClearAllocationPreview();
                OnPropertyChanged(nameof(DebugTable));
                OnPropertyChanged(nameof(TemplateVersion));
            }
            catch (Exception ex)
            {
                _template = null;
                AppLogger.Error("SignInTemplate", ex);
                StatusText = "读取内置模板失败：" + FriendlyErrorFormatter.Format(ex);
            }
            RaiseCommandStates();
        }

        private async void BrowsePersonnel()
        {
            string selectedPath;
            using (var dialog = new OpenFileDialog())
            {
                dialog.Filter = "Excel 人员名单 (*.xls;*.xlsx)|*.xls;*.xlsx|所有文件 (*.*)|*.*";
                dialog.Title = "选择参训人员名单";
                if (dialog.ShowDialog() != DialogResult.OK) return;
                selectedPath = dialog.FileName;
            }

            IsImportingPersonnel = true;
            StatusText = "正在读取人员名单，请稍候...";
            try
            {
                var import = await RunOnStaThreadAsync(() => ReadPersonnelRows(selectedPath));
                var rows = import.Rows;
                if (Tables.Count == 0)
                {
                    throw new InvalidOperationException("签到表配置中没有明细表。");
                }

                var table = Tables[0].Data;
                table.Rows.Clear();
                foreach (var values in rows)
                {
                    var row = table.NewRow();
                    foreach (DataColumn column in table.Columns)
                    {
                        row[column.ColumnName] = values[column.ColumnName] ?? string.Empty;
                    }
                    table.Rows.Add(row);
                }

                _derivedTrainingTitle = DeriveTrainingTitle(selectedPath);
                if (string.IsNullOrWhiteSpace(RoomPlanName)) RoomPlanName = _derivedTrainingTitle;
                OnPropertyChanged(nameof(EffectiveTrainingTitle));
                SyncTrainingTitleField();
                PersonnelFilePath = selectedPath;
                SetIgnoredPositionNotice(import.IgnoredPositionCount, import.IgnoredPositionExamples);
                OnPropertyChanged(nameof(ImportedRowCount));
                RefreshWorkflowState();
                StatusText = BuildPersonnelImportSummary(rows, import.IgnoredPositionCount);
                RaiseCommandStates();
            }
            catch (Exception ex)
            {
                AppLogger.Error("PersonnelImport", ex);
                StatusText = "人员名单导入失败：" + FriendlyErrorFormatter.Format(ex);
            }
            finally
            {
                IsImportingPersonnel = false;
            }
        }

        private void ClearPersonnel()
        {
            PersonnelFilePath = null;
            _derivedTrainingTitle = null;
            OnPropertyChanged(nameof(EffectiveTrainingTitle));
            SyncTrainingTitleField();
            if (Tables.Count > 0)
            {
                Tables[0].Data.Rows.Clear();
            }
            OnPropertyChanged(nameof(ImportedRowCount));
            RefreshWorkflowState();
            SetIgnoredPositionNotice(0, string.Empty);
            ClearAllocationPreview();
            StatusText = "已清除人员名单。";
        }

        private void PersonnelTableColumnChanged(object sender, DataColumnChangeEventArgs e)
        {
            if (e?.Column == null)
            {
                return;
            }

            if (e.Column.ColumnName == "Name" ||
                e.Column.ColumnName == "Gender" ||
                e.Column.ColumnName == "RoomPreference")
            {
                ClearAllocationPreview();
            }
        }

        private async void Generate()
        {
            if (IsGenerating)
            {
                return;
            }

            if (HasIgnoredPositionNotice && !IgnoredPositionsConfirmed)
            {
                StatusText = "名单中的具体职务不会写入签到表，请先勾选“已确认仅保留单位”。";
                return;
            }

            if (AppServices.GenerationGate.IsCoolingDown("SignIn"))
            {
                StatusText = AppServices.GenerationGate.GetWaitMessage("SignIn");
                return;
            }

            var started = DateTime.Now;
            _generationCancellation = new CancellationTokenSource();
            GenerationProgressValue = 0;
            GenerationProgressText = "正在准备签到表生成";
            CanCancelGeneration = true;
            IsGenerating = true;
            try
            {
                SyncTrainingTitleField();
                SyncTrainingDateField();
                var validation = new TemplateValidator().Validate(_template, TemplateRootPath);
                if (!validation.IsValid)
                {
                    StatusText = validation.ToString();
                    return;
                }

                AssignRooms();

                var request = new TemplateGenerationRequest
                {
                    Template = _template,
                    TemplateRootPath = TemplateRootPath,
                    OutputDirectory = _appPaths.OutputDirectory,
                    OutputFileName = GetOutputFileBaseName(),
                    ExportPdf = ExportPdf,
                    SignInDays = UseDailySignIn
                        ? SignInDays.Where(day => day.GetPeriods().Any()).Select(day => new SignInDay
                        {
                            Date = day.Date, Morning = day.Morning, Afternoon = day.Afternoon, Evening = day.Evening
                        }).ToList()
                        : null,
                    OutputConflictPolicy = AppServices.Settings.OutputConflictPolicy,
                    CancellationToken = _generationCancellation.Token,
                    Progress = ReportGenerationProgress
                };

                foreach (var field in Fields)
                {
                    request.FieldValues[field.Name] = field.Value;
                }
                foreach (var table in Tables)
                {
                    request.TableValues[table.Name] = ToRows(table.Data);
                }

                TimeSpan remaining;
                if (!AppServices.GenerationGate.TryStart("SignIn", out remaining))
                {
                    StatusText = AppServices.GenerationGate.GetWaitMessage("SignIn");
                    return;
                }
                StatusText = "正在生成签到表，请稍候...";
                var result = await RunOnStaThreadAsync(() => _generationService.Generate(request));
                _historyService.Add(new TaskHistory
                {
                    Id = Guid.NewGuid().ToString("N"),
                    TemplateId = _template.TemplateId,
                    TaskType = "签到表",
                    InputFile = PersonnelFilePath,
                    StartTime = started,
                    EndTime = DateTime.Now,
                    Status = result.Success ? "Success" : (result.Cancelled ? "Cancelled" : "Failed"),
                    OutputFile = result.OutputFile,
                    PdfFile = result.PdfFile,
                    ErrorMessage = result.ErrorMessage
                });
                LoadHistory();
                LastOutputFile = result.OutputFile;
                StatusText = result.Success
                    ? "生成完成，文件已保存到自动化生成成品文件夹。"
                    : (result.Cancelled ? result.ErrorMessage : "生成失败：" + FriendlyErrorFormatter.Format(result.ErrorMessage));
                if (!result.Success && !result.Cancelled) AppLogger.Error("SignIn", result.ErrorMessage);
            }
            catch (Exception ex)
            {
                AppLogger.Error("SignIn", ex);
                StatusText = "生成失败：" + FriendlyErrorFormatter.Format(ex);
            }
            finally
            {
                CanCancelGeneration = false;
                IsGenerating = false;
                _generationCancellation?.Dispose();
                _generationCancellation = null;
            }
        }

        private void AutoAssignRooms()
        {
            try
            {
                var count = AssignRooms();
                StatusText = "已自动分配 " + count + " 名学员房间。";
            }
            catch (Exception ex)
            {
                AppLogger.Error("RoomAllocation", ex);
                StatusText = "自动分房失败：" + FriendlyErrorFormatter.Format(ex);
            }
        }

        private bool CanAssignRooms()
        {
            return ImportedRowCount > 0 && BuildingRooms.Any(room => room.IsSelected);
        }

        private bool CanSetAllRoomPreferences()
        {
            return ImportedRowCount > 0;
        }

        private void SetAllRoomPreferences(string preference)
        {
            if (Tables.Count == 0 || !Tables[0].Data.Columns.Contains("RoomPreference"))
            {
                return;
            }

            var changed = 0;
            foreach (DataRow row in Tables[0].Data.Rows)
            {
                if (string.IsNullOrWhiteSpace(Convert.ToString(row["Name"])))
                {
                    continue;
                }

                row["RoomPreference"] = preference;
                changed++;
            }

            StatusText = "已将 " + changed + " 名人员的住宿方式全部设为" + preference + "，仍可在人员预览中逐人调整。";
        }

        private int AssignRooms()
        {
            if (Tables.Count == 0)
            {
                throw new InvalidOperationException("请先导入人员名单。");
            }

            var table = Tables[0].Data;
            if (!table.Columns.Contains("RoomNo"))
            {
                throw new InvalidOperationException("签到表明细中缺少 RoomNo 房号列。");
            }
            if (!table.Columns.Contains("Gender"))
            {
                throw new InvalidOperationException("签到表明细中缺少 Gender 性别列，无法校验男女不同宿。");
            }

            if (!table.Columns.Contains("RoomPreference"))
            {
                throw new InvalidOperationException("人员名单中缺少住宿方式列。");
            }

            var studentRows = table.Rows.Cast<DataRow>()
                .Where(row => !string.IsNullOrWhiteSpace(Convert.ToString(row["Name"])))
                .Select((row, index) => new { Row = row, Key = index.ToString(CultureInfo.InvariantCulture) })
                .ToList();
            foreach (var item in studentRows)
            {
                item.Row["RoomNo"] = string.Empty;
            }
            ClearAllocationPreview();

            var students = studentRows
                .Where(item => !ManualPerson.IsStaffStudentNumber(Convert.ToString(item.Row["StudentNo"])))
                .Select(item => new RoomAllocationStudent
            {
                Key = item.Key,
                Name = Convert.ToString(item.Row["Name"]),
                Gender = Convert.ToString(item.Row["Gender"]),
                RoomPreference = Convert.ToString(item.Row["RoomPreference"])
            });
            var rooms = BuildingRooms
                .Where(room => room.IsSelected)
                .Select(room => new RoomAllocationRoom
                {
                    RoomNumber = room.RoomNumber,
                    Campus = room.Campus,
                    BuildingName = room.BuildingName,
                    CampusPriority = GetRoomCampusPriority(room),
                    BuildingPriority = GetRoomBuildingPriority(room),
                    FloorNumber = GetAllocationFloor(room),
                    RoomIndex = GetAllocationRoomIndex(room),
                    Capacity = IsSingleRoom(room) ? 1 : Math.Min(Math.Max(room.Beds, 0), 2),
                    IsSingle = IsSingleRoom(room),
                    IsLocked = room.IsLocked
                });

            var result = _roomAllocationService.Allocate(students, rooms);
            var rowsByKey = studentRows.ToDictionary(item => item.Key, item => item.Row, StringComparer.Ordinal);
            foreach (var assignment in result.Assignments)
            {
                rowsByKey[assignment.StudentKey]["RoomNo"] = assignment.RoomNumber;
            }

            UpdateAllocationPreview(result);
            OnPropertyChanged(nameof(ImportedRowCount));
            return result.StudentCount;
        }

        private static int GetRoomCampusPriority(BuildingRoomViewModel room)
        {
            return room != null && room.Campus == "示例甲校区" ? 0 : 1;
        }

        private int GetRoomBuildingPriority(BuildingRoomViewModel room)
        {
            if (IsBuilding(room, "示例甲栋")) return _andaBuildingPriority;
            if (IsBuilding(room, "示例乙栋")) return _anshengBuildingPriority;
            if (IsBuilding(room, "A栋")) return _buildingAPriority;
            if (IsBuilding(room, "B栋")) return _buildingBPriority;
            if (IsBuilding(room, "C栋")) return _buildingCPriority;
            return int.MaxValue;
        }

        private static int GetAllocationFloor(BuildingRoomViewModel room)
        {
            var floor = room == null ? 99 : GetFloorSortKey(room.Floor);
            return floor == 99 ? 0 : floor;
        }

        private static int GetAllocationRoomIndex(BuildingRoomViewModel room)
        {
            if (room == null)
            {
                return int.MaxValue;
            }

            if (room.RoomIndex > 0)
            {
                return room.RoomIndex;
            }

            var digits = new string((room.RoomNumber ?? string.Empty).Where(char.IsDigit).ToArray());
            int index;
            return digits.Length >= 2 && int.TryParse(digits.Substring(digits.Length - 2), out index)
                ? index
                : int.MaxValue;
        }

        private void UpdateAllocationPreview(RoomAllocationResult result)
        {
            AllocationPreview.Clear();
            var roomGroups = result.Assignments
                .GroupBy(assignment => (assignment.Campus ?? string.Empty) + "|" +
                                       (assignment.BuildingName ?? string.Empty) + "|" +
                                       (assignment.RoomNumber ?? string.Empty),
                    StringComparer.OrdinalIgnoreCase)
                .ToDictionary(group => group.Key, group => group.ToList(), StringComparer.OrdinalIgnoreCase);

            foreach (var assignment in result.Assignments)
            {
                var roomKey = (assignment.Campus ?? string.Empty) + "|" +
                              (assignment.BuildingName ?? string.Empty) + "|" +
                              (assignment.RoomNumber ?? string.Empty);
                var roommates = roomGroups[roomKey]
                    .Where(item => item.StudentKey != assignment.StudentKey)
                    .Select(item => item.StudentName)
                    .ToList();
                AllocationPreview.Add(new RoomAllocationPreviewItemViewModel
                {
                    StudentName = assignment.StudentName,
                    Gender = assignment.Gender,
                    RoomPreference = assignment.RoomPreference == "Single" ? "单人间" : "双人间",
                    Campus = assignment.Campus,
                    BuildingName = assignment.BuildingName,
                    RoomNumber = assignment.RoomNumber,
                    Roommates = roommates.Count == 0 ? "单独入住" : string.Join("、", roommates)
                });
            }

            AllocationSummaryText = "已分配 " + result.StudentCount + " 人，使用 " + result.UsedRoomCount +
                                    " 间房，空余 " + result.EmptyBedCount + " 个床位，其中 " +
                                    result.SinglePersonInDoubleRoomCount + " 间双人房为单人入住。";
            HasAllocationPreview = AllocationPreview.Count > 0;
        }

        private void ClearAllocationPreview()
        {
            AllocationPreview.Clear();
            AllocationSummaryText = "尚未生成分房预览。";
            HasAllocationPreview = false;
        }

        private void UpdateRoomSelectionAvailability()
        {
            foreach (var room in BuildingRooms)
            {
                room.IsSelectable = IsRoomSelectableForMode(room);
                if (!room.IsSelectable)
                {
                    room.IsSelected = false;
                }
            }

            foreach (var floor in BuildingFloors)
            {
                floor.RefreshSelectionState();
            }

            RefreshBuildingCountsOnly();
        }

        private bool IsRoomSelectableForMode(BuildingRoomViewModel room)
        {
            return room != null && !room.IsLocked;
        }

        private static bool IsSingleRoom(BuildingRoomViewModel room)
        {
            if (room == null)
            {
                return false;
            }

            var roomType = (room.RoomType ?? string.Empty).Trim();
            return room.Beds == 1 ||
                   roomType.IndexOf("单人", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static bool EnsureCampusRooms(IList<BuildingRoom> rooms)
        {
            var changed = false;
            foreach (var room in rooms)
            {
                var campus = room.BuildingName != null &&
                             (room.BuildingName.IndexOf("示例甲栋", StringComparison.OrdinalIgnoreCase) >= 0 ||
                              room.BuildingName.IndexOf("示例乙栋", StringComparison.OrdinalIgnoreCase) >= 0)
                    ? "示例甲校区"
                    : "示例乙校区";
                if (room.Campus != campus)
                {
                    room.Campus = campus;
                    changed = true;
                }
            }

            var keys = new HashSet<string>(rooms.Select(room => (room.BuildingName ?? string.Empty) + "|" + (room.RoomNumber ?? string.Empty)), StringComparer.OrdinalIgnoreCase);
            var nextId = rooms.Count == 0 ? 1 : rooms.Max(room => room.Id) + 1;

            changed |= AddRoomRanges(rooms, keys, ref nextId, "宿舍A栋", "A", "双人", 2, new[]
            { new[] { 101, 104 } });

            changed |= AddRoomRanges(rooms, keys, ref nextId, "宿舍B栋", "B", "单人", 1, new[]
            { new[] { 101, 104 } });

            changed |= AddRoomRanges(rooms, keys, ref nextId, "宿舍C栋", "C", "双人", 2, new[]
            { new[] { 101, 104 } });

            return changed;
        }

        private static bool AddRoomRanges(
            IList<BuildingRoom> rooms,
            ISet<string> keys,
            ref int nextId,
            string buildingName,
            string prefix,
            string roomType,
            int beds,
            IEnumerable<int[]> ranges)
        {
            var changed = false;
            foreach (var range in ranges)
            {
                for (var number = range[0]; number <= range[1]; number++)
                {
                    var roomNumber = prefix + number.ToString(CultureInfo.InvariantCulture);
                    var key = buildingName + "|" + roomNumber;
                    if (!keys.Add(key))
                    {
                        continue;
                    }

                    var floorNumber = number / 100;
                    rooms.Add(new BuildingRoom
                    {
                        Id = nextId++,
                        Campus = "示例乙校区",
                        BuildingName = buildingName,
                        FormerName = string.Empty,
                        SourceFile = "系统内置房间清单",
                        RoomNumber = roomNumber,
                        Floor = ToChineseFloor(floorNumber),
                        RoomIndex = number % 100,
                        RoomType = roomType,
                        Beds = beds,
                        Notes = string.Empty
                    });
                    changed = true;
                }
            }
            return changed;
        }

        private static string ToChineseFloor(int floor)
        {
            var names = new[] { "", "一楼", "二楼", "三楼", "四楼", "五楼", "六楼", "七楼", "八楼", "九楼", "十楼", "十一楼", "十二楼", "十三楼", "十四楼", "十五楼", "十六楼" };
            return floor > 0 && floor < names.Length ? names[floor] : floor.ToString(CultureInfo.InvariantCulture) + "楼";
        }

        private void LoadBuildingRooms()
        {
            try
            {
                foreach (var room in BuildingRooms)
                {
                    room.PropertyChanged -= BuildingRoomPropertyChanged;
                }
                BuildingRooms.Clear();
                var roomModels = _buildingRoomRepository.GetAll().ToList();
                if (EnsureCampusRooms(roomModels))
                {
                    _buildingRoomRepository.SaveAll(roomModels);
                }
                foreach (var room in roomModels)
                {
                    AddBuildingRoomViewModel(new BuildingRoomViewModel(room));
                }
                UpdateRoomSelectionAvailability();
                RefreshBuildingCounts();
                StatusText = "已载入 " + BuildingRooms.Count + " 条楼栋信息。";
            }
            catch (Exception ex)
            {
                AppLogger.Error("BuildingRooms", ex);
                StatusText = "读取楼栋信息失败：" + FriendlyErrorFormatter.Format(ex);
            }
        }

        private void SaveBuildingRooms()
        {
            try
            {
                var nextId = 1;
                foreach (var room in BuildingRooms)
                {
                    if (room.Id <= 0)
                    {
                        room.Id = nextId;
                    }
                    nextId = Math.Max(nextId, room.Id + 1);
                }

                _buildingRoomRepository.SaveAll(BuildingRooms.Select(room => room.ToModel()));
                StatusText = "楼栋信息已保存，共 " + BuildingRooms.Count + " 条。";
            }
            catch (Exception ex)
            {
                AppLogger.Error("BuildingRooms", ex);
                StatusText = "保存楼栋信息失败：" + FriendlyErrorFormatter.Format(ex);
            }
        }

        private void AddBuildingRoom()
        {
            var nextId = BuildingRooms.Count == 0 ? 1 : BuildingRooms.Max(room => room.Id) + 1;
            var newRoom = new BuildingRoomViewModel(new BuildingRoom
            {
                Id = nextId,
                Campus = _selectedCampus,
                BuildingName = GetFullBuildingName(_selectedBuilding),
                FormerName = _selectedBuilding == "示例乙栋" ? "示例旧楼名乙" : (_selectedBuilding == "示例甲栋" ? "示例旧楼名甲" : string.Empty),
                SourceFile = "手工新增",
                RoomNumber = string.Empty,
                Floor = string.Empty,
                RoomIndex = 0,
                RoomType = string.Empty,
                Beds = 0,
                Notes = string.Empty
            });
            AddBuildingRoomViewModel(newRoom);
            newRoom.IsSelected = true;
            RefreshBuildingCounts();
            StatusText = "已新增一条楼栋信息，请编辑后保存。";
        }

        private void SelectAllVisibleBuildingRooms()
        {
            var rooms = BuildingRoomsView.Cast<BuildingRoomViewModel>()
                .Where(room => room.IsSelectable)
                .ToList();
            if (rooms.Count > 0 && !CanSelectCampus(rooms[0].Campus))
            {
                return;
            }
            foreach (var room in rooms)
            {
                room.IsSelected = true;
            }
            RefreshBuildingCountsOnly();
            StatusText = "已选择当前显示的 " + rooms.Count + " 间房，可住 " + rooms.Sum(room => room.Beds > 0 ? room.Beds : 0) + " 人。";
        }

        private void InvertVisibleBuildingSelection()
        {
            var rooms = BuildingRoomsView.Cast<BuildingRoomViewModel>()
                .Where(room => room.IsSelectable)
                .ToList();
            if (rooms.Any(room => !room.IsSelected) && rooms.Count > 0 && !CanSelectCampus(rooms[0].Campus))
            {
                return;
            }
            foreach (var room in rooms)
            {
                room.IsSelected = !room.IsSelected;
            }
            RefreshBuildingCountsOnly();
            StatusText = "已反选当前显示的 " + rooms.Count + " 间房。";
        }

        private void ClearBuildingSelection()
        {
            var rooms = BuildingRoomsView.Cast<BuildingRoomViewModel>().ToList();
            foreach (var room in rooms)
            {
                room.IsSelected = false;
            }
            RefreshBuildingCountsOnly();
            StatusText = "已取消当前显示的 " + rooms.Count + " 间房。";
        }

        private void RemoveSelectedBuildingRooms()
        {
            var selected = BuildingRooms.Where(room => room.IsSelected).ToList();
            foreach (var room in selected)
            {
                room.PropertyChanged -= BuildingRoomPropertyChanged;
                BuildingRooms.Remove(room);
            }
            RefreshBuildingCounts();
            StatusText = selected.Count == 0 ? "尚未勾选需要剔除的楼栋信息。" : "已从当前列表剔除 " + selected.Count + " 条，点击保存更改后写入数据文件。";
        }

        private void AddBuildingRoomViewModel(BuildingRoomViewModel room)
        {
            room.IsSelectable = IsRoomSelectableForMode(room);
            room.PropertyChanged += BuildingRoomPropertyChanged;
            BuildingRooms.Add(room);
        }

        private void BuildingRoomPropertyChanged(object sender, PropertyChangedEventArgs e)
        {
            var room = sender as BuildingRoomViewModel;
            if (room != null &&
                e.PropertyName == nameof(BuildingRoomViewModel.IsSelected) &&
                room.IsSelected &&
                !_isEnforcingSingleCampusSelection &&
                HasSelectedRoomInAnotherCampus(room.Campus, room))
            {
                try
                {
                    _isEnforcingSingleCampusSelection = true;
                    room.IsSelected = false;
                }
                finally
                {
                    _isEnforcingSingleCampusSelection = false;
                }

                StatusText = "一次只能选择一个校区。请先取消另一校区的已选房间。";
                return;
            }

            if (room != null &&
                (e.PropertyName == nameof(BuildingRoomViewModel.RoomType) ||
                 e.PropertyName == nameof(BuildingRoomViewModel.Beds) ||
                 e.PropertyName == nameof(BuildingRoomViewModel.IsLocked)))
            {
                room.IsSelectable = IsRoomSelectableForMode(room);
                if (!room.IsSelectable)
                {
                    room.IsSelected = false;
                }
            }

            if (e.PropertyName == nameof(BuildingRoomViewModel.IsSelected))
            {
                ClearAllocationPreview();
                OnPropertyChanged(nameof(SelectedBuildingRoomCount));
                OnPropertyChanged(nameof(ExampleBuildingASelectedRoomCount));
                OnPropertyChanged(nameof(ExampleBuildingBSelectedRoomCount));
                OnPropertyChanged(nameof(BuildingASelectedRoomCount));
                OnPropertyChanged(nameof(BuildingBSelectedRoomCount));
                OnPropertyChanged(nameof(BuildingCSelectedRoomCount));
                RaiseCommandStates();
            }
            else if (e.PropertyName == nameof(BuildingRoomViewModel.RoomNumber) ||
                     e.PropertyName == nameof(BuildingRoomViewModel.Campus) ||
                     e.PropertyName == nameof(BuildingRoomViewModel.BuildingName) ||
                     e.PropertyName == nameof(BuildingRoomViewModel.Floor) ||
                     e.PropertyName == nameof(BuildingRoomViewModel.RoomIndex) ||
                     e.PropertyName == nameof(BuildingRoomViewModel.RoomType) ||
                     e.PropertyName == nameof(BuildingRoomViewModel.Beds) ||
                     e.PropertyName == nameof(BuildingRoomViewModel.IsLocked))
            {
                ClearAllocationPreview();
            }
        }

        private void SaveRoomPlan()
        {
            try
            {
                var name = string.IsNullOrWhiteSpace(RoomPlanName) ? GetEffectiveTrainingTitle() : RoomPlanName.Trim();
                if (string.IsNullOrWhiteSpace(name))
                {
                    StatusText = "请先填写班名或选房方案名称。";
                    return;
                }

                var selectedRooms = BuildingRooms.Where(room => room.IsSelected).ToList();
                if (selectedRooms.Count == 0)
                {
                    StatusText = "请先选择需要保存的房间。";
                    return;
                }

                var plan = new RoomSelectionPlan
                {
                    Name = name,
                    Campus = selectedRooms.Select(room => room.Campus).FirstOrDefault(),
                    SelectedRoomKeys = selectedRooms.Select(RoomKey).ToList(),
                    LockedRoomKeys = BuildingRooms.Where(room => room.IsLocked).Select(RoomKey).ToList(),
                    BuildingPriorities = new List<BuildingPrioritySetting>
                    {
                        new BuildingPrioritySetting { BuildingName = "示例甲栋", Priority = _andaBuildingPriority },
                        new BuildingPrioritySetting { BuildingName = "示例乙栋", Priority = _anshengBuildingPriority },
                        new BuildingPrioritySetting { BuildingName = "宿舍A栋", Priority = _buildingAPriority },
                        new BuildingPrioritySetting { BuildingName = "宿舍B栋", Priority = _buildingBPriority },
                        new BuildingPrioritySetting { BuildingName = "宿舍C栋", Priority = _buildingCPriority }
                    }
                };
                _roomPlanRepository.Save(plan);
                LoadRoomPlans();
                SelectedRoomPlan = RoomPlans.FirstOrDefault(item => string.Equals(item.Name, name, StringComparison.OrdinalIgnoreCase));
                RoomPlanName = name;
                StatusText = "已保存选房方案“" + name + "”：" + selectedRooms.Count + " 间房。";
                AppLogger.Info("RoomPlan", "保存选房方案：" + name);
            }
            catch (Exception ex)
            {
                AppLogger.Error("RoomPlan", ex);
                StatusText = "保存选房方案失败：" + FriendlyErrorFormatter.Format(ex);
            }
        }

        private void RestoreRoomPlan()
        {
            var plan = SelectedRoomPlan;
            if (plan == null) return;
            try
            {
                var selectedKeys = new HashSet<string>(plan.SelectedRoomKeys ?? new List<string>(), StringComparer.OrdinalIgnoreCase);
                var lockedKeys = new HashSet<string>(plan.LockedRoomKeys ?? new List<string>(), StringComparer.OrdinalIgnoreCase);
                foreach (var room in BuildingRooms) room.IsSelected = false;
                foreach (var room in BuildingRooms)
                {
                    room.IsLocked = lockedKeys.Contains(RoomKey(room));
                    room.IsSelectable = IsRoomSelectableForMode(room);
                }
                foreach (var room in BuildingRooms.Where(room => selectedKeys.Contains(RoomKey(room)) && room.IsSelectable))
                {
                    room.IsSelected = true;
                }

                ApplyRoomPlanPriorities(plan.BuildingPriorities);
                _buildingRoomRepository.SaveAll(BuildingRooms.Select(room => room.ToModel()));
                if (!string.IsNullOrWhiteSpace(plan.Campus))
                {
                    _selectedCampus = plan.Campus;
                    var firstSelectedRoom = BuildingRooms.FirstOrDefault(room => selectedKeys.Contains(RoomKey(room)));
                    _selectedBuilding = firstSelectedRoom == null
                        ? (_selectedCampus == "示例乙校区" ? "A栋" : "示例甲栋")
                        : GetShortBuildingName(firstSelectedRoom.BuildingName);
                    _buildingSearchText = string.Empty;
                    OnPropertyChanged(nameof(IsCampusACampusSelected));
                    OnPropertyChanged(nameof(IsCampusBCampusSelected));
                    OnPropertyChanged(nameof(SelectedCampusName));
                    OnPropertyChanged(nameof(IsExampleBuildingABuildingSelected));
                    OnPropertyChanged(nameof(IsExampleBuildingBBuildingSelected));
                    OnPropertyChanged(nameof(IsBuildingASelected));
                    OnPropertyChanged(nameof(IsBuildingBSelected));
                    OnPropertyChanged(nameof(IsBuildingCSelected));
                    OnPropertyChanged(nameof(SelectedBuildingName));
                    OnPropertyChanged(nameof(BuildingSearchText));
                }
                BuildingRoomsView.Refresh();
                RebuildBuildingFloors();
                RefreshBuildingCountsOnly();
                RoomPlanName = plan.Name;
                var missingCount = selectedKeys.Count - BuildingRooms.Count(room => selectedKeys.Contains(RoomKey(room)));
                StatusText = "已恢复选房方案“" + plan.Name + "”：选中 " + SelectedBuildingRoomCount + " 间房" +
                             (missingCount > 0 ? "，另有 " + missingCount + " 间已不存在" : string.Empty) + "。";
                AppLogger.Info("RoomPlan", "恢复选房方案：" + plan.Name);
            }
            catch (Exception ex)
            {
                AppLogger.Error("RoomPlan", ex);
                StatusText = "恢复选房方案失败：" + FriendlyErrorFormatter.Format(ex);
            }
        }

        private void DeleteRoomPlan()
        {
            var plan = SelectedRoomPlan;
            if (plan == null) return;
            var answer = System.Windows.MessageBox.Show("确定删除选房方案“" + plan.Name + "”吗？", "删除选房方案",
                MessageBoxButton.YesNo, MessageBoxImage.Warning);
            if (answer != MessageBoxResult.Yes) return;
            try
            {
                _roomPlanRepository.Delete(plan.Name);
                LoadRoomPlans();
                StatusText = "已删除选房方案“" + plan.Name + "”。";
            }
            catch (Exception ex)
            {
                AppLogger.Error("RoomPlan", ex);
                StatusText = "删除选房方案失败：" + FriendlyErrorFormatter.Format(ex);
            }
        }

        private void LoadRoomPlans()
        {
            var selectedName = SelectedRoomPlan?.Name;
            RoomPlans.Clear();
            foreach (var plan in _roomPlanRepository.GetAll()) RoomPlans.Add(plan);
            SelectedRoomPlan = RoomPlans.FirstOrDefault(plan => string.Equals(plan.Name, selectedName, StringComparison.OrdinalIgnoreCase));
        }

        private void ExportRoomBackup()
        {
            using (var dialog = new SaveFileDialog
            {
                Title = "导出房间数据备份",
                Filter = "CSV 房间备份|*.csv",
                FileName = "building_rooms-" + DateTime.Now.ToString("yyyyMMdd-HHmmss") + ".csv"
            })
            {
                if (dialog.ShowDialog() != DialogResult.OK) return;
                try
                {
                    _roomBackupService.Export(dialog.FileName);
                    StatusText = "房间数据备份已导出：" + dialog.FileName;
                }
                catch (Exception ex)
                {
                    AppLogger.Error("RoomBackup", ex);
                    StatusText = "导出房间备份失败：" + FriendlyErrorFormatter.Format(ex);
                }
            }
        }

        private void ImportRoomBackup()
        {
            using (var dialog = new OpenFileDialog
            {
                Title = "选择房间数据备份",
                Filter = "CSV 房间备份|*.csv|所有文件|*.*"
            })
            {
                if (dialog.ShowDialog() != DialogResult.OK) return;
                var answer = System.Windows.MessageBox.Show(
                    "恢复后将替换当前房间数据。程序会先自动备份当前数据，是否继续？",
                    "恢复房间数据", MessageBoxButton.YesNo, MessageBoxImage.Warning);
                if (answer != MessageBoxResult.Yes) return;
                try
                {
                    var automaticBackup = _roomBackupService.Restore(dialog.FileName);
                    LoadBuildingRooms();
                    StatusText = "房间数据已恢复；原数据已自动备份到：" + automaticBackup;
                    AppLogger.Info("RoomBackup", "恢复房间数据：" + dialog.FileName);
                }
                catch (Exception ex)
                {
                    AppLogger.Error("RoomBackup", ex);
                    StatusText = "恢复房间备份失败：" + FriendlyErrorFormatter.Format(ex);
                }
            }
        }

        private void ApplyRoomPlanPriorities(IEnumerable<BuildingPrioritySetting> priorities)
        {
            foreach (var item in priorities ?? Enumerable.Empty<BuildingPrioritySetting>())
            {
                if (item == null) continue;
                if (IsBuildingName(item.BuildingName, "示例甲栋")) _andaBuildingPriority = item.Priority;
                else if (IsBuildingName(item.BuildingName, "示例乙栋")) _anshengBuildingPriority = item.Priority;
                else if (IsBuildingName(item.BuildingName, "A栋")) _buildingAPriority = item.Priority;
                else if (IsBuildingName(item.BuildingName, "B栋")) _buildingBPriority = item.Priority;
                else if (IsBuildingName(item.BuildingName, "C栋")) _buildingCPriority = item.Priority;
            }
            OnPropertyChanged(nameof(ExampleBuildingABuildingPriority));
            OnPropertyChanged(nameof(ExampleBuildingBBuildingPriority));
            OnPropertyChanged(nameof(BuildingAPriority));
            OnPropertyChanged(nameof(BuildingBPriority));
            OnPropertyChanged(nameof(BuildingCPriority));
        }

        private static bool IsBuildingName(string fullName, string shortName)
        {
            return !string.IsNullOrWhiteSpace(fullName) && fullName.IndexOf(shortName, StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static string RoomKey(BuildingRoomViewModel room)
        {
            return (room.Campus ?? string.Empty).Trim() + "|" + (room.BuildingName ?? string.Empty).Trim() + "|" + (room.RoomNumber ?? string.Empty).Trim();
        }

        public void ToggleFloorSelection(BuildingFloorViewModel floor)
        {
            if (floor == null)
            {
                return;
            }

            var selectableRooms = floor.Rooms.Where(room => room.IsSelectable).ToList();
            if (selectableRooms.Count == 0)
            {
                StatusText = floor.Name + "没有符合当前住宿方式的房间。";
                return;
            }
            var select = !selectableRooms.All(room => room.IsSelected);
            if (select && !CanSelectCampus(selectableRooms[0].Campus))
            {
                return;
            }
            foreach (var room in selectableRooms)
            {
                room.IsSelected = select;
            }

            RefreshBuildingCountsOnly();
            floor.RefreshSelectionState();
            StatusText = (select ? "已选择" : "已取消") + floor.Name + "：" + floor.SelectedRoomCount + " 间，可住 " + floor.SelectedCapacity + " 人。";
        }

        public void ApplyRoomTileSelection(BuildingRoomViewModel room, bool selected)
        {
            if (room == null || !room.IsSelectable || room.IsSelected == selected)
            {
                return;
            }
            if (selected && !CanSelectCampus(room.Campus))
            {
                return;
            }

            room.IsSelected = selected;
            RefreshBuildingCountsOnly();
        }

        public void ApplyRoomTileRangeSelection(BuildingRoomViewModel startRoom, BuildingRoomViewModel endRoom, bool selected)
        {
            if (endRoom == null)
            {
                return;
            }

            var visibleRooms = BuildingFloors.SelectMany(floor => floor.Rooms).ToList();
            var startIndex = startRoom == null ? -1 : visibleRooms.IndexOf(startRoom);
            var endIndex = visibleRooms.IndexOf(endRoom);
            if (startIndex < 0 || endIndex < 0)
            {
                ApplyRoomTileSelection(endRoom, selected);
                return;
            }

            var firstIndex = Math.Min(startIndex, endIndex);
            var lastIndex = Math.Max(startIndex, endIndex);
            if (selected && !CanSelectCampus(endRoom.Campus))
            {
                return;
            }
            for (var index = firstIndex; index <= lastIndex; index++)
            {
                if (visibleRooms[index].IsSelectable)
                {
                    visibleRooms[index].IsSelected = selected;
                }
            }

            RefreshBuildingCountsOnly();
        }

        private bool CanSelectCampus(string campus)
        {
            if (!HasSelectedRoomInAnotherCampus(campus, null))
            {
                return true;
            }

            StatusText = "一次只能选择一个校区。请先取消另一校区的已选房间。";
            return false;
        }

        private bool HasSelectedRoomInAnotherCampus(string campus, BuildingRoomViewModel ignoredRoom)
        {
            var normalizedCampus = (campus ?? string.Empty).Trim();
            return BuildingRooms.Any(room =>
                !ReferenceEquals(room, ignoredRoom) &&
                room.IsSelected &&
                !string.Equals((room.Campus ?? string.Empty).Trim(), normalizedCampus, StringComparison.OrdinalIgnoreCase));
        }

        private void RebuildBuildingFloors()
        {
            BuildingFloors.Clear();
            var floors = BuildingRoomsView.Cast<BuildingRoomViewModel>()
                .GroupBy(room => string.IsNullOrWhiteSpace(room.Floor) ? "未分楼层" : room.Floor)
                .OrderBy(group => GetFloorSortKey(group.Key));

            foreach (var floor in floors)
            {
                var rooms = new ObservableCollection<BuildingRoomViewModel>(
                    floor.OrderBy(room => room.RoomNumber, StringComparer.OrdinalIgnoreCase));
                BuildingFloors.Add(new BuildingFloorViewModel(floor.Key, rooms));
            }
        }

        private void RefreshBuildingCountsOnly()
        {
            OnPropertyChanged(nameof(BuildingRoomCount));
            OnPropertyChanged(nameof(VisibleBuildingRoomCount));
            OnPropertyChanged(nameof(SelectedBuildingRoomCount));
            OnPropertyChanged(nameof(LockedBuildingRoomCount));
            OnPropertyChanged(nameof(ExampleBuildingABuildingRoomCount));
            OnPropertyChanged(nameof(ExampleBuildingBBuildingRoomCount));
            OnPropertyChanged(nameof(ExampleBuildingASelectedRoomCount));
            OnPropertyChanged(nameof(ExampleBuildingBSelectedRoomCount));
            OnPropertyChanged(nameof(BuildingARoomCount));
            OnPropertyChanged(nameof(BuildingBRoomCount));
            OnPropertyChanged(nameof(BuildingCRoomCount));
            OnPropertyChanged(nameof(BuildingASelectedRoomCount));
            OnPropertyChanged(nameof(BuildingBSelectedRoomCount));
            OnPropertyChanged(nameof(BuildingCSelectedRoomCount));
            OnPropertyChanged(nameof(CampusACampusRoomCount));
            OnPropertyChanged(nameof(CampusBCampusRoomCount));
            RaiseCommandStates();
        }

        private static int GetFloorSortKey(string floor)
        {
            var names = new[] { "一楼", "二楼", "三楼", "四楼", "五楼", "六楼", "七楼", "八楼", "九楼", "十楼", "十一楼", "十二楼", "十三楼", "十四楼", "十五楼", "十六楼" };
            var index = Array.IndexOf(names, floor);
            if (index >= 0) return index + 1;
            return 99;
        }
        private bool FilterBuildingRoom(object item)
        {
            var room = item as BuildingRoomViewModel;
            if (room == null || room.Campus != _selectedCampus || !IsBuilding(room, _selectedBuilding))
            {
                return false;
            }

            if (string.IsNullOrWhiteSpace(BuildingSearchText))
            {
                return true;
            }

            var keyword = BuildingSearchText.Trim();
            return Contains(room.RoomNumber, keyword) ||
                   Contains(room.BuildingName, keyword) ||
                   Contains(room.FormerName, keyword) ||
                   Contains(room.Floor, keyword) ||
                   Contains(room.RoomType, keyword) ||
                   Contains(room.SourceFile, keyword);
        }

        private void RefreshBuildingCounts()
        {
            BuildingRoomsView.Refresh();
            RebuildBuildingFloors();
            OnPropertyChanged(nameof(BuildingRoomCount));
            OnPropertyChanged(nameof(VisibleBuildingRoomCount));
            OnPropertyChanged(nameof(SelectedBuildingRoomCount));
            OnPropertyChanged(nameof(LockedBuildingRoomCount));
            OnPropertyChanged(nameof(ExampleBuildingABuildingRoomCount));
            OnPropertyChanged(nameof(ExampleBuildingBBuildingRoomCount));
            OnPropertyChanged(nameof(ExampleBuildingASelectedRoomCount));
            OnPropertyChanged(nameof(ExampleBuildingBSelectedRoomCount));
            OnPropertyChanged(nameof(BuildingARoomCount));
            OnPropertyChanged(nameof(BuildingBRoomCount));
            OnPropertyChanged(nameof(BuildingCRoomCount));
            OnPropertyChanged(nameof(BuildingASelectedRoomCount));
            OnPropertyChanged(nameof(BuildingBSelectedRoomCount));
            OnPropertyChanged(nameof(BuildingCSelectedRoomCount));
            OnPropertyChanged(nameof(CampusACampusRoomCount));
            OnPropertyChanged(nameof(CampusBCampusRoomCount));
        }

        private void SelectBuilding(string buildingName)
        {
            if (_selectedBuilding == buildingName)
            {
                return;
            }

            _selectedBuilding = buildingName;
            BuildingSearchText = string.Empty;
            BuildingRoomsView.Refresh();
            RebuildBuildingFloors();
            OnPropertyChanged(nameof(IsExampleBuildingABuildingSelected));
            OnPropertyChanged(nameof(IsExampleBuildingBBuildingSelected));
            OnPropertyChanged(nameof(IsBuildingASelected));
            OnPropertyChanged(nameof(IsBuildingBSelected));
            OnPropertyChanged(nameof(IsBuildingCSelected));
            OnPropertyChanged(nameof(SelectedBuildingName));
            OnPropertyChanged(nameof(VisibleBuildingRoomCount));
            StatusText = "已切换到" + buildingName + "，当前显示 " + VisibleBuildingRoomCount + " 个房间。";
        }

        private static bool IsBuilding(BuildingRoomViewModel room, string buildingName)
        {
            return room != null && !string.IsNullOrWhiteSpace(room.BuildingName) &&
                   room.BuildingName.IndexOf(buildingName, StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private void SelectCampus(string campusName)
        {
            if (_selectedCampus == campusName)
            {
                return;
            }

            _selectedCampus = campusName;
            _selectedBuilding = campusName == "示例乙校区" ? "A栋" : "示例甲栋";
            foreach (var room in BuildingRooms.Where(room => room.IsSelected &&
                !string.Equals(room.Campus, campusName, StringComparison.OrdinalIgnoreCase)).ToList())
            {
                room.IsSelected = false;
            }
            ClearAllocationPreview();
            Manual.UseWorkflowCampus(campusName);
            BuildingSearchText = string.Empty;
            BuildingRoomsView.Refresh();
            RebuildBuildingFloors();
            OnPropertyChanged(nameof(IsCampusACampusSelected));
            OnPropertyChanged(nameof(IsCampusBCampusSelected));
            OnPropertyChanged(nameof(SelectedCampusName));
            OnPropertyChanged(nameof(CampusPreparationStatus));
            OnPropertyChanged(nameof(IsExampleBuildingABuildingSelected));
            OnPropertyChanged(nameof(IsExampleBuildingBBuildingSelected));
            OnPropertyChanged(nameof(IsBuildingASelected));
            OnPropertyChanged(nameof(IsBuildingBSelected));
            OnPropertyChanged(nameof(IsBuildingCSelected));
            OnPropertyChanged(nameof(SelectedBuildingName));
            OnPropertyChanged(nameof(VisibleBuildingRoomCount));
            StatusText = "已切换到" + campusName + "，当前显示" + SelectedBuildingName + "。";
            RefreshWorkflowState();
        }

        private static string GetFullBuildingName(string buildingName)
        {
            if (buildingName == "A栋" || buildingName == "B栋" || buildingName == "C栋") return "宿舍" + buildingName;
            if (buildingName == "示例乙栋") return "示例乙栋";
            return "示例甲栋";
        }

        private static string GetShortBuildingName(string buildingName)
        {
            if (string.IsNullOrWhiteSpace(buildingName)) return "示例甲栋";
            if (buildingName.IndexOf("示例乙栋", StringComparison.OrdinalIgnoreCase) >= 0) return "示例乙栋";
            if (buildingName.IndexOf("示例甲栋", StringComparison.OrdinalIgnoreCase) >= 0) return "示例甲栋";
            if (buildingName.IndexOf("B栋", StringComparison.OrdinalIgnoreCase) >= 0) return "B栋";
            if (buildingName.IndexOf("C栋", StringComparison.OrdinalIgnoreCase) >= 0) return "C栋";
            return "A栋";
        }

        private void SetCampusABuildingPriority(string buildingName, int priority)
        {
            SetBuildingPriority(buildingName, Math.Max(1, Math.Min(2, priority)), new[] { "示例甲栋", "示例乙栋" });
        }

        private void SetCampusBBuildingPriority(string buildingName, int priority)
        {
            SetBuildingPriority(buildingName, Math.Max(1, Math.Min(3, priority)), new[] { "A栋", "B栋", "C栋" });
        }

        private void SetBuildingPriority(string buildingName, int priority, string[] buildingNames)
        {
            var oldPriority = GetBuildingPriority(buildingName);
            if (oldPriority == priority)
            {
                return;
            }

            var swapBuilding = buildingNames.FirstOrDefault(name => GetBuildingPriority(name) == priority);
            if (!string.IsNullOrWhiteSpace(swapBuilding))
            {
                SetBuildingPriorityValue(swapBuilding, oldPriority);
            }
            SetBuildingPriorityValue(buildingName, priority);
            ClearAllocationPreview();
            StatusText = "已将" + GetFullBuildingName(buildingName) + "设为第 " + priority + " 顺位。";
        }

        private int GetBuildingPriority(string buildingName)
        {
            if (buildingName == "示例甲栋") return _andaBuildingPriority;
            if (buildingName == "示例乙栋") return _anshengBuildingPriority;
            if (buildingName == "A栋") return _buildingAPriority;
            if (buildingName == "B栋") return _buildingBPriority;
            if (buildingName == "C栋") return _buildingCPriority;
            return int.MaxValue;
        }

        private void SetBuildingPriorityValue(string buildingName, int priority)
        {
            if (buildingName == "示例甲栋")
            {
                _andaBuildingPriority = priority;
                OnPropertyChanged(nameof(ExampleBuildingABuildingPriority));
            }
            else if (buildingName == "示例乙栋")
            {
                _anshengBuildingPriority = priority;
                OnPropertyChanged(nameof(ExampleBuildingBBuildingPriority));
            }
            else if (buildingName == "A栋")
            {
                _buildingAPriority = priority;
                OnPropertyChanged(nameof(BuildingAPriority));
            }
            else if (buildingName == "B栋")
            {
                _buildingBPriority = priority;
                OnPropertyChanged(nameof(BuildingBPriority));
            }
            else if (buildingName == "C栋")
            {
                _buildingCPriority = priority;
                OnPropertyChanged(nameof(BuildingCPriority));
            }
        }

        public void SetRoomLock(BuildingRoomViewModel room, bool isLocked)
        {
            if (room == null || room.IsLocked == isLocked)
            {
                return;
            }

            try
            {
                room.IsLocked = isLocked;
                room.IsSelectable = IsRoomSelectableForMode(room);
                if (isLocked)
                {
                    room.IsSelected = false;
                }

                _buildingRoomRepository.SaveAll(BuildingRooms.Select(item => item.ToModel()));
                RefreshBuildingCountsOnly();
                foreach (var floor in BuildingFloors)
                {
                    floor.RefreshSelectionState();
                }
                StatusText = room.RoomNumber + (isLocked ? " 已上锁并保存，下次启动仍不可分配。" : " 已解锁并保存，可以重新选择分配。");
            }
            catch (Exception ex)
            {
                room.IsLocked = !isLocked;
                room.IsSelectable = IsRoomSelectableForMode(room);
                AppLogger.Error("RoomLock", ex);
                StatusText = "保存房间锁定状态失败：" + FriendlyErrorFormatter.Format(ex);
            }
        }

        private void OpenDebug()
        {
            var window = new ExcelTemplateAutomationTool.UI.Views.DebugWindow { DataContext = this };
            if (System.Windows.Application.Current != null)
            {
                window.Owner = System.Windows.Application.Current.MainWindow;
            }
            window.Show();
        }

        private void SetFieldValue(string name, object value)
        {
            var field = Fields.FirstOrDefault(item => string.Equals(item.Name, name, StringComparison.OrdinalIgnoreCase));
            if (field != null)
            {
                field.Value = value;
            }
        }

        private void SyncTrainingTitleField()
        {
            var title = GetEffectiveTrainingTitle();
            SetFieldValue("TrainingTitle", string.IsNullOrWhiteSpace(title) ? null : title + "签到表");
        }

        private string GetEffectiveTrainingTitle()
        {
            var manualTitle = NormalizeTrainingTitle(_manualTrainingTitle);
            return !string.IsNullOrWhiteSpace(manualTitle)
                ? manualTitle
                : NormalizeTrainingTitle(_derivedTrainingTitle);
        }

        private string GetOutputFileBaseName()
        {
            var title = GetEffectiveTrainingTitle();
            return (string.IsNullOrWhiteSpace(title) ? "培训班" : title) + "签到表";
        }

        private static string NormalizeTrainingTitle(string title)
        {
            var normalized = (title ?? string.Empty).Trim();
            return normalized.EndsWith("签到表", StringComparison.Ordinal)
                ? normalized.Substring(0, normalized.Length - "签到表".Length).Trim()
                : normalized;
        }

        private void SyncTrainingDateField()
        {
            var startDate = (_trainingStartDate ?? DateTime.Today).Date;
            var endDate = (_trainingEndDate ?? startDate).Date;
            if (endDate < startDate)
            {
                endDate = startDate;
                _trainingEndDate = endDate;
                OnPropertyChanged(nameof(TrainingEndDate));
            }

            SetFieldValue("TrainingDate", FormatTrainingDateRange(startDate, endDate));
            OnPropertyChanged(nameof(TrainingDateDisplay));
            if (UseDailySignIn) RefreshSignInDays();
        }

        private static DateTime NormalizeTrainingDate(DateTime? value, DateTime minimum)
        {
            var normalized = (value ?? minimum).Date;
            return normalized < minimum.Date ? minimum.Date : normalized;
        }

        private static string FormatTrainingDateRange(DateTime startDate, DateTime endDate)
        {
            if (startDate.Date == endDate.Date)
            {
                return startDate.ToString("yyyy年M月d日");
            }

            return startDate.ToString("yyyy年M月d日") + "-" + endDate.ToString("M月d日");
        }

        private bool CanGenerate()
        {
            return !IsGenerating &&
                   !IsImportingPersonnel &&
                   !AppServices.GenerationGate.IsCoolingDown("SignIn") &&
                   _template != null &&
                   !string.IsNullOrWhiteSpace(PersonnelFilePath) &&
                   (!HasIgnoredPositionNotice || IgnoredPositionsConfirmed) &&
                   ImportedRowCount > 0;
        }

        private void GenerationGate_StateChanged(object sender, EventArgs e)
        {
            RaiseCommandStates();
        }

        private void HistoryService_Changed(object sender, EventArgs e)
        {
            var dispatcher = System.Windows.Application.Current?.Dispatcher;
            if (dispatcher != null && !dispatcher.CheckAccess())
            {
                dispatcher.BeginInvoke(new Action(LoadHistory));
                return;
            }
            LoadHistory();
        }

        private void ReportGenerationProgress(GenerationProgress progress)
        {
            if (progress == null) return;
            var dispatcher = System.Windows.Application.Current?.Dispatcher;
            Action update = () =>
            {
                GenerationProgressValue = progress.Percentage;
                GenerationProgressText = progress.Stage;
                CanCancelGeneration = progress.CanCancel;
            };
            if (dispatcher != null && !dispatcher.CheckAccess()) dispatcher.BeginInvoke(update);
            else update();
        }

        private void CancelGeneration()
        {
            if (_generationCancellation == null || _generationCancellation.IsCancellationRequested) return;
            _generationCancellation.Cancel();
            CanCancelGeneration = false;
            GenerationProgressText = "已请求取消，正在完成当前安全步骤";
            StatusText = GenerationProgressText + "。";
        }

        private static Task<T> RunOnStaThreadAsync<T>(Func<T> action)
        {
            var completion = new TaskCompletionSource<T>();
            var thread = new Thread(() =>
            {
                try
                {
                    completion.SetResult(action());
                }
                catch (Exception ex)
                {
                    completion.SetException(ex);
                }
            })
            {
                IsBackground = true,
                Name = "SignInGeneration"
            };
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
            return completion.Task;
        }

        private void LoadHistory()
        {
            History.Clear();
            foreach (var item in _historyService.GetRecent(100))
            {
                History.Add(item);
            }
        }

        private void OpenHistoryOutput(TaskHistory history)
        {
            if (history == null || string.IsNullOrWhiteSpace(history.OutputFile) || !File.Exists(history.OutputFile))
            {
                StatusText = "该任务没有可打开的成品文件，文件可能已被移动或删除。";
                return;
            }
            OpenFileInExplorer(history.OutputFile);
        }

        private void OpenDirectory(string directory)
        {
            try
            {
                Directory.CreateDirectory(directory);
                Process.Start(new ProcessStartInfo("explorer.exe", "\"" + directory + "\"") { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                AppLogger.Error("Explorer", ex);
                StatusText = "无法打开文件夹：" + FriendlyErrorFormatter.Format(ex);
            }
        }

        private void OpenFileInExplorer(string file)
        {
            try
            {
                Process.Start(new ProcessStartInfo("explorer.exe", "/select,\"" + file + "\"") { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                AppLogger.Error("Explorer", ex);
                StatusText = "无法定位成品文件：" + FriendlyErrorFormatter.Format(ex);
            }
        }

        private void RaiseCommandStates()
        {
            (GenerateCommand as RelayCommand)?.RaiseCanExecuteChanged();
            (BrowsePersonnelCommand as RelayCommand)?.RaiseCanExecuteChanged();
            (ClearPersonnelCommand as RelayCommand)?.RaiseCanExecuteChanged();
            (AutoAssignRoomsCommand as RelayCommand)?.RaiseCanExecuteChanged();
            (SetAllDoubleRoomsCommand as RelayCommand)?.RaiseCanExecuteChanged();
            (SetAllSingleRoomsCommand as RelayCommand)?.RaiseCanExecuteChanged();
            (SaveRoomPlanCommand as RelayCommand)?.RaiseCanExecuteChanged();
            (CancelGenerationCommand as RelayCommand)?.RaiseCanExecuteChanged();
            (ContinueToSignInCommand as RelayCommand)?.RaiseCanExecuteChanged();
            (ContinueToManualCommand as RelayCommand)?.RaiseCanExecuteChanged();
            (ContinueToSeatCardCommand as RelayCommand)?.RaiseCanExecuteChanged();
        }

        private PersonnelImportResult ReadPersonnelRows(string path)
        {
            object appObject = null;
            object workbooks = null;
            object workbook = null;
            object worksheets = null;
            object worksheet = null;
            object usedRange = null;
            object usedRows = null;
            object usedColumns = null;

            try
            {
                var appType = Type.GetTypeFromProgID("Excel.Application") ?? Type.GetTypeFromProgID("Ket.Application");
                if (appType == null)
                {
                    throw new InvalidOperationException("未检测到 Microsoft Excel 或 WPS 表格。");
                }

                appObject = Activator.CreateInstance(appType);
                dynamic app = appObject;
                app.Visible = false;
                app.DisplayAlerts = false;
                workbooks = app.Workbooks;
                workbook = ((dynamic)workbooks).Open(path, 0, true);
                worksheets = ((dynamic)workbook).Worksheets;
                worksheet = ((dynamic)worksheets)[1];
                usedRange = ((dynamic)worksheet).UsedRange;
                usedRows = ((dynamic)usedRange).Rows;
                usedColumns = ((dynamic)usedRange).Columns;
                var rowCount = (int)((dynamic)usedRows).Count;
                var columnCount = (int)((dynamic)usedColumns).Count;
                var values = ((dynamic)usedRange).Value2;
                var headerRow = FindHeaderRow(values, rowCount, columnCount);
                if (headerRow == 0)
                {
                    throw new InvalidOperationException("名单中未找到“姓名”列。");
                }

                var headers = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                for (var column = 1; column <= columnCount; column++)
                {
                    var header = CellText(values, headerRow, column);
                    if (!string.IsNullOrWhiteSpace(header))
                    {
                        headers[PersonnelRecordMapper.NormalizeHeader(header)] = column;
                    }
                }

                var mapping = _personnelMapping ?? throw new InvalidOperationException("人员名单字段映射配置未加载。");
                var nameColumn = PersonnelRecordMapper.FindColumn(headers, mapping.NameHeaders);
                var genderColumn = PersonnelRecordMapper.FindColumn(headers, mapping.GenderHeaders);
                var unitColumn = PersonnelRecordMapper.FindColumn(headers, mapping.UnitHeaders);
                var positionColumn = PersonnelRecordMapper.FindColumn(headers, mapping.PositionHeaders);
                var phoneColumn = PersonnelRecordMapper.FindColumn(headers, mapping.PhoneHeaders);
                var leaderColumn = PersonnelRecordMapper.FindColumn(headers, mapping.LeaderHeaders);
                var roomPreferenceColumn = PersonnelRecordMapper.FindColumn(headers, mapping.RoomPreferenceHeaders);
                var numberColumn = PersonnelRecordMapper.FindColumn(headers, new[] { "学号", "序号" });
                var roleColumn = PersonnelRecordMapper.FindColumn(headers, new[] { "人员类别", "人员身份", "身份" });
                var result = new List<Dictionary<string, object>>();
                var ignoredPositions = new List<string>();
                var studentNumber = 0;

                for (var row = headerRow + 1; row <= rowCount; row++)
                {
                    var name = CellText(values, row, nameColumn);
                    if (string.IsNullOrWhiteSpace(name))
                    {
                        continue;
                    }

                    var leader = CellText(values, row, leaderColumn);
                    var unit = CellText(values, row, unitColumn);
                    var position = CellText(values, row, positionColumn);
                    if (PersonnelRecordMapper.RequiresIgnoredPositionConfirmation(unit, position))
                    {
                        ignoredPositions.Add(name + "（" + position + "）");
                    }
                    var positionDisplay = PersonnelRecordMapper.ComposePosition(
                        unit,
                        position,
                        leader,
                        mapping);

                    var isStaff = ManualPerson.IsStaffStudentNumber(CellText(values, row, numberColumn)) ||
                        ManualPerson.IsStaffStudentNumber(CellText(values, row, roleColumn));
                    result.Add(new Dictionary<string, object>
                    {
                        ["StudentNo"] = isStaff ? ManualPerson.StaffStudentNumber :
                            (++studentNumber).ToString(CultureInfo.InvariantCulture),
                        ["Name"] = name,
                        ["Gender"] = CellText(values, row, genderColumn),
                        ["Position"] = positionDisplay,
                        ["Phone"] = CellText(values, row, phoneColumn),
                        ["RoomPreference"] = GetRoomPreferenceDisplay(CellText(values, row, roomPreferenceColumn)),
                        ["RoomNo"] = null,
                        ["Signature"] = null
                    });
                }

                if (result.Count == 0)
                {
                    throw new InvalidOperationException("名单中没有可导入的人员记录。");
                }
                return new PersonnelImportResult
                {
                    Rows = result,
                    IgnoredPositionCount = ignoredPositions.Count,
                    IgnoredPositionExamples = string.Join("、", ignoredPositions.Take(3))
                };
            }
            finally
            {
                ReleaseComObject(usedColumns);
                ReleaseComObject(usedRows);
                ReleaseComObject(usedRange);
                ReleaseComObject(worksheet);
                ReleaseComObject(worksheets);
                if (workbook != null)
                {
                    try { ((dynamic)workbook).Close(false); } catch { }
                }
                ReleaseComObject(workbook);
                ReleaseComObject(workbooks);
                if (appObject != null)
                {
                    try { ((dynamic)appObject).Quit(); } catch { }
                }
                ReleaseComObject(appObject);
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        private static int FindHeaderRow(object values, int rowCount, int columnCount)
        {
            for (var row = 1; row <= Math.Min(rowCount, 12); row++)
            {
                for (var column = 1; column <= columnCount; column++)
                {
                    if (CellText(values, row, column).Replace(" ", string.Empty).Equals("姓名", StringComparison.OrdinalIgnoreCase))
                    {
                        return row;
                    }
                }
            }
            return 0;
        }

        private static string CellText(object values, int row, int column)
        {
            if (column <= 0 || values == null)
            {
                return string.Empty;
            }

            var array = values as Array;
            if (array == null)
            {
                return row == 1 && column == 1 ? Convert.ToString(values) : string.Empty;
            }

            var value = array.GetValue(row, column);
            return value == null ? string.Empty : Convert.ToString(value).Trim();
        }

        private static string DeriveTrainingTitle(string path)
        {
            var name = Path.GetFileNameWithoutExtension(path) ?? "签到表";
            return name.Replace("参训人员列表", string.Empty)
                .Replace("参训人员名单", string.Empty)
                .Replace("人员名单", string.Empty)
                .Trim();
        }

        private void SetIgnoredPositionNotice(int count, string examples)
        {
            _ignoredPositionCount = count;
            _ignoredPositionExamples = examples;
            IgnoredPositionsConfirmed = count == 0;
            OnPropertyChanged(nameof(HasIgnoredPositionNotice));
            OnPropertyChanged(nameof(IgnoredPositionNotice));
            RaiseCommandStates();
        }

        private static string BuildPersonnelImportSummary(IList<Dictionary<string, object>> rows, int ignoredPositionCount)
        {
            var genders = rows.Select(row => RoomAllocationService.NormalizeGender(Convert.ToString(row["Gender"]))).ToList();
            var maleCount = genders.Count(gender => gender == "男");
            var femaleCount = genders.Count(gender => gender == "女");
            var unknownGenderCount = genders.Count(gender => gender == "未填");
            var missingPhoneCount = rows.Count(row => string.IsNullOrWhiteSpace(Convert.ToString(row["Phone"])));
            var duplicateNameCount = rows
                .Select(row => Convert.ToString(row["Name"])?.Trim())
                .Where(name => !string.IsNullOrWhiteSpace(name))
                .GroupBy(name => name, StringComparer.Ordinal)
                .Where(group => group.Count() > 1)
                .Sum(group => group.Count());

            var summary = "已导入 " + rows.Count + " 人：男 " + maleCount + " 人，女 " + femaleCount + " 人";
            if (unknownGenderCount > 0) summary += "，性别待补 " + unknownGenderCount + " 人";
            if (missingPhoneCount > 0) summary += "，联系电话缺失 " + missingPhoneCount + " 人";
            if (duplicateNameCount > 0) summary += "，重名记录 " + duplicateNameCount + " 条";
            if (ignoredPositionCount > 0) summary += "，已省略具体职务 " + ignoredPositionCount + " 人（待确认）";
            return summary + "。";
        }

        private static string GetRoomPreferenceDisplay(string preference)
        {
            return RoomAllocationService.NormalizeRoomPreference(preference) == "Single" ? "单人间" : "双人间";
        }

        private static List<Dictionary<string, object>> ToRows(DataTable table)
        {
            var rows = new List<Dictionary<string, object>>();
            foreach (DataRow row in table.Rows)
            {
                var values = new Dictionary<string, object>();
                var hasValue = false;
                foreach (DataColumn column in table.Columns)
                {
                    var value = row[column];
                    values[column.ColumnName] = value == DBNull.Value ? null : value;
                    hasValue = hasValue || (value != DBNull.Value && !string.IsNullOrWhiteSpace(Convert.ToString(value)));
                }
                if (hasValue)
                {
                    rows.Add(values);
                }
            }
            return rows;
        }

        private static bool Contains(string value, string keyword)
        {
            return !string.IsNullOrWhiteSpace(value) && value.IndexOf(keyword, StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static void ReleaseComObject(object value)
        {
            if (value != null && Marshal.IsComObject(value))
            {
                Marshal.FinalReleaseComObject(value);
            }
        }

        private sealed class PersonnelImportResult
        {
            public List<Dictionary<string, object>> Rows { get; set; }
            public int IgnoredPositionCount { get; set; }
            public string IgnoredPositionExamples { get; set; }
        }
    }
}
