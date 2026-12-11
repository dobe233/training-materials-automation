using System;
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
using ExcelTemplateAutomationTool.Word.WordInteropEngine;

namespace ExcelTemplateAutomationTool.UI.ViewModels
{
    public sealed class SeatCardViewModel : ObservableObject
    {
        private readonly ISignInWorkbookReader _signInReader = new ComSignInWorkbookReader();
        private readonly TaskHistoryService _historyService;
        private readonly AppPaths _appPaths;
        private SeatCardTemplateDefinition _template;
        private string _signInPath;
        private string _statusText;
        private string _busyText;
        private string _lastOutputFile;
        private bool _isBusy;
        private CancellationTokenSource _generationCancellation;
        private double _progressValue;
        private bool _canCancel;

        public SeatCardViewModel()
        {
            _appPaths = AppServices.Paths;
            TemplateRootPath = _appPaths.SeatCardTemplateDirectory;
            ConfigPath = Path.Combine(TemplateRootPath, "config.json");
            _historyService = AppServices.TaskHistory;
            AppServices.GenerationGate.StateChanged += GenerationGate_StateChanged;
            _historyService.Changed += HistoryService_Changed;

            BrowseSignInCommand = new RelayCommand(BrowseSignIn, () => !IsBusy);
            ClearSignInCommand = new RelayCommand(ClearSignIn, () => !IsBusy && !string.IsNullOrWhiteSpace(SignInPath));
            GenerateCommand = new RelayCommand(Generate, CanGenerate);
            CancelCommand = new RelayCommand(CancelGeneration, () => IsBusy && CanCancel);

            LoadTemplate();
            LoadHistory();
            StatusText = _template == null ? "座位牌模板加载失败。" : "请选择已填写人员信息的签到表。";
        }

        public ObservableCollection<ManualPerson> People { get; } = new ObservableCollection<ManualPerson>();

        public ObservableCollection<TaskHistory> History { get; } = new ObservableCollection<TaskHistory>();

        public string TemplateRootPath { get; }

        public string ConfigPath { get; }

        public string TemplatePath => _template == null ? null : Path.Combine(TemplateRootPath, _template.File ?? string.Empty);

        public string TemplateVersion => _template == null ? "-" : _template.Version;

        public string SignInPath
        {
            get => _signInPath;
            private set
            {
                if (SetProperty(ref _signInPath, value))
                {
                    OnPropertyChanged(nameof(SignInFileName));
                    OnPropertyChanged(nameof(OutputFileNamePreview));
                    RaiseCommandStates();
                }
            }
        }

        public string SignInFileName => string.IsNullOrWhiteSpace(SignInPath)
            ? "尚未选择签到表"
            : Path.GetFileName(SignInPath);

        public int PeopleCount => People.Count;

        public int StaffCount => _template == null
            ? 0
            : People.Count(item => IsStaff(item, _template.StaffMarker));

        public int StudentCount => PeopleCount - StaffCount;

        public string OutputFileNamePreview => string.IsNullOrWhiteSpace(SignInPath)
            ? "-"
            : GetOutputFileBaseName() + ".docx";

        public string LastOutputFile
        {
            get => _lastOutputFile;
            private set => SetProperty(ref _lastOutputFile, value);
        }

        public string StatusText
        {
            get => _statusText;
            private set => SetProperty(ref _statusText, value);
        }

        public string BusyText
        {
            get => _busyText;
            private set => SetProperty(ref _busyText, value);
        }

        public bool IsBusy
        {
            get => _isBusy;
            private set
            {
                if (SetProperty(ref _isBusy, value))
                {
                    RaiseCommandStates();
                }
            }
        }

        public double ProgressValue
        {
            get => _progressValue;
            private set => SetProperty(ref _progressValue, value);
        }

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

        public ICommand ClearSignInCommand { get; }

        public ICommand GenerateCommand { get; }

        public ICommand CancelCommand { get; }

        public void ResetWorkflowOutput()
        {
            LastOutputFile = null;
        }

        private void LoadTemplate()
        {
            try
            {
                _template = new SeatCardConfigReader().Read(ConfigPath);
                if (string.IsNullOrWhiteSpace(_template.File) || !File.Exists(TemplatePath))
                {
                    throw new FileNotFoundException("内置座位牌模板不存在。", TemplatePath);
                }
            }
            catch (Exception ex)
            {
                _template = null;
                AppLogger.Error("SeatCardTemplate", ex);
                StatusText = "座位牌模板加载失败：" + FriendlyErrorFormatter.Format(ex);
            }

            OnPropertyChanged(nameof(TemplatePath));
            OnPropertyChanged(nameof(TemplateVersion));
            RaiseCommandStates();
        }

        private async void BrowseSignIn()
        {
            var path = PickFile();
            if (string.IsNullOrWhiteSpace(path)) return;
            await ImportSignInAsync(path);
        }

        public async Task<bool> ImportSignInAsync(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path) || IsBusy) return false;
            if (People.Count > 0 && string.Equals(SignInPath, path, StringComparison.OrdinalIgnoreCase)) return true;
            IsBusy = true;
            BusyText = "正在读取签到表...";
            StatusText = BusyText;
            try
            {
                var source = await RunOnStaThreadAsync(() => _signInReader.Read(path), "SeatCardImport");
                LastOutputFile = null;
                People.Clear();
                foreach (var person in source.People.Where(item => item != null && !string.IsNullOrWhiteSpace(item.Name)))
                {
                    People.Add(person);
                }

                SignInPath = path;
                RefreshPeopleSummary();
                StatusText = "已读取 " + PeopleCount + " 人，其中学员 " + StudentCount + " 人、工作人员 " + StaffCount + " 人。";
                return true;
            }
            catch (Exception ex)
            {
                AppLogger.Error("SeatCardImport", ex);
                StatusText = "签到表读取失败：" + FriendlyErrorFormatter.Format(ex);
                return false;
            }
            finally
            {
                BusyText = null;
                IsBusy = false;
            }
        }

        private void ClearSignIn()
        {
            SignInPath = null;
            People.Clear();
            RefreshPeopleSummary();
            StatusText = "已清除签到表。";
        }

        private async void Generate()
        {
            if (!CanGenerate()) return;
            if (AppServices.GenerationGate.IsCoolingDown("SeatCard"))
            {
                StatusText = AppServices.GenerationGate.GetWaitMessage("SeatCard");
                return;
            }

            var started = DateTime.Now;
            try
            {
                TimeSpan remaining;
                if (!AppServices.GenerationGate.TryStart("SeatCard", out remaining))
                {
                    StatusText = AppServices.GenerationGate.GetWaitMessage("SeatCard");
                    return;
                }
            }
            catch (Exception ex)
            {
                AppLogger.Error("SeatCardCooldown", ex);
                StatusText = "无法记录生成状态，已停止生成：" + FriendlyErrorFormatter.Format(ex);
                return;
            }
            IsBusy = true;
            _generationCancellation = new CancellationTokenSource();
            ProgressValue = 0;
            CanCancel = true;
            BusyText = "正在准备座位牌生成";
            StatusText = BusyText;
            try
            {
                var request = new SeatCardGenerationRequest
                {
                    Template = _template,
                    TemplatePath = TemplatePath,
                    OutputDirectory = _appPaths.OutputDirectory,
                    LogDirectory = _appPaths.LogsDirectory,
                    OutputFileName = GetOutputFileBaseName(),
                    People = People.ToList(),
                    OutputConflictPolicy = AppServices.Settings.OutputConflictPolicy,
                    CancellationToken = _generationCancellation.Token,
                    Progress = ReportProgress
                };

                var result = await RunOnStaThreadAsync(() =>
                {
                    using (ISeatCardEngine engine = new ComSeatCardEngine())
                    {
                        return engine.Generate(request);
                    }
                }, "SeatCardGeneration");

                AddHistory(started, result);
                LoadHistory();
                LastOutputFile = result.OutputFile;
                StatusText = result.Success
                    ? "已生成 " + result.GeneratedCount + " 张座位牌，文件已保存到自动化生成成品文件夹。"
                    : (result.Cancelled ? result.ErrorMessage : "座位牌生成失败：" + FriendlyErrorFormatter.Format(result.ErrorMessage));
                if (!result.Success && !result.Cancelled) AppLogger.Error("SeatCard", result.ErrorMessage);
            }
            catch (Exception ex)
            {
                AddFailureHistory(started, ex.Message);
                LoadHistory();
                AppLogger.Error("SeatCard", ex);
                StatusText = "座位牌生成失败：" + FriendlyErrorFormatter.Format(ex);
            }
            finally
            {
                CanCancel = false;
                BusyText = null;
                IsBusy = false;
                _generationCancellation?.Dispose();
                _generationCancellation = null;
            }
        }

        private bool CanGenerate()
        {
            return !IsBusy &&
                   !AppServices.GenerationGate.IsCoolingDown("SeatCard") &&
                   _template != null &&
                   File.Exists(TemplatePath) &&
                   !string.IsNullOrWhiteSpace(SignInPath) &&
                   PeopleCount > 0;
        }

        private string GetOutputFileBaseName()
        {
            var sourceName = Path.GetFileNameWithoutExtension(SignInPath) ?? string.Empty;
            var suffix = string.IsNullOrWhiteSpace(_template?.OutputSuffix) ? "座位牌" : _template.OutputSuffix.Trim();
            var className = sourceName.Replace("签到表", string.Empty).Trim();
            return (string.IsNullOrWhiteSpace(className) ? "培训班" : className) + suffix;
        }

        private void AddHistory(DateTime started, SeatCardGenerationResult result)
        {
            _historyService.Add(new TaskHistory
            {
                Id = Guid.NewGuid().ToString("N"),
                TemplateId = _template.TemplateId,
                TaskType = "座位牌",
                InputFile = SignInPath,
                StartTime = started,
                EndTime = DateTime.Now,
                Status = result.Success ? "Success" : (result.Cancelled ? "Cancelled" : "Failed"),
                OutputFile = result.OutputFile,
                ErrorMessage = result.ErrorMessage
            });
        }

        private void AddFailureHistory(DateTime started, string message)
        {
            _historyService.Add(new TaskHistory
            {
                Id = Guid.NewGuid().ToString("N"),
                TemplateId = _template == null ? "seat-card-001" : _template.TemplateId,
                TaskType = "座位牌",
                InputFile = SignInPath,
                StartTime = started,
                EndTime = DateTime.Now,
                Status = "Failed",
                ErrorMessage = message
            });
        }

        private void LoadHistory()
        {
            History.Clear();
            var templateId = _template == null ? "seat-card-001" : _template.TemplateId;
            foreach (var item in _historyService.GetRecent(50)
                         .Where(item => string.Equals(item.TemplateId, templateId, StringComparison.OrdinalIgnoreCase))
                         .Take(8))
            {
                History.Add(item);
            }
        }

        private void RefreshPeopleSummary()
        {
            OnPropertyChanged(nameof(PeopleCount));
            OnPropertyChanged(nameof(StudentCount));
            OnPropertyChanged(nameof(StaffCount));
            OnPropertyChanged(nameof(OutputFileNamePreview));
            RaiseCommandStates();
        }

        private static bool IsStaff(ManualPerson person, string staffMarker)
        {
            return person != null && string.Equals((person.StudentNo ?? string.Empty).Trim(),
                string.IsNullOrWhiteSpace(staffMarker) ? "工作人员" : staffMarker.Trim(),
                StringComparison.Ordinal);
        }

        private void GenerationGate_StateChanged(object sender, EventArgs e)
        {
            RaiseCommandStates();
        }

        private void HistoryService_Changed(object sender, EventArgs e)
        {
            var dispatcher = System.Windows.Application.Current?.Dispatcher;
            if (dispatcher != null && !dispatcher.CheckAccess()) dispatcher.BeginInvoke(new Action(LoadHistory));
            else LoadHistory();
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

        private void RaiseCommandStates()
        {
            (BrowseSignInCommand as RelayCommand)?.RaiseCanExecuteChanged();
            (ClearSignInCommand as RelayCommand)?.RaiseCanExecuteChanged();
            (GenerateCommand as RelayCommand)?.RaiseCanExecuteChanged();
            (CancelCommand as RelayCommand)?.RaiseCanExecuteChanged();
        }

        private static string PickFile()
        {
            using (var dialog = new OpenFileDialog
            {
                Title = "选择签到表",
                Filter = "Excel 文件|*.xls;*.xlsx;*.xlsm|所有文件|*.*"
            })
            {
                return dialog.ShowDialog() == DialogResult.OK ? dialog.FileName : null;
            }
        }

        private static Task<T> RunOnStaThreadAsync<T>(Func<T> action, string threadName)
        {
            var completion = new TaskCompletionSource<T>();
            var thread = new Thread(() =>
            {
                try { completion.SetResult(action()); }
                catch (Exception ex) { completion.SetException(ex); }
            })
            {
                IsBackground = true,
                Name = threadName
            };
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
            return completion.Task;
        }

    }
}
