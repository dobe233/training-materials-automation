using System;
using System.IO;
using System.Threading;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media;
using ExcelTemplateAutomationTool.UI.Services;

namespace ExcelTemplateAutomationTool.UI
{
    public partial class App : Application
    {
        private Mutex _singleInstanceMutex;
        private bool _ownsSingleInstanceMutex;

        protected override void OnStartup(StartupEventArgs e)
        {
            _singleInstanceMutex = new Mutex(true, @"Local\ExcelTemplateAutomationTool.SingleInstance", out _ownsSingleInstanceMutex);
            if (!_ownsSingleInstanceMutex)
            {
                MessageBox.Show("程序已经在运行，请切换到已打开的窗口。", "培训资料自动化工具",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                Shutdown();
                return;
            }

            DispatcherUnhandledException += (sender, args) =>
            {
                AppLogger.Error("Fatal", args.Exception);
                var message = FriendlyErrorFormatter.Format(args.Exception) + Environment.NewLine + Environment.NewLine +
                              "详细日志：" + AppLogger.CurrentLogFile;
                MessageBox.Show(message, "程序发生错误", MessageBoxButton.OK, MessageBoxImage.Error);
                args.Handled = true;
                Shutdown(-1);
            };
            RenderOptions.ProcessRenderMode = AppServices.Settings.UseSoftwareRendering
                ? RenderMode.SoftwareOnly
                : RenderMode.Default;
            base.OnStartup(e);
        }

        protected override void OnExit(ExitEventArgs e)
        {
            if (_ownsSingleInstanceMutex && _singleInstanceMutex != null)
            {
                try
                {
                    _singleInstanceMutex.ReleaseMutex();
                }
                catch
                {
                }
            }

            _singleInstanceMutex?.Dispose();
            base.OnExit(e);
        }
    }
}
