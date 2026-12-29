using System;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Threading;

namespace Tabify
{
    public partial class App : Application
    {
        protected override void OnStartup(StartupEventArgs e)
        {
            DispatcherUnhandledException += OnDispatcherUnhandledException;
            AppDomain.CurrentDomain.UnhandledException += (_, args) =>
            {
                if (args.ExceptionObject is Exception ex) HandleFatal("AppDomain", ex);
            };
            TaskScheduler.UnobservedTaskException += (_, args) =>
            {
                MainWindow.LogError("TaskScheduler", args.Exception);
                args.SetObserved();
            };
            base.OnStartup(e);
        }

        private void OnDispatcherUnhandledException(object sender, DispatcherUnhandledExceptionEventArgs e)
        {
            HandleFatal("Dispatcher", e.Exception);
            // 管理中ウィンドウを復元した上で継続を試みる。復元できない場合はログに残る。
            e.Handled = true;
        }

        private void HandleFatal(string context, Exception ex)
        {
            MainWindow.LogError(context, ex);
            try
            {
                foreach (var win in Windows.OfType<MainWindow>().ToArray())
                    win.RestoreAllTabs();
            }
            catch { }
        }
    }
}
