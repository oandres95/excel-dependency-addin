using System;
using System.IO;
using System.Threading;
using System.Windows.Forms;

namespace DependencyExplorerDesktop
{
    internal static class Program
    {
        [STAThread]
        private static void Main()
        {
            Application.ThreadException += delegate(object sender, ThreadExceptionEventArgs e) { Log("Thread exception: " + e.Exception); };
            AppDomain.CurrentDomain.UnhandledException += delegate(object sender, UnhandledExceptionEventArgs e) { Log("Unhandled exception: " + e.ExceptionObject); };

            try
            {
                Log("Starting Dependency Explorer v2.");
                bool createdNew;
                using (Mutex mutex = new Mutex(true, "Local\\DependencyExplorerDesktopVisibleV2", out createdNew))
                {
                    if (!createdNew)
                    {
                        Log("Another instance is already running.");
                        MessageBox.Show("Dependency Explorer Desktop v2 is already running.", "Dependency Explorer v2", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }

                    Application.EnableVisualStyles();
                    Application.SetCompatibleTextRenderingDefault(false);
                    Log("Starting WinForms context.");
                    Application.Run(new CompanionContext());
                    Log("Application context ended.");
                }
            }
            catch (Exception ex)
            {
                Log("Startup exception: " + ex);
                MessageBox.Show(ex.ToString(), "Dependency Explorer v2 startup error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private static void Log(string message)
        {
            try
            {
                string path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "dependency-explorer-startup.log");
                File.AppendAllText(path, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff") + " " + message + Environment.NewLine);
            }
            catch
            {
            }
        }
    }
}
