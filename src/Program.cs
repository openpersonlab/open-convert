using System;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

namespace OpenConvert
{
    internal static class Program
    {
        public const string AppName = "열린변환";
        public const string AppVersion = "v2.0";
        public const string BrandName = "열린사람 랩";

        private static readonly IntPtr DpiAwarenessContextPerMonitorAwareV2 = new IntPtr(-4);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool SetProcessDpiAwarenessContext(IntPtr dpiContext);

        [DllImport("shcore.dll")]
        private static extern int SetProcessDpiAwareness(int awareness);

        [DllImport("user32.dll")]
        private static extern bool SetProcessDPIAware();

        private static void EnablePerMonitorDpiV2()
        {
            try
            {
                if (SetProcessDpiAwarenessContext(DpiAwarenessContextPerMonitorAwareV2))
                {
                    return;
                }
            }
            catch
            {
            }

            try
            {
                // PROCESS_PER_MONITOR_DPI_AWARE = 2
                SetProcessDpiAwareness(2);
                return;
            }
            catch
            {
            }

            try
            {
                SetProcessDPIAware();
            }
            catch
            {
            }
        }

        [STAThread]
        private static void Main(string[] args)
        {
            EnablePerMonitorDpiV2();

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);

            Application.ThreadException += delegate(object sender, ThreadExceptionEventArgs e)
            {
                ShowSafeError(e.Exception);
            };

            AppDomain.CurrentDomain.UnhandledException += delegate(object sender, UnhandledExceptionEventArgs e)
            {
                Exception ex = e.ExceptionObject as Exception;
                if (ex != null)
                {
                    ShowSafeError(ex);
                }
            };

            try
            {
                using (MainForm form = new MainForm(args))
                {
                    Application.Run(form);
                }
            }
            finally
            {
                PdfiumEngine.Shutdown();
            }
        }

        private static void ShowSafeError(Exception ex)
        {
            string msg = (ex != null && !string.IsNullOrEmpty(ex.Message))
                ? ex.Message
                : "알 수 없는 오류가 발생했습니다.";

            MessageBox.Show(
                "작업 중 예기치 않은 오류가 발생했습니다.\r\n\r\n" + msg,
                AppName + " 오류",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
        }
    }
}
