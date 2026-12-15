using System;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace DependencyExplorerDesktop
{
    public sealed class ShortcutPressedEventArgs : EventArgs
    {
        public ExploreMode Mode;
    }

    public sealed class KeyboardHook : IDisposable
    {
        private const int WH_KEYBOARD_LL = 13;
        private const int WM_KEYDOWN = 0x0100;
        private const int WM_SYSKEYDOWN = 0x0104;
        private const int VK_CONTROL = 0x11;
        private const int VK_SHIFT = 0x10;
        private const int VK_W = 0x57;

        private readonly LowLevelKeyboardProc callback;
        private IntPtr hookId = IntPtr.Zero;

        public event EventHandler<ShortcutPressedEventArgs> ShortcutPressed;

        public KeyboardHook()
        {
            callback = HookCallback;
        }

        public void Start()
        {
            if (hookId != IntPtr.Zero)
            {
                return;
            }

            using (Process process = Process.GetCurrentProcess())
            using (ProcessModule module = process.MainModule)
            {
                hookId = SetWindowsHookEx(WH_KEYBOARD_LL, callback, GetModuleHandle(module.ModuleName), 0);
            }

            if (hookId == IntPtr.Zero)
            {
                throw new Win32Exception(Marshal.GetLastWin32Error(), "Windows could not install the global keyboard shortcut hook.");
            }
            Log("Low-level keyboard hook installed.");
        }

        public void Dispose()
        {
            if (hookId != IntPtr.Zero)
            {
                UnhookWindowsHookEx(hookId);
                hookId = IntPtr.Zero;
            }
        }

        private IntPtr HookCallback(int nCode, IntPtr wParam, IntPtr lParam)
        {
            if (nCode >= 0 && (wParam == (IntPtr)WM_KEYDOWN || wParam == (IntPtr)WM_SYSKEYDOWN))
            {
                int virtualKeyCode = Marshal.ReadInt32(lParam);
                if (virtualKeyCode == VK_W && IsKeyDown(VK_CONTROL))
                {
                    bool shiftDown = IsKeyDown(VK_SHIFT);
                    bool excelForeground = IsExcelForeground();
                    if (!excelForeground)
                    {
                        return CallNextHookEx(hookId, nCode, wParam, lParam);
                    }

                    ExploreMode mode = shiftDown ? ExploreMode.Dependents : ExploreMode.Precedents;
                    EventHandler<ShortcutPressedEventArgs> handler = ShortcutPressed;
                    if (handler != null)
                    {
                        handler(this, new ShortcutPressedEventArgs { Mode = mode });
                    }
                    return (IntPtr)1;
                }
            }

            return CallNextHookEx(hookId, nCode, wParam, lParam);
        }

        private static bool IsKeyDown(int key)
        {
            return (GetAsyncKeyState(key) & 0x8000) != 0;
        }

        private static bool IsExcelForeground()
        {
            IntPtr hwnd = GetForegroundWindow();
            if (hwnd == IntPtr.Zero)
            {
                return false;
            }

            int processId;
            GetWindowThreadProcessId(hwnd, out processId);

            try
            {
                Process process = Process.GetProcessById(processId);
                return string.Equals(process.ProcessName, "EXCEL", StringComparison.OrdinalIgnoreCase);
            }
            catch
            {
                return false;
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

        private delegate IntPtr LowLevelKeyboardProc(int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetWindowsHookEx(int idHook, LowLevelKeyboardProc lpfn, IntPtr hMod, uint dwThreadId);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool UnhookWindowsHookEx(IntPtr hhk);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr CallNextHookEx(IntPtr hhk, int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("kernel32.dll", CharSet = CharSet.Auto, SetLastError = true)]
        private static extern IntPtr GetModuleHandle(string lpModuleName);

        [DllImport("user32.dll")]
        private static extern short GetAsyncKeyState(int vKey);

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out int processId);
    }
}
