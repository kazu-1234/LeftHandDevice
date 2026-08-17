// KeyChordCapture.cs
// v2.3.1
// キー入力枠にフォーカスがあるときだけ低レベルフックでコードを取る。
using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using Microsoft.UI.Dispatching;
using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Controls;
using Microsoft.UI.Xaml.Input;
using Microsoft.UI.Xaml.Media;

namespace LeftHandDevice.Views
{
    internal sealed class KeyChordCapture : IDisposable
    {
        private const int WhKeyboardLl = 13;
        private const int WmKeyDown = 0x0100;
        private const int WmKeyUp = 0x0101;
        private const int WmSysKeyDown = 0x0104;
        private const int WmSysKeyUp = 0x0105;
        private const int VkShift = 0x10;
        private const int VkControl = 0x11;
        private const int VkMenu = 0x12;
        private const int VkLShift = 0xA0;
        private const int VkRShift = 0xA1;
        private const int VkLControl = 0xA2;
        private const int VkRControl = 0xA3;
        private const int VkLMenu = 0xA4;
        private const int VkRMenu = 0xA5;
        private const int VkLWin = 0x5B;
        private const int VkRWin = 0x5C;

        private delegate IntPtr LowLevelKeyboardProc(int nCode, IntPtr wParam, IntPtr lParam);

        private readonly DispatcherQueue _dispatcher;
        private readonly TextBox _box;
        private readonly Action<string> _onChord;
        private readonly Func<bool> _isEnabled;

        private LowLevelKeyboardProc? _proc;
        private IntPtr _hookId = IntPtr.Zero;
        private bool _ctrl;
        private bool _shift;
        private bool _alt;
        private bool _win;
        private bool _sawNonModifier;
        private bool _committed;
        private bool _suppressHook;

        public KeyChordCapture(DispatcherQueue dispatcher, TextBox box, Action<string> onChord, Func<bool> isEnabled)
        {
            _dispatcher = dispatcher;
            _box = box;
            _onChord = onChord;
            _isEnabled = isEnabled;
            _proc = HookCallback;
            _box.GotFocus += Box_GotFocus;
            _box.LostFocus += Box_LostFocus;
        }

        public void Dispose()
        {
            _box.GotFocus -= Box_GotFocus;
            _box.LostFocus -= Box_LostFocus;
            Unhook();
        }

        public void Refresh()
        {
            if (_isEnabled() && _box.FocusState != Microsoft.UI.Xaml.FocusState.Unfocused)
                Hook();
            else if (!_isEnabled())
                Unhook();
        }

        /// <summary>受付を終え、枠からフォーカスを外す。次に枠をクリックするまでフックしない。</summary>
        public void Stop()
        {
            _suppressHook = true;
            Unhook();
            if (_box.FocusState != FocusState.Unfocused && _box.IsEnabled)
            {
                _box.IsEnabled = false;
                _box.IsEnabled = true;
            }
            _suppressHook = false;
        }

        public void StopIfPointerOutside(DependencyObject? source)
        {
            if (_hookId == IntPtr.Zero) return;
            if (IsInsideBox(source)) return;
            Stop();
        }

        private bool IsInsideBox(DependencyObject? source)
        {
            while (source != null)
            {
                if (ReferenceEquals(source, _box)) return true;
                source = VisualTreeHelper.GetParent(source);
            }
            return false;
        }

        private void Box_GotFocus(object sender, RoutedEventArgs e)
        {
            if (_suppressHook) return;
            if (_isEnabled())
                Hook();
        }

        private void Box_LostFocus(object sender, RoutedEventArgs e) => Unhook();

        private void Hook()
        {
            if (_hookId != IntPtr.Zero) return;
            ResetChord();
            using Process curProcess = Process.GetCurrentProcess();
            using ProcessModule? curModule = curProcess.MainModule;
            if (curModule == null) return;
            IntPtr handle = GetModuleHandle(curModule.ModuleName);
            _hookId = SetWindowsHookEx(WhKeyboardLl, _proc!, handle, 0);
        }

        private void Unhook()
        {
            if (_hookId == IntPtr.Zero) return;
            UnhookWindowsHookEx(_hookId);
            _hookId = IntPtr.Zero;
            ResetChord();
        }

        private void ResetChord()
        {
            _ctrl = _shift = _alt = _win = false;
            _sawNonModifier = false;
            _committed = false;
        }

        private IntPtr HookCallback(int nCode, IntPtr wParam, IntPtr lParam)
        {
            if (nCode < 0 || _hookId == IntPtr.Zero)
                return CallNextHookEx(_hookId, nCode, wParam, lParam);
            if (!_isEnabled())
                return CallNextHookEx(_hookId, nCode, wParam, lParam);

            int msg = wParam.ToInt32();
            bool isDown = msg == WmKeyDown || msg == WmSysKeyDown;
            bool isUp = msg == WmKeyUp || msg == WmSysKeyUp;
            if (!isDown && !isUp)
                return CallNextHookEx(_hookId, nCode, wParam, lParam);

            var info = Marshal.PtrToStructure<Kbdllhookstruct>(lParam);
            int vk = (int)info.VkCode;
            bool isMod = IsModifier(vk);

            if (isDown)
            {
                if (isMod)
                {
                    SetModifier(vk, true);
                    return (IntPtr)1;
                }

                if (_committed)
                    return (IntPtr)1;

                string? token = PatternListHelper.VirtualKeyToToken(
                    vk, info.ScanCode, (info.Flags & 1) != 0);
                if (token == null)
                    return (IntPtr)1;

                _sawNonModifier = true;
                _committed = true;
                string chord = PatternListHelper.FormatKeyChord(_ctrl, _shift, _alt, _win, token);
                _dispatcher.TryEnqueue(() =>
                {
                    _onChord(chord);
                    Stop();
                });
                return (IntPtr)1;
            }

            // key up
            if (isMod)
            {
                bool wasDown = IsModifierDown(vk);
                SetModifier(vk, false);
                if (!_committed && !_sawNonModifier && wasDown
                    && !_ctrl && !_shift && !_alt && !_win)
                {
                    string? solo = ModifierToken(vk);
                    if (solo != null)
                    {
                        _committed = true;
                        _dispatcher.TryEnqueue(() =>
                        {
                            _onChord(solo);
                            Stop();
                        });
                    }
                }
                if (_committed)
                    return (IntPtr)1;
                if (!_ctrl && !_shift && !_alt && !_win)
                    ResetChord();
                return (IntPtr)1;
            }

            if (_committed)
                return (IntPtr)1;
            if (!_ctrl && !_shift && !_alt && !_win)
                ResetChord();
            return (IntPtr)1;
        }

        private static bool IsModifier(int vk)
        {
            return vk == VkShift || vk == VkControl || vk == VkMenu
                || vk == VkLShift || vk == VkRShift
                || vk == VkLControl || vk == VkRControl
                || vk == VkLMenu || vk == VkRMenu
                || vk == VkLWin || vk == VkRWin;
        }

        private bool IsModifierDown(int vk)
        {
            if (vk == VkControl || vk == VkLControl || vk == VkRControl) return _ctrl;
            if (vk == VkShift || vk == VkLShift || vk == VkRShift) return _shift;
            if (vk == VkMenu || vk == VkLMenu || vk == VkRMenu) return _alt;
            if (vk == VkLWin || vk == VkRWin) return _win;
            return false;
        }

        private void SetModifier(int vk, bool down)
        {
            if (vk == VkControl || vk == VkLControl || vk == VkRControl) _ctrl = down;
            else if (vk == VkShift || vk == VkLShift || vk == VkRShift) _shift = down;
            else if (vk == VkMenu || vk == VkLMenu || vk == VkRMenu) _alt = down;
            else if (vk == VkLWin || vk == VkRWin) _win = down;
        }

        private static string? ModifierToken(int vk)
        {
            if (vk == VkControl || vk == VkLControl || vk == VkRControl) return "Ctrl";
            if (vk == VkShift || vk == VkLShift || vk == VkRShift) return "Shift";
            if (vk == VkMenu || vk == VkLMenu || vk == VkRMenu) return "Alt";
            if (vk == VkLWin || vk == VkRWin) return "Win";
            return null;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct Kbdllhookstruct
        {
            public uint VkCode;
            public uint ScanCode;
            public uint Flags;
            public uint Time;
            public UIntPtr DwExtraInfo;
        }

        [DllImport("user32.dll", CharSet = CharSet.Auto, SetLastError = true)]
        private static extern IntPtr SetWindowsHookEx(int idHook, LowLevelKeyboardProc lpfn, IntPtr hMod, uint dwThreadId);

        [DllImport("user32.dll", CharSet = CharSet.Auto, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool UnhookWindowsHookEx(IntPtr hhk);

        [DllImport("user32.dll", CharSet = CharSet.Auto, SetLastError = true)]
        private static extern IntPtr CallNextHookEx(IntPtr hhk, int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("kernel32.dll", CharSet = CharSet.Auto, SetLastError = true)]
        private static extern IntPtr GetModuleHandle(string lpModuleName);
    }
}
