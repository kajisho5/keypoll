#nullable disable
using System;
using System.Runtime.InteropServices;
using System.Text;

namespace Keypoll.PowerPointAddIn
{
    /// <summary>
    /// PowerPoint の画面のスレッドに来るスペースキーを、PowerPoint より先に受け取る。
    /// 旧ソフトと同じく、スライドショーの質問スライドでは、スペースを「受付開始 → 締切 → 結果表示」に使い、
    /// スライドを送るキー（右キーなど）とは分けるための物。
    /// 見るのはこのスレッドのキーだけ（ほかのソフトのキーは見ない）。
    /// </summary>
    internal sealed class KeyHook : IDisposable
    {
        private delegate IntPtr HookProc(int code, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetWindowsHookEx(int idHook, HookProc proc, IntPtr module, uint threadId);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool UnhookWindowsHookEx(IntPtr hook);

        [DllImport("user32.dll")]
        private static extern IntPtr CallNextHookEx(IntPtr hook, int code, IntPtr wParam, IntPtr lParam);

        [DllImport("kernel32.dll")]
        private static extern uint GetCurrentThreadId();

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetClassName(IntPtr window, StringBuilder text, int max);

        [DllImport("user32.dll")]
        private static extern short GetKeyState(int key);

        private const int WhKeyboard = 2, HcAction = 0;
        private const int VkSpace = 0x20, VkShift = 0x10, VkControl = 0x11, VkMenu = 0x12;

        private readonly Func<bool> _onSpace;
        private readonly Action<Exception> _onProblem;
        private readonly HookProc _proc; // 集め直しで消えないように持っておく
        private IntPtr _hook;
        private bool _taken;

        /// <param name="onSpace">スペースが押された。投票に使ったら true（PowerPoint には渡さない）。</param>
        public KeyHook(Func<bool> onSpace, Action<Exception> onProblem)
        {
            _onSpace = onSpace;
            _onProblem = onProblem;
            _proc = Callback;
            _hook = SetWindowsHookEx(WhKeyboard, _proc, IntPtr.Zero, GetCurrentThreadId());
            if (_hook == IntPtr.Zero)
                throw new InvalidOperationException("スペースキーの受け取りを始められませんでした。（" + Marshal.GetLastWin32Error() + "）");
        }

        private IntPtr Callback(int code, IntPtr wParam, IntPtr lParam)
        {
            try
            {
                if (code >= 0 && wParam.ToInt64() == VkSpace)
                {
                    var flags = lParam.ToInt64();
                    var up = (flags & 0x80000000L) != 0;
                    var repeat = (flags & 0x40000000L) != 0;
                    if (up)
                    {
                        // 押したときに受け取ったスペースは、離したときも PowerPoint に渡さない
                        if (_taken)
                        {
                            if (code == HcAction) _taken = false;
                            return new IntPtr(1);
                        }
                    }
                    else if (repeat)
                    {
                        if (_taken) return new IntPtr(1); // 押しっぱなしで次の段取りに進めない
                    }
                    else if (code == HcAction)
                    {
                        _taken = !ModifierDown() && ShowHasFocus() && _onSpace();
                        if (_taken) return new IntPtr(1);
                    }
                }
            }
            catch (Exception ex)
            {
                // PowerPoint の中に例外を出さない。記録して、キーはいつもどおり PowerPoint に渡す
                _taken = false;
                _onProblem(ex);
            }
            return CallNextHookEx(_hook, code, wParam, lParam);
        }

        private static bool ModifierDown() =>
            GetKeyState(VkShift) < 0 || GetKeyState(VkControl) < 0 || GetKeyState(VkMenu) < 0;

        /// <summary>
        /// 手前にあるのが、編集の画面でも確かめの窓でもないこと（＝スライドショーか発表者ツール）。
        /// スライドショー中に編集の画面へ戻って文字を打つときのスペースは、取らない。
        /// </summary>
        private static bool ShowHasFocus()
        {
            var name = new StringBuilder(64);
            GetClassName(GetForegroundWindow(), name, name.Capacity);
            var text = name.ToString();
            return text != "PPTFrameClass" && text != "#32770";
        }

        public void Dispose()
        {
            if (_hook == IntPtr.Zero) return;
            UnhookWindowsHookEx(_hook);
            _hook = IntPtr.Zero;
        }
    }
}
