using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;

// Only for controls created by this test thread. Neither SendMessage nor a direct
// PreProcessMessage call sets the WinForms modifier state for the synthetic key.
public static class IsolatedInput
{
    [DllImport("kernel32.dll")] static extern int GetCurrentThreadId();
    [DllImport("user32.dll")] static extern int GetWindowThreadProcessId(IntPtr hwnd, IntPtr process);
    [DllImport("user32.dll")] static extern bool GetKeyboardState([Out] byte[] state);
    [DllImport("user32.dll")] static extern bool SetKeyboardState(byte[] state);
    [DllImport("user32.dll", EntryPoint = "SendMessageW")]
    static extern IntPtr SendMessage(IntPtr window, int message, IntPtr key, IntPtr data);
    [StructLayout(LayoutKind.Sequential)]
    struct NativeMessage
    {
        public IntPtr Window;
        public int Id;
        public IntPtr Key, Data;
        public int Time, X, Y, Reserved;
    }
    [DllImport("user32.dll")] static extern bool TranslateMessage(ref NativeMessage msg);

    static bool WithModifiers(IntPtr window, bool ctrl, Func<bool> dispatch, bool shift = false)
    {
        var saved = new byte[256];
        if (GetWindowThreadProcessId(window, IntPtr.Zero) != GetCurrentThreadId() || !GetKeyboardState(saved))
            throw new InvalidOperationException("Expected a control on the current test thread.");
        var local = (byte[])saved.Clone();
        foreach (int key in new[] { 16, 17, 18, 160, 161, 162, 163, 164, 165 }) local[key] = 0;
        if (ctrl) local[17] = local[162] = 0x80;
        if (shift) local[16] = local[160] = 0x80;
        try
        {
            // Queue processing during setup can refresh the modifier state.
            // Retry setup only. Never send the actual key more than once.
            Keys expected = ctrl ? Keys.Control : Keys.None;
            if (shift) expected |= Keys.Shift;
            Keys actual = Keys.None;
            for (int i = 0; i < 3; i++)
            {
                if (!SetKeyboardState(local)) throw new InvalidOperationException("Cannot set test thread modifiers.");
                actual = Control.ModifierKeys;
                if (actual == expected) return dispatch();
            }
            throw new InvalidOperationException("Expected test thread modifiers " + expected + ", got " + actual + ".");
        }
        finally
        {
            if (!SetKeyboardState(saved)) throw new InvalidOperationException("Cannot restore test thread modifiers.");
        }
    }

    public static void Arrow(IntPtr window, bool down)
    {
        WithModifiers(window, false, () =>
        {
            int key = down ? 40 : 38;
            int data = ((down ? 80 : 72) << 16) | (1 << 24) | 1;
            SendMessage(window, 0x100, (IntPtr)key, (IntPtr)data);
            SendMessage(window, 0x101, (IntPtr)key, (IntPtr)(data - 1073741824));
            return true;
        });
    }

    // Model the notifications received by the focused editor without switching
    // the desktop's input method or opening a real candidate window.
    public static void Composition(TextBox editor, bool start)
    {
        if (!editor.Focused) throw new InvalidOperationException("Expected a focused test editor.");
        IntPtr window = editor.Handle;
        WithModifiers(window, false, () =>
        {
            SendMessage(window, start ? 0x10D : 0x10E, IntPtr.Zero, IntPtr.Zero);
            return true;
        });
    }

    public static void CommitText(TextBox editor, string text)
    {
        if (!editor.Focused) throw new InvalidOperationException("Expected a focused test editor.");
        IntPtr window = editor.Handle;
        WithModifiers(window, false, () =>
        {
            foreach (char c in text) SendMessage(window, 0x286, (IntPtr)c, (IntPtr)1); // WM_IME_CHAR
            return true;
        });
    }

    public static void Enter(Control target, bool repeat, bool release, bool preprocess)
    {
        Dispatch(target, Keys.Enter, repeat, release, preprocess, false);
    }

    public static void EditorKey(TextBox editor, Keys key, bool repeat, bool release, bool preprocess)
    {
        if (!editor.Focused) throw new InvalidOperationException("Expected a focused test editor.");
        Dispatch(editor, key, repeat, release, preprocess, true);
    }

    // Dispatch only to this thread's test control. The high bits distinguish
    // a fresh press, an auto-repeat and the eventual key release.
    static void Dispatch(Control target, Keys keys, bool repeat, bool release, bool preprocess, bool translate)
    {
        Keys key = keys & Keys.KeyCode;
        if (key != Keys.Enter && key != Keys.Escape) throw new ArgumentException("Unknown test key.");
        IntPtr window = target.Handle;
        WithModifiers(window, (keys & Keys.Control) != 0, () =>
        {
            int data = ((key == Keys.Enter ? 28 : 1) << 16) | 1;
            if (repeat) data |= 1 << 30;
            var message = Message.Create(window, 0x100, (IntPtr)(int)key, (IntPtr)data);
            if (!preprocess || !target.PreProcessMessage(ref message))
            {
                // The normal message loop queues WM_CHAR before the editor receives WM_KEYDOWN.
                if (translate)
                {
                    var native = new NativeMessage { Window = window, Id = message.Msg, Key = message.WParam, Data = message.LParam };
                    TranslateMessage(ref native);
                }
                SendMessage(window, message.Msg, message.WParam, message.LParam);
            }
            if (release)
                SendMessage(window, 0x101, (IntPtr)(int)key, (IntPtr)(data | (3 << 30)));
            return true;
        }, (keys & Keys.Shift) != 0);
    }

    public static bool Escape(Control editor, bool ctrl)
    {
        return Escape(editor, ctrl, false);
    }

    public static bool Escape(Control editor, bool ctrl, bool repeat)
    {
        IntPtr window = editor.Handle;
        return WithModifiers(window, ctrl, () =>
        {
            var message = Message.Create(window, 0x100, (IntPtr)(int)Keys.Escape, (IntPtr)(repeat ? 1 << 30 : 0));
            return editor.PreProcessMessage(ref message);
        });
    }
}
