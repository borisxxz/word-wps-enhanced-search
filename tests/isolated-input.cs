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

    static bool WithModifiers(IntPtr window, bool ctrl, Func<bool> dispatch)
    {
        var saved = new byte[256];
        if (GetWindowThreadProcessId(window, IntPtr.Zero) != GetCurrentThreadId() || !GetKeyboardState(saved))
            throw new InvalidOperationException("Expected a control on the current test thread.");
        var local = (byte[])saved.Clone();
        foreach (int key in new[] { 16, 17, 18, 160, 161, 162, 163, 164, 165 }) local[key] = 0;
        if (ctrl) local[17] = local[162] = 0x80;
        try
        {
            // Queue processing during setup can refresh the modifier state.
            // Retry setup only. Never send the actual key more than once.
            Keys expected = ctrl ? Keys.Control : Keys.None;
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

    // Dispatch only to this thread's test control. The high bits distinguish
    // a fresh Enter press, an auto-repeat and the eventual key release.
    public static void Enter(Control target, bool repeat, bool release, bool preprocess)
    {
        IntPtr window = target.Handle;
        WithModifiers(window, false, () =>
        {
            int data = (28 << 16) | 1;
            if (repeat) data |= 1 << 30;
            var message = Message.Create(window, 0x100, (IntPtr)(int)Keys.Enter, (IntPtr)data);
            if (!preprocess || !target.PreProcessMessage(ref message))
                SendMessage(window, message.Msg, message.WParam, message.LParam);
            if (release)
                SendMessage(window, 0x101, (IntPtr)(int)Keys.Enter, (IntPtr)(data | (3 << 30)));
            return true;
        });
    }

    public static bool Escape(Control editor, bool ctrl)
    {
        IntPtr window = editor.Handle;
        return WithModifiers(window, ctrl, () =>
        {
            var message = Message.Create(window, 0x100, (IntPtr)(int)Keys.Escape, IntPtr.Zero);
            return editor.PreProcessMessage(ref message);
        });
    }
}
