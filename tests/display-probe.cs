// Only the short-lived test client measures screens. Never change Office or display settings.
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

public sealed class DisplayProbe : IDisposable
{
    [DllImport("user32.dll", SetLastError = true)]
    static extern IntPtr SetThreadDpiAwarenessContext(IntPtr context);
    [DllImport("user32.dll")] static extern IntPtr GetWindowDpiAwarenessContext(IntPtr window);
    [DllImport("user32.dll")] static extern int GetAwarenessFromDpiAwarenessContext(IntPtr context);
    [DllImport("user32.dll")] static extern uint GetDpiForWindow(IntPtr window);
    [DllImport("user32.dll")] static extern uint GetDpiForSystem();
    [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern IntPtr CreateWindowEx(int ex, string cls, string text, uint style,
        int x, int y, int w, int h, IntPtr parent, IntPtr menu, IntPtr instance, IntPtr param);
    [DllImport("user32.dll", SetLastError = true)] static extern bool DestroyWindow(IntPtr window);

    IntPtr previous;

    public DisplayProbe()
    {
        // Physical coordinates for both Screen and Win32. PMv1 is enough for a top-level probe.
        previous = SetThreadDpiAwarenessContext(new IntPtr(-3));
        if (previous == IntPtr.Zero) throw new Win32Exception();
    }

    public void Dispose()
    {
        if (previous == IntPtr.Zero) return;
        if (SetThreadDpiAwarenessContext(previous) == IntPtr.Zero) throw new Win32Exception();
        previous = IntPtr.Zero;
    }

    public sealed class Display
    {
        public readonly string Name;
        public readonly Rectangle Bounds, Work;
        public readonly bool Primary;
        public readonly uint Dpi;

        public Display(string name, Rectangle bounds, Rectangle work, bool primary, uint dpi)
        {
            Name = name; Bounds = bounds; Work = work; Primary = primary; Dpi = dpi;
        }

        public bool Usable { get { return Dpi > 0 && Work.Width >= 1000 && Work.Height >= 680; } }

        public override string ToString()
        {
            return String.Format("{0} primary={1} bounds={2} work={3} effective DPI={4} usable={5}",
                Name, Primary, Bounds, Work, Dpi, Usable);
        }
    }

    // GetDpiForWindow on a system-aware task pane can be constant on different monitors.
    // Use a hidden top-level window on each monitor to obtain independent measurements.
    public Display[] Read()
    {
        if (previous == IntPtr.Zero) throw new ObjectDisposedException("DisplayProbe");
        var displays = new List<Display>();
        foreach (var screen in Screen.AllScreens)
        {
            Rectangle area = screen.Bounds;
            IntPtr window = CreateWindowEx(0, "STATIC", "", 0x80000000u,
                area.Left + area.Width / 2, area.Top + area.Height / 2, 4, 4,
                IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero);
            if (window == IntPtr.Zero) throw new Win32Exception();
            try
            {
                uint dpi = GetDpiForWindow(window);
                if (dpi == 0 || Awareness(window) != 2 || Screen.FromHandle(window).DeviceName != screen.DeviceName)
                    throw new InvalidOperationException("Cannot verify display DPI on " + screen.DeviceName);
                displays.Add(new Display(screen.DeviceName, area, screen.WorkingArea, screen.Primary, dpi));
            }
            finally { if (!DestroyWindow(window)) throw new Win32Exception(); }
        }
        if (displays.Count == 0) throw new InvalidOperationException("No display found.");
        return displays.ToArray();
    }

    // Do not accidentally select a clone or a matching-DPI secondary when a third screen is usable.
    public static Display[] FindPair(Display[] displays, bool mixed)
    {
        Display main = Array.Find(displays, d => d.Primary && d.Usable) ?? Array.Find(displays, d => d.Usable);
        if (main == null) return null;
        Display other = null;
        foreach (var d in displays)
        {
            if (!d.Usable || d.Name == main.Name || d.Bounds.IntersectsWith(main.Bounds)) continue;
            if (d.Dpi != main.Dpi) return new[] { main, d };
            if (!mixed && other == null) other = d;
        }
        return other == null ? null : new[] { main, other };
    }

    static int Awareness(IntPtr window)
    {
        return GetAwarenessFromDpiAwarenessContext(GetWindowDpiAwarenessContext(window));
    }

    public static uint ExpectedDpi(int awareness, uint system, uint display)
    {
        switch (awareness)
        {
            case 0: return 96;
            case 1: return system;
            case 2: return display;
            default: throw new InvalidOperationException("Unknown window DPI awareness.");
        }
    }

    public static uint VerifyWindow(IntPtr handle, Display display, string role)
    {
        int mode = Awareness(handle);
        uint expected = ExpectedDpi(mode, GetDpiForSystem(), display.Dpi);
        uint actual = GetDpiForWindow(handle);
        Console.WriteLine("{0} {1} mode={2} DPI={3} expected={4}", display.Name, role,
            new[] { "unaware", "system", "per-monitor" }[mode], actual, expected);
        if (actual == 0 || actual != expected || Screen.FromHandle(handle).DeviceName != display.Name)
            throw new InvalidOperationException("Unexpected monitor or DPI for " + role);
        return actual;
    }
}
