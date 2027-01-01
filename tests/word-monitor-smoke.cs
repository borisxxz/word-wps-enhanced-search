// Compiled into the private Word driver only when -CrossScreen is requested.
using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Text;
using Display = DisplayProbe.Display;

internal static partial class OfficePaneSmoke
{
    [StructLayout(LayoutKind.Sequential)]
    struct Placement
    {
        public int Size, Flags, Show;
        public Point Min, Max;
        public Rect Normal;
    }

    [DllImport("user32.dll")] static extern bool GetWindowPlacement(IntPtr window, ref Placement placement);
    [DllImport("user32.dll")] static extern bool SetWindowPlacement(IntPtr window, ref Placement placement);
    [DllImport("user32.dll")] static extern bool SetWindowPos(IntPtr window, IntPtr after, int x, int y, int w, int h, uint flags);
    [DllImport("user32.dll")] static extern bool GetClientRect(IntPtr window, out Rect rect);
    [DllImport("user32.dll")] static extern bool ClientToScreen(IntPtr window, ref Point point);

    sealed partial class Pane
    {
        static Rectangle BoundsOf(IntPtr h)
        {
            Rect r;
            Require(GetWindowRect(h, out r) && r.Right > r.Left && r.Bottom > r.Top, "Missing window bounds.");
            return Rectangle.FromLTRB(r.Left, r.Top, r.Right, r.Bottom);
        }

        bool InsideDock(IntPtr child, Rectangle bounds, bool diagnose)
        {
            // A child can fit in Word's frame yet be clipped by a scrolling parent.
            for (var p = GetAncestor(child, 1); p != IntPtr.Zero; p = GetAncestor(p, 1))
            {
                Rect client;
                var origin = new Point();
                if (!GetClientRect(p, out client)) return false;
                var end = new Point { X = client.Right, Y = client.Bottom };
                if (!ClientToScreen(p, ref origin) || !ClientToScreen(p, ref end)) return false;
                var area = Rectangle.FromLTRB(origin.X, origin.Y, end.X, end.Y);
                if (!area.Contains(bounds))
                {
                    if (diagnose) Console.WriteLine("Clipped {0} {1} in {2} {3}", ClassName(child), bounds, ClassName(p), area);
                    return false;
                }
                if (p == owner) return true;
            }
            return false;
        }

        void MoveFrame(Display screen, int width)
        {
            var area = screen.Work;
            int w = Math.Min((int)Math.Round(width * screen.Dpi / 96.0), area.Width - 40);
            int h = Math.Min((int)Math.Round(956 * screen.Dpi / 96.0), area.Height - 40);
            Require(w >= 960 && h >= 640, "Two extended displays with at least 1000 x 680 working area are required.");
            // Change only the test frame. Keep activation and z-order unchanged.
            Action move = () => Require(Owned(owner, pid) && owner == GetAncestor(window, 2) && IsWindowVisible(owner) &&
                SetWindowPos(owner, IntPtr.Zero, area.Left + (area.Width - w) / 2, area.Top + (area.Height - h) / 2,
                    w, h, 0x04 | 0x10), "Could not move the private document window.");
            move();
            // Word can accept a larger suggested frame while handling a DPI transition.
            // Refit once on the new monitor without changing the user's pane width.
            if (!screen.Bounds.Contains(BoundsOf(owner))) move();
            WaitFor(() => screen.Bounds.Contains(BoundsOf(owner)), "The frame did not reach the requested screen.");
        }

        uint CheckDock(Display screen, IntPtr editor, IntPtr results, string term, int index)
        {
            // Word can resize the docked pane asynchronously after moving its outer frame.
            Rectangle frame = Rectangle.Empty, input = Rectangle.Empty, rows = Rectangle.Empty;
            int stable = 0;
            WaitFor(() =>
            {
                var outer = BoundsOf(owner);
                var queryBounds = BoundsOf(Query);
                var listBounds = BoundsOf(Handle(list));
                if (outer != frame || queryBounds != input || listBounds != rows)
                {
                    frame = outer;
                    input = queryBounds;
                    rows = listBounds;
                    stable = 0;
                    Console.WriteLine("Layout {0} frame {1} query {2} list {3}", screen.Name, frame, input, rows);
                }
                return ++stable >= 3 && screen.Bounds.Contains(frame) && InsideDock(editor, input, stable == 3) &&
                    InsideDock(results, rows, stable == 3) && !input.IntersectsWith(rows);
            }, "Docked controls overlap, extend outside the frame or never settle on " + screen.Name);
            Console.WriteLine("Monitor {0} frame {1} query {2} list {3} DPI {4}/{5}/{6}",
                screen.Name, frame, input, rows, GetDpiForWindow(owner), GetDpiForWindow(editor), GetDpiForWindow(results));
            uint dpi = DisplayProbe.VerifyWindow(owner, screen, "frame");
            DisplayProbe.VerifyWindow(editor, screen, "query");
            DisplayProbe.VerifyWindow(results, screen, "results");
            Require(Query == editor && Handle(list) == results && Focus() == results, "Moving changed the docked controls or keyboard focus.");
            var text = new StringBuilder(term.Length + 2);
            SendMessage(editor, 0x0d, (IntPtr)text.Capacity, text);
            Require(text.ToString() == term && SendMessage(results, 0x1004, IntPtr.Zero, IntPtr.Zero).ToInt32() == 2 &&
                SendMessage(results, 0x100c, (IntPtr)(-1), (IntPtr)2).ToInt32() == index &&
                SendMessage(results, 0x100c, (IntPtr)(-1), (IntPtr)1).ToInt32() == index && Selected(index == 0 ? 0 : last),
                "Moving changed the query, matches, focused row, or exact selection.");
            Require(Color == original && (int)doc.Range(last, last + 2).HighlightColorIndex == 5, "Moving changed a source color.");
            CheckText();
            return dpi;
        }

        partial void CheckMonitors(string term)
        {
            using (var probe = new DisplayProbe())
            {
#if REQUIRE_MIXED_DPI
                var pair = DisplayProbe.FindPair(probe.Read(), true);
#else
                var pair = DisplayProbe.FindPair(probe.Read(), false);
#endif
                Require(pair != null, "Required display pair unavailable on the private desktop.");
                CheckRoundTrip(term, pair[0], pair[1]);
            }
        }

        void CheckRoundTrip(string term, Display main, Display other)
        {
            var originalFrame = new Placement { Size = Marshal.SizeOf(typeof(Placement)) };
            Require(Owned(owner, pid) && GetWindowPlacement(owner, ref originalFrame), "Expected our private Word frame.");
            try
            {
                if ((int)doc.ActiveWindow.WindowState != 0) doc.ActiveWindow.WindowState = 0;
                var editor = Query;
                var results = MoveFocus(list);
                MoveFrame(main, 1640);
                uint start = CheckDock(main, editor, results, term, 1);
                MoveFrame(other, 1340);
                uint middle = CheckDock(other, editor, results, term, 1);
                Key(list, 38, 72, false); // Up once on the second monitor
                WaitFor(() => Selected(0), "Up on the other screen did not locate the first occurrence.");
                MoveFrame(main, 1640);
                uint end = CheckDock(main, editor, results, term, 0);
                Require(start == end, "Word frame DPI did not return to the original value.");
                Console.WriteLine("Screen DPI {0}/{1}/{0}, Word frame DPI {2}/{3}/{4}", main.Dpi, other.Dpi, start, middle, end);
#if REQUIRE_MIXED_DPI
                Require(start == main.Dpi && middle == other.Dpi && start != middle,
                    "Different displays detected but Word did not follow their effective DPI.");
#endif
                Key(list, 40, 80, false); // Down once on return
                WaitFor(() => Selected(last), "Down after returning did not locate the second occurrence.");
            }
            finally
            {
                Require(Owned(owner, pid) && SetWindowPlacement(owner, ref originalFrame), "Could not restore the private frame.");
                var restored = new Placement { Size = originalFrame.Size };
                Require(GetWindowPlacement(owner, ref restored) && restored.Show == originalFrame.Show &&
                    restored.Normal.Equals(originalFrame.Normal), "The private frame placement was not restored.");
            }
#if REQUIRE_MIXED_DPI
            Console.WriteLine("PASS measured mixed DPI transition and return");
#endif
            Console.WriteLine("PASS two displays, docked controls, focus, exact navigation, text, colors and window restoration");
        }
    }
}
