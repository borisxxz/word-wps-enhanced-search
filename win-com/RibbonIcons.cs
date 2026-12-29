using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;

namespace EnhancedSearchAddIn
{
    /// Generates crisp, DPI-clean vector icons for both Office/WPS Ribbon (PICTYPE_ICON IPictureDisp
    /// with true 32-bit alpha transparency — works natively in Word AND WPS!) and WinForms buttons.
    internal static class RibbonIcons
    {
        [StructLayout(LayoutKind.Sequential)]
        private struct PICTDESC_ICON
        {
            public int cbSizeofstruct;
            public int picType;
            public IntPtr hicon;
            public int unused1;
            public int unused2;
        }

        [DllImport("oleaut32.dll", PreserveSig = false)]
        private static extern void OleCreatePictureIndirect(
            ref PICTDESC_ICON pictDesc,
            ref Guid iid,
            [MarshalAs(UnmanagedType.Bool)] bool fOwn,
            [MarshalAs(UnmanagedType.IDispatch)] out object ppvObj);

        private static Guid IID_IPictureDisp = new Guid("7BF80981-BF32-101A-8BBB-00AA00300CAB");

        private static GraphicsPath RoundedRect(RectangleF r, float radius)
        {
            float d = radius * 2f;
            var path = new GraphicsPath();
            path.AddArc(r.X, r.Y, d, d, 180, 90);
            path.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            path.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            path.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        private static object BitmapToPictureDisp(Bitmap bmp)
        {
            var desc = new PICTDESC_ICON
            {
                cbSizeofstruct = Marshal.SizeOf(typeof(PICTDESC_ICON)),
                picType = 3, // PICTYPE_ICON preserves 32-bit alpha cleanly on Word & WPS Ribbons!
                hicon = bmp.GetHicon()
            };
            object pic;
            OleCreatePictureIndirect(ref desc, ref IID_IPictureDisp, true, out pic);
            return pic;
        }

        public static object GetRibbonPicture(string controlId)
        {
            string kind = "search";
            if (controlId == "BtnEsBatch") kind = "batch";
            else if (controlId == "BtnEsClearHl") kind = "clear";
            else if (controlId == "BtnEsRegexRef" || controlId == "BtnEsHelp") kind = "regex";
            using (var bmp = RenderRibbonBitmap(kind, 32))
            {
                return BitmapToPictureDisp(bmp);
            }
        }

        private static Bitmap RenderRibbonBitmap(string kind, int size)
        {
            var bmp = new Bitmap(size, size, PixelFormat.Format32bppArgb);
            using (var g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.Clear(Color.Transparent);

                float s = size / 32f;
                if (kind == "search")
                {
                    using (var path = RoundedRect(new RectangleF(2 * s, 2 * s, 28 * s, 28 * s), 7 * s))
                    using (var br = new LinearGradientBrush(new PointF(0, 0), new PointF(size, size),
                        Color.FromArgb(37, 99, 235), Color.FromArgb(29, 78, 216)))
                    {
                        g.FillPath(br, path);
                    }
                    using (var pen = new Pen(Color.White, 2.6f * s) { StartCap = LineCap.Round, EndCap = LineCap.Round })
                    {
                        g.DrawEllipse(pen, 8f * s, 8f * s, 11.5f * s, 11.5f * s);
                        g.DrawLine(pen, 18.2f * s, 18.2f * s, 24f * s, 24f * s);
                    }
                    // Regex sparkle dot
                    using (var brStar = new SolidBrush(Color.FromArgb(254, 240, 138)))
                    {
                        g.FillEllipse(brStar, 21.5f * s, 6.5f * s, 4.5f * s, 4.5f * s);
                    }
                }
                else if (kind == "batch")
                {
                    using (var path = RoundedRect(new RectangleF(2 * s, 2 * s, 28 * s, 28 * s), 7 * s))
                    using (var br = new LinearGradientBrush(new PointF(0, 0), new PointF(size, size),
                        Color.FromArgb(15, 118, 110), Color.FromArgb(13, 148, 136)))
                    {
                        g.FillPath(br, path);
                    }
                    using (var pen = new Pen(Color.White, 2.2f * s) { StartCap = LineCap.Round, EndCap = LineCap.Round })
                    {
                        // Top arrow ->
                        g.DrawLine(pen, 8 * s, 12 * s, 22 * s, 12 * s);
                        g.DrawLine(pen, 18.5f * s, 8.5f * s, 22.5f * s, 12 * s);
                        g.DrawLine(pen, 18.5f * s, 15.5f * s, 22.5f * s, 12 * s);
                        // Bottom arrow <-
                        g.DrawLine(pen, 24 * s, 21 * s, 10 * s, 21 * s);
                        g.DrawLine(pen, 13.5f * s, 17.5f * s, 9.5f * s, 21 * s);
                        g.DrawLine(pen, 13.5f * s, 24.5f * s, 9.5f * s, 21 * s);
                    }
                }
                else if (kind == "clear")
                {
                    using (var path = RoundedRect(new RectangleF(2 * s, 2 * s, 28 * s, 28 * s), 7 * s))
                    using (var br = new SolidBrush(Color.FromArgb(245, 158, 11)))
                    {
                        g.FillPath(br, path);
                    }
                    using (var pen = new Pen(Color.White, 2.3f * s) { StartCap = LineCap.Round, EndCap = LineCap.Round })
                    {
                        // Eraser + baseline
                        g.DrawPolygon(pen, new[] {
                            new PointF(14 * s, 9 * s), new PointF(23 * s, 9 * s),
                            new PointF(18 * s, 20 * s), new PointF(9 * s, 20 * s)
                        });
                        g.DrawLine(pen, 8 * s, 24 * s, 24 * s, 24 * s);
                    }
                }
                else
                {
                    using (var path = RoundedRect(new RectangleF(2 * s, 2 * s, 28 * s, 28 * s), 7 * s))
                    using (var br = new LinearGradientBrush(new PointF(0, 0), new PointF(size, size),
                        Color.FromArgb(109, 40, 217), Color.FromArgb(79, 70, 229)))
                        g.FillPath(br, path);
                    using (var f = new Font("Consolas", 13.5f * s, FontStyle.Bold, GraphicsUnit.Pixel))
                    using (var sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
                        g.DrawString(".*", f, Brushes.White, new RectangleF(0, 0, size, size), sf);
                }
            }
            return bmp;
        }

        public static Bitmap CreateButtonIcon(string kind, int size, Color color)
        {
            var bmp = new Bitmap(size, size, PixelFormat.Format32bppArgb);
            using (var g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.Clear(Color.Transparent);
                float s = size / 16f;
                using (var pen = new Pen(color, Math.Max(1.4f, 1.6f * s)) { StartCap = LineCap.Round, EndCap = LineCap.Round })
                using (var br = new SolidBrush(color))
                {
                    if (kind == "search")
                    {
                        g.DrawEllipse(pen, 2.2f * s, 2.2f * s, 8.2f * s, 8.2f * s);
                        g.DrawLine(pen, 9.5f * s, 9.5f * s, 13.8f * s, 13.8f * s);
                    }
                    else if (kind == "highlight")
                    {
                        using (var hlBr = new SolidBrush(Color.FromArgb(250, 204, 21)))
                            g.FillRectangle(hlBr, 2 * s, 11.5f * s, 12 * s, 3 * s);
                        g.DrawLine(pen, 4.5f * s, 10.5f * s, 11 * s, 3 * s);
                        g.DrawLine(pen, 7.5f * s, 11f * s, 13 * s, 5 * s);
                    }
                    else if (kind == "clear")
                    {
                        g.DrawLine(pen, 3.5f * s, 3.5f * s, 12.5f * s, 12.5f * s);
                        g.DrawLine(pen, 12.5f * s, 3.5f * s, 3.5f * s, 12.5f * s);
                    }
                    else if (kind == "replace")
                    {
                        g.DrawLine(pen, 2.5f * s, 5.5f * s, 12.5f * s, 5.5f * s);
                        g.DrawLine(pen, 10 * s, 3 * s, 13 * s, 5.5f * s);
                        g.DrawLine(pen, 10 * s, 8 * s, 13 * s, 5.5f * s);
                        g.DrawLine(pen, 13.5f * s, 11 * s, 3.5f * s, 11 * s);
                        g.DrawLine(pen, 6 * s, 8.5f * s, 3 * s, 11 * s);
                        g.DrawLine(pen, 6 * s, 13.5f * s, 3 * s, 11 * s);
                    }
                    else if (kind == "play")
                    {
                        g.FillPolygon(br, new[] { new PointF(4 * s, 2.5f * s), new PointF(13.5f * s, 8 * s), new PointF(4 * s, 13.5f * s) });
                    }
                    else if (kind == "copy")
                    {
                        g.DrawRectangle(pen, 5 * s, 2.5f * s, 8 * s, 9 * s);
                        g.DrawLine(pen, 3 * s, 5.5f * s, 3 * s, 13.5f * s);
                        g.DrawLine(pen, 3 * s, 13.5f * s, 10 * s, 13.5f * s);
                    }
                    else if (kind == "export")
                    {
                        g.DrawLine(pen, 8 * s, 2.5f * s, 8 * s, 10.5f * s);
                        g.DrawLine(pen, 5 * s, 8 * s, 8 * s, 11 * s);
                        g.DrawLine(pen, 11 * s, 8 * s, 8 * s, 11 * s);
                        g.DrawLine(pen, 3 * s, 13.5f * s, 13 * s, 13.5f * s);
                    }
                }
            }
            return bmp;
        }
    }
}
