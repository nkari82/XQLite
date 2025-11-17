// XqlSyncProgressForm.cs
using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace XQLite.AddIn
{
    /// <summary>
    /// Sync 중일 때 Excel 창 중앙에 띄우는 “빙글빙글 도는 링” 오버레이.
    /// - 배경은 TransparencyKey로 완전히 투명 → 링만 보임
    /// - Excel.Application.Interactive = false 로 엑셀 조작만 막고,
    ///   다른 프로그램 사용은 그대로 가능하게 한다.
    /// </summary>
    internal sealed class XqlSyncProgressForm : Form
    {
        private static XqlSyncProgressForm? _instance;

        // Excel Interactive 복원용
        private static bool _excelInteractivePrev = true;
        private static bool _excelInteractiveCaptured;

        private readonly SpinnerControl _spinner;
        private readonly Timer _recenterTimer;

        // HideSingleton 에서만 진짜 닫히도록 하는 플래그
        private bool _allowClose;

        /// <summary>
        /// true = 프로그레스 시작, false = 프로그레스 종료
        /// Ribbon 쪽에서 Sync 버튼 활성/비활성 제어에 사용.
        /// </summary>
        public static Action<bool>? SyncStateHook { get; set; }

        private XqlSyncProgressForm()
        {
            SetStyle(ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.UserPaint |
                     ControlStyles.OptimizedDoubleBuffer, true);

            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            ShowInTaskbar = false;
            TopMost = true;

            // DPI 고려해서 기본 크기 스케일
            int baseSize = 90;
            try
            {
                float scale = DeviceDpi / 96f;
                baseSize = Math.Max(60, Math.Min(140, (int)(baseSize * scale)));
            }
            catch
            {
                // 폴백: 90x90
            }

            Width = baseSize;
            Height = baseSize;

            // 투명 처리용 크로마키 색
            BackColor = Color.Fuchsia;
            TransparencyKey = Color.Fuchsia;

            Padding = new Padding(0);

            _spinner = new SpinnerControl
            {
                Dock = DockStyle.Fill,
                BackColor = Color.Fuchsia // 폼과 동일 → 전부 투명 영역
            };

            Controls.Add(_spinner);

            // Excel 창 이동/리사이즈 시 위치를 따라가도록 주기적으로 재센터링
            _recenterTimer = new Timer { Interval = 250 };
            _recenterTimer.Tick += (s, e) => CenterOverExcel();
        }

        // 포커스를 훔칠 필요는 없음 (엑셀은 Interactive=false)
        protected override bool ShowWithoutActivation => true;

        protected override CreateParams CreateParams
        {
            get
            {
                var cp = base.CreateParams;
                // ALT+TAB에 안 나오는 툴윈도우 + NOACTIVATE
                cp.ExStyle |= 0x00000080;   // WS_EX_TOOLWINDOW
                cp.ExStyle |= 0x08000000;   // WS_EX_NOACTIVATE
                return cp;
            }
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            CenterOverExcel();
            try { _recenterTimer.Start(); } catch { }
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            try { _recenterTimer.Stop(); } catch { }
            try { _recenterTimer.Dispose(); } catch { }
            base.OnFormClosed(e);
            NotifySyncState(false);
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            // 사용자가 Alt+F4 등으로 닫는 것을 방지하고
            // HideSingleton()에서만 닫히도록 한다.
            if (!_allowClose &&
                (e.CloseReason == CloseReason.UserClosing ||
                 e.CloseReason == CloseReason.None))
            {
                e.Cancel = true;
                return;
            }

            base.OnFormClosing(e);
        }

        // ───────── Singleton API ─────────

        public static void ShowSingleton()
        {
            try
            {
                var app = XqlAddIn.App;
                IntPtr excelHwnd = IntPtr.Zero;
                bool excelWasForeground = false;

                if (app != null)
                {
                    try
                    {
                        excelHwnd = new IntPtr(app.Hwnd);
                        if (excelHwnd != IntPtr.Zero)
                        {
                            // 현재 Excel 이 포그라운드였는지 기록
                            IntPtr fg = NativeMethods.GetForegroundWindow();
                            excelWasForeground = (fg == excelHwnd);
                        }

                        // Excel 조작만 막고 다른 앱은 그대로: Interactive=false
                        _excelInteractivePrev = app.Interactive;
                        _excelInteractiveCaptured = true;
                        app.Interactive = false;
                    }
                    catch
                    {
                        _excelInteractiveCaptured = false;
                    }
                }

                if (_instance != null && !_instance.IsDisposed)
                {
                    _instance.CenterOverExcel();
                    _instance._spinner.Start();
                    _instance.TopMost = true;
                    _instance.Invalidate();

                    // 만약 원래 Excel 이 포그라운드였다면, z-order 가 뒤로 밀리지 않도록 다시 한 번 포그라운드로
                    if (excelWasForeground && excelHwnd != IntPtr.Zero)
                    {
                        try { NativeMethods.SetForegroundWindow(excelHwnd); } catch { }
                    }

                    NotifySyncState(true);
                    return;
                }

                _instance = new XqlSyncProgressForm();
                _instance.CenterOverExcel();
                _instance._spinner.Start();
                _instance.Show(); // NOACTIVATE → 포커스는 안 훔침

                // 새로 띄운 경우에도 동일하게 보정
                if (excelWasForeground && excelHwnd != IntPtr.Zero)
                {
                    try { NativeMethods.SetForegroundWindow(excelHwnd); } catch { }
                }

                NotifySyncState(true);
            }
            catch
            {
                // UI 실패해도 전체 플로우는 계속
            }
        }

        public static void HideSingleton()
        {
            var inst = _instance;

            try
            {
                if (inst != null && !inst.IsDisposed)
                {
                    inst._allowClose = true;
                    inst._spinner.Stop();
                    inst.Close();
                    inst.Dispose();
                }
            }
            catch
            {
            }
            finally
            {
                _instance = null;

                // Excel Interactive 복원
                try
                {
                    var app = XqlAddIn.App;
                    if (app != null)
                    {
                        if (_excelInteractiveCaptured)
                            app.Interactive = _excelInteractivePrev;
                        else
                            app.Interactive = true;
                    }
                }
                catch
                {
                }

                NotifySyncState(false);
            }
        }

        private static void NotifySyncState(bool active)
        {
            try
            {
                SyncStateHook?.Invoke(active);
            }
            catch
            {
            }
        }

        // ───────── 위치 계산: Excel 창 중앙 ─────────

        private void CenterOverExcel()
        {
            try
            {
                var app = XqlAddIn.App;
                if (app == null) return;

                IntPtr hwnd = new IntPtr(app.Hwnd);
                if (hwnd == IntPtr.Zero) return;

                if (!NativeMethods.GetWindowRect(hwnd, out var rc)) return;

                int excelWidth = rc.Right - rc.Left;
                int excelHeight = rc.Bottom - rc.Top;

                int x = rc.Left + (excelWidth - Width) / 2;
                int y = rc.Top + (excelHeight - Height) / 2;

                Location = new Point(Math.Max(0, x), Math.Max(0, y));
            }
            catch
            {
            }
        }

        private static class NativeMethods
        {
            [StructLayout(LayoutKind.Sequential)]
            internal struct RECT
            {
                public int Left;
                public int Top;
                public int Right;
                public int Bottom;
                public int Width => Right - Left;
                public int Height => Bottom - Top;
            }

            [DllImport("user32.dll", SetLastError = true)]
            internal static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

            [DllImport("user32.dll", SetLastError = true)]
            internal static extern IntPtr GetForegroundWindow();

            [DllImport("user32.dll", SetLastError = true)]
            internal static extern bool SetForegroundWindow(IntPtr hWnd);
        }

        // ───────── 예쁜 “도트 링” 스피너 컨트롤 ─────────

        /// <summary>
        /// 12개의 도트가 원형으로 배치되어, 머리(dominant dot)가 회전하면서
        /// 뒤쪽 도트들은 점점 알파가 줄어드는 형태의 스피너.
        /// </summary>
        private sealed class SpinnerControl : Control
        {
            private readonly Timer _timer;
            private int _headIndex; // 현재 가장 밝은 도트 인덱스

            private const int DotCount = 12;
            private const int TimerIntervalMs = 45; // ~22fps

            public SpinnerControl()
            {
                SetStyle(ControlStyles.AllPaintingInWmPaint |
                         ControlStyles.UserPaint |
                         ControlStyles.OptimizedDoubleBuffer, true);

                _timer = new Timer { Interval = TimerIntervalMs };
                _timer.Tick += (s, e) =>
                {
                    _headIndex = (_headIndex + 1) % DotCount;
                    Invalidate();
                };
            }

            public void Start()
            {
                _headIndex = 0;
                _timer.Start();
                Invalidate();
            }

            public void Stop()
            {
                _timer.Stop();
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                base.OnPaint(e);

                var g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;

                // 배경을 TransparencyKey 색으로 채워서 전체를 투명 처리
                using (var bg = new SolidBrush(Color.Fuchsia))
                {
                    g.FillRectangle(bg, ClientRectangle);
                }

                var rect = ClientRectangle;
                int size = Math.Min(rect.Width, rect.Height);
                if (size <= 0) return;

                var center = new Point(rect.Width / 2, rect.Height / 2);

                // 도트가 도는 반지름/크기
                float radius = (size - 12) / 2f;
                float dotRadius = Math.Max(3f, size / 14f);

                // 바깥쪽 옅은 전체 링
                using (var ringPen = new Pen(Color.FromArgb(60, 60, 60, 60), 1.3f))
                {
                    var ringRect = new RectangleF(
                        center.X - radius,
                        center.Y - radius,
                        radius * 2,
                        radius * 2);
                    g.DrawEllipse(ringPen, ringRect);
                }

                // 도트 그리기
                for (int i = 0; i < DotCount; i++)
                {
                    double angle = 2.0 * Math.PI * i / DotCount;
                    float cx = center.X + (float)(Math.Cos(angle) * radius);
                    float cy = center.Y + (float)(Math.Sin(angle) * radius);

                    // _headIndex 기준 페이드 (머리가 진하고 뒤로 갈수록 옅음)
                    int offset = (i - _headIndex + DotCount) % DotCount;
                    float t = 1.0f - (float)offset / DotCount; // 1 → 0
                    float alphaFactor = 0.25f + 0.75f * t;

                    int alpha = (int)(255 * alphaFactor);
                    if (alpha < 40) alpha = 40;

                    var dotColor = Color.FromArgb(alpha, 70, 130, 255);
                    using var brush = new SolidBrush(dotColor);

                    var dotRect = new RectangleF(
                        cx - dotRadius,
                        cy - dotRadius,
                        dotRadius * 2,
                        dotRadius * 2);

                    g.FillEllipse(brush, dotRect);
                }
            }

            protected override void Dispose(bool disposing)
            {
                if (disposing)
                {
                    _timer.Dispose();
                }
                base.Dispose(disposing);
            }
        }
    }
}
