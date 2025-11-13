// 교체본: XqlPresenceHudForm.cs
using System;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Timer = System.Windows.Forms.Timer;

namespace XQLite.AddIn
{
    public sealed class XqlPresenceHudForm : Form
    {
        private static XqlPresenceHudForm? _inst;
        internal static void ShowSingleton()
        {
            if (_inst == null || _inst.IsDisposed) _inst = new XqlPresenceHudForm();
            _inst.Show();
            _inst.BringToFront();
        }

        private readonly ListView _lv = new() { View = View.Details, Dock = DockStyle.Fill, FullRowSelect = true };
        private readonly Timer _auto = new() { Interval = 3000 }; // 3s 주기
        private volatile int _refreshing; // 0:idle, 1:busy
        private CancellationTokenSource? _cts; // 폼 종료 시 취소용

        public XqlPresenceHudForm()
        {
            Text = "XQLite Presence";
            StartPosition = FormStartPosition.Manual;
            Left = 20; Top = 20; Width = 560; Height = 360;

            _lv.Columns.AddRange(
            [
                new ColumnHeader { Text = "Nickname", Width = 140 },
                new ColumnHeader { Text = "Sheet/Cell", Width = 220 },
                new ColumnHeader { Text = "When (UTC)", Width = 160 }
            ]);

            Controls.Add(_lv);

            Load += async (_, __) => await RefreshList().ConfigureAwait(false);

            _auto.Tick += Auto_Tick;
            _auto.Start();
        }

        private async void Auto_Tick(object? sender, EventArgs e)
        {
            await RefreshList();
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            try
            {
                _auto.Stop();
                _auto.Tick -= Auto_Tick;
                _auto.Dispose();
            }
            catch { }

            try
            {
                _cts?.Cancel();
                _cts?.Dispose();
            }
            catch { }
            finally
            {
                _cts = null;
            }

            _inst = null;
            base.OnFormClosed(e);
        }

        private async Task RefreshList()
        {
            if (XqlAddIn.Backend is not IXqlBackend be) return;

            if (Interlocked.Exchange(ref _refreshing, 1) == 1) return;

            var newCts = new CancellationTokenSource(TimeSpan.FromSeconds(5));
            CancellationTokenSource? prev = Interlocked.Exchange(ref _cts, newCts);
            try
            {
                prev?.Dispose(); // 이전 CTS 정리

                var list = await be.FetchPresence(newCts.Token).ConfigureAwait(false);

                if (IsHandleCreated && !IsDisposed && list != null)
                {
                    BeginInvoke(new Action(() =>
                    {
                        if (IsDisposed) return;
                        _lv.BeginUpdate();
                        try
                        {
                            _lv.Items.Clear();
                            foreach (var p in (list ?? Array.Empty<PresenceItem>()))
                            {
                                if (p == null) continue;

                                string when = "";
                                if (p.updated_at.HasValue && p.updated_at.Value > 0)
                                {
                                    try
                                    {
                                        var dt = DateTimeOffset.FromUnixTimeMilliseconds(p.updated_at.Value).LocalDateTime;
                                        when = dt.ToString("MM-dd HH:mm:ss");
                                    }
                                    catch (Exception ex) { XqlLog.Warn("Presence when parse failed: " + ex.Message); }
                                }

                                string where =
                                    (string.IsNullOrWhiteSpace(p.sheet) && string.IsNullOrWhiteSpace(p.cell))
                                    ? ""
                                    : $"{p.sheet ?? ""}/{p.cell ?? ""}";

                                _lv.Items.Add(new ListViewItem(new[] { p.nickname ?? "", where, when }));
                            }
                        }
                        finally { _lv.EndUpdate(); }
                    }));
                }
            }
            catch (OperationCanceledException)
            {
            }
            catch (Exception ex)
            {
                XqlLog.Warn("RefreshPresence failed: " + ex.Message);
            }
            finally
            {
                Interlocked.Exchange(ref _refreshing, 0);
            }
        }

    }
}
