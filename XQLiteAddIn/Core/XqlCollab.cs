// XqlCollab.cs — SmartCom<T> 적용 (UI-thread marshaling via XqlCommon.OnExcelThreadAsync)
using ExcelDna.Integration;
using System;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using static XQLite.AddIn.XqlCommon;
using Excel = Microsoft.Office.Interop.Excel;
using Timer = System.Threading.Timer;

namespace XQLite.AddIn
{
    internal sealed class XqlCollab : IDisposable
    {
        private readonly IXqlBackend _backend;
        private readonly string _nickname;
        private readonly Timer _refresh;

        private long _lastPresenceMs;
        private string? _lastPresenceSig;

        public XqlCollab(IXqlBackend backend, string nickname, int refreshSec = 3)
        {
            _backend = backend ?? throw new ArgumentNullException(nameof(backend));
            _nickname = string.IsNullOrWhiteSpace(nickname) ? "anonymous" : nickname.Trim();

            _refresh = new Timer(async _ => await SafeRefresh().ConfigureAwait(false), null, Timeout.Infinite, Timeout.Infinite);
            _ = SafeRefresh(); // 즉시 1회
            _refresh.Change(TimeSpan.FromSeconds(refreshSec), TimeSpan.FromSeconds(refreshSec));
        }

        public void Dispose()
        {
            try
            {
                _refresh.Change(Timeout.Infinite, Timeout.Infinite);
                _refresh.Dispose();
            }
            catch { }
        }

        // 선택 변경 시 즉시 presence 디바운스 전송
        public void SelectionChanged(string sheet, string cellAddr)
        {
            try
            {
                var now = NowMs();
                if (now - _lastPresenceMs < 800) return; // 0.8s 디바운스

                var sig = $"{sheet}|{cellAddr}";
                if (sig == _lastPresenceSig) return;

                _lastPresenceSig = sig;
                _lastPresenceMs = now;

                var be = XqlAddIn.Backend;
                var nick = XqlConfig.Nickname ?? Environment.UserName;
                if (be == null || string.IsNullOrWhiteSpace(nick)) return;

                // 비차단 fire-and-forget (백엔드 호출은 UI 스레드 불필요)
                _ = be.PresenceTouch(nick, sheet, cellAddr);
            }
            catch { /* non-fatal */ }
        }

        // ─────────────────────────────────────────────────────────────────────
        // Presence
        // ─────────────────────────────────────────────────────────────────────
        private async Task SafeRefresh()
        {
            try
            {
                // UI 스냅샷만 Excel 스레드에서 짧게 획득
                var (sheet, cell) = await TryGetCurrentSheetAndCellKeyOrNullAsync().ConfigureAwait(false);

                // 네트워크 호출은 백그라운드에서
                await _backend.PresenceTouch(_nickname, sheet, cell).ConfigureAwait(false);
            }
            catch
            {
                // 네트워크/일시 오류 무시
            }
        }

        // ─────────────────────────────────────────────────────────────────────
        // Lock APIs (상대키 기반)
        // ─────────────────────────────────────────────────────────────────────
        public async Task<bool> Acquire(string resourceKey)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(resourceKey)) return false;
                await _backend.AcquireLock(resourceKey.Trim(), _nickname).ConfigureAwait(false);
                return true;
            }
            catch { return false; }
        }

        public async Task<bool> ReleaseByMe()
        {
            try
            {
                await _backend.ReleaseLocksBy(_nickname).ConfigureAwait(false);
                return true;
            }
            catch { return false; }
        }

        // 내부에서만 쓰이므로 internal 로 제한
        internal async Task AcquireCurrent(bool wholeColumn)
        {
            try
            {
                // 1) Excel 선택 영역에서 리소스 키 도출
                var app = (Excel.Application)ExcelDnaUtil.Application;
                using var wsW = XqlCommon.SmartCom<Excel.Worksheet>.Wrap(app.ActiveSheet as Excel.Worksheet);
                if (wsW.Value == null) { MessageBox.Show("워크시트를 찾을 수 없습니다.", "XQLite"); return; }

                // 현재 선택
                Excel.Range? sel = null;
                try { sel = (Excel.Range)app.Selection; } catch { }
                if (sel == null) { MessageBox.Show("선택 영역이 없습니다.", "XQLite"); return; }

                // 헤더/테이블 상황에 맞춰 col / cell 키 산출
                // (기존 AcquireCurrentCell / AcquireCurrentColumn 에서 하던 분기 로직을 한곳으로 모음)
                string resourceKey, display;
                {
                    // 헤더가 있으면 헤더 기준으로, 없으면 셀 주소 기준으로
                    using var headerW = XqlCommon.SmartCom<Excel.Range>.Wrap(
                        XQLite.AddIn.XqlSheetView.GetHeaderOrFallback(wsW.Value!)
                    );
                    var hasHeader = headerW.Value != null;

                    if (wholeColumn)
                    {
                        // 열 리소스 키: "col::<sheet>::<header-name or col-letter>"
                        string colName;
                        if (hasHeader)
                        {
                            var inter = XqlCommon.IntersectSafe(wsW.Value!, headerW.Value!, sel);
                            if (inter != null && inter.Cells.Count == 1)
                            {
                                // 헤더 한 칸을 찍은 경우 → 텍스트를 열 이름으로
                                var hcell = (Excel.Range)inter.Cells[1, 1];
                                colName = Convert.ToString(hcell.Value2)?.Trim()
                                          ?? XqlCommon.ColumnIndexToLetter(hcell.Column);
                            }
                            else
                            {
                                // 본문에서 선택 → 헤더 열 찾기
                                colName = XqlCommon.ColumnIndexToLetter(sel.Column);
                                try
                                {
                                    using var hcell = XqlCommon.SmartCom<Excel.Range>.Wrap((Excel.Range)headerW.Value!.Cells[1, sel.Column - headerW.Value!.Column + 1]);
                                    var txt = Convert.ToString(hcell.Value?.Value2)?.Trim();
                                    if (!string.IsNullOrWhiteSpace(txt)) colName = txt!;
                                }
                                catch { /* fallback 유지 */ }
                            }
                        }
                        else
                        {
                            // 헤더 없음 → 열 문자로
                            colName = XqlCommon.ColumnIndexToLetter(sel.Column);
                        }

                        resourceKey = $"col::{wsW.Value!.Name}::{colName}";
                        display = $"{wsW.Value!.Name}.{colName}";
                    }
                    else
                    {
                        // 셀 리소스 키: "cell::<sheet>::R{r}C{c}"
                        int r = sel.Row, c = sel.Column;
                        resourceKey = $"cell::{wsW.Value!.Name}::R{r}C{c}";
                        display = $"{wsW.Value!.Name}!R{r}C{c}";
                    }
                }

                // 2) 백엔드에 Acquire 요청
                var be = XqlAddIn.Backend as XqlGqlBackend;
                if (be == null) { MessageBox.Show("백엔드가 준비되지 않았습니다.", "XQLite"); return; }

                var ok = await Acquire(resourceKey).ConfigureAwait(false);

                // 3) 결과 UI 피드백
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    try
                    {
                        var msg = ok ? $"잠금 획득: {display}" : $"잠금 실패: {display}";
                        // 상태줄은 편집/대화상자 중에는 건드리지 않음 (Ready/Interactive 가드)
                        var app2 = (Excel.Application)ExcelDnaUtil.Application;
                        if (app2.Interactive && app2.Ready) app2.StatusBar = msg;
                    }
                    catch { /* ignore */ }
                });
            }
            catch (Exception ex)
            {
                MessageBox.Show("Acquire 실패: " + ex.Message, "XQLite");
            }
        }

        // UI가 현재 커서를 Presence에 태그하고 싶을 때 사용 (UI 스냅샷 전용)
        private static Task<(string? sheet, string? cellKey)> TryGetCurrentSheetAndCellKeyOrNullAsync()
        {
            return OnExcelThreadAsync<(string?, string?)>(() =>
            {
                using var app = SmartCom<Excel.Application>.Wrap((Excel.Application)ExcelDnaUtil.Application);
                using var rng = SmartCom<Excel.Range>.Wrap(app.Value?.Selection as Excel.Range);
                if (rng?.Value == null) return (null, null);

                using var ws = SmartCom<Excel.Worksheet>.Wrap((Excel.Worksheet)rng.Value.Worksheet);
                using var lo = SmartCom<Excel.ListObject>.Wrap(rng.Value.ListObject ?? XqlSheet.FindListObjectContaining(ws.Value!, rng.Value));
                if (lo?.Value?.HeaderRowRange == null) return (ws?.Value?.Name, null);

                string tableName = XqlTableNameMap.Map(lo.Value.Name, ws.Value!.Name);
                int hRow = lo.Value.HeaderRowRange.Row;
                int hCol = lo.Value.HeaderRowRange.Column;
                int rowOffset = rng.Value.Row - (hRow + 1);
                int colOffset = rng.Value.Column - hCol;

                return (ws.Value!.Name, XqlSheet.CellKey(ws.Value!.Name, tableName, hRow, hCol, rowOffset, colOffset));
            });
        }

        // (선택) 키를 더블클릭으로 점프할 때 사용: 상대키 → 현재 Range 복원
        public static Task<bool> TryJumpToAsync(string key, CancellationToken ct = default)
        {
            if (string.IsNullOrWhiteSpace(key))
                return Task.FromResult(false);

            var tcs = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);

            _ = XqlCommon.BridgeAsync<string, XqlSheet.RelDesc?>(
                // UI hop: 반드시 UI에서 할 필요는 없지만, Bridge의 형태를 맞춰 둠
                captureOnUi: () => key.Trim(),

                // BG hop: 파싱(순수 연산, COM 접근 금지)
                workOnBg: (k, token) =>
                {
                    var ok = XqlSheet.TryParse(k, out var desc);
                    return Task.FromResult(ok ? desc : (XqlSheet.RelDesc?)null);
                },

                // UI hop: COM 접근 및 Select
                applyOnUi: desc =>
                {
                    if (desc == null) { tcs.TrySetResult(false); return; }

                    try
                    {
                        var app = (Excel.Application)ExcelDnaUtil.Application;

                        if (XqlSheet.TryResolve(app, desc.Value, out var range, out _, out _))
                        {
                            using var _rg = SmartCom<Excel.Range>.Wrap(range);
                            _rg.Value?.Select();
                            tcs.TrySetResult(_rg.Value != null);
                        }
                        else
                        {
                            tcs.TrySetResult(false);
                        }
                    }
                    catch
                    {
                        tcs.TrySetResult(false);
                    }
                },
                ct
            )
            .ContinueWith(t =>
            {
                // Bridge 단계에서 취소/예외가 나면 결과를 정리
                if (t.IsCanceled) tcs.TrySetCanceled(ct);
                else if (t.IsFaulted) tcs.TrySetResult(false);
            }, TaskScheduler.Default);

            return tcs.Task;
        }

    }
}
