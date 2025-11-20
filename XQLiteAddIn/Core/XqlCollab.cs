// XqlCollab.cs — SmartCom<T> 적용 (UI-thread marshaling via XqlCommon.OnExcelThreadAsync)
using ExcelDna.Integration;
using System;
using System.Collections.Generic;
using System.Linq;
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
        internal sealed class LockInfo
        {
            public string ResourceKey { get; set; } = "";
            public string Owner { get; set; } = "";
        }

        private readonly IXqlBackend _backend;
        private readonly string _nickname;
        private readonly Timer _refresh;

        private long _lastPresenceMs;
        private string? _lastPresenceSig;

        private readonly HashSet<string> _myLocalLocks = new(StringComparer.Ordinal);

        // 마지막 스냅샷 기준으로 "잠금 UI가 적용되어 있던 시트" 목록
        // (다음 스냅샷에서 해당 시트에 락이 하나도 없으면 빈 스냅샷으로 호출해서 UI를 정리한다)
        private readonly HashSet<string> _lastLockSheets = new(StringComparer.OrdinalIgnoreCase);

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

            // 콜라보 세션이 종료될 때, 마지막으로 잠금 UI가 적용되어 있던 시트들의
            // 테두리/툴팁/Locked 상태를 한 번 정리해 준다.
            try
            {
                lock (_lastLockSheets)
                {
                    if (_lastLockSheets.Count == 0)
                    {
                        return;
                    }

                    foreach (var sheet in _lastLockSheets.ToArray())
                    {
                        XqlSheetView.ApplyCollabLocks(sheet, Array.Empty<LockInfo>(), _nickname);
                    }

                    _lastLockSheets.Clear();
                }
            }
            catch
            {
                // non-fatal
            }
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
            catch
            {
                // non-fatal
            }
        }

        // ─────────────────────────────────────────────────────────────────────
        // Presence
        // ─────────────────────────────────────────────────────────────────────
        // ─────────────────────────────────────────────────────────────────────
        // Presence
        // ─────────────────────────────────────────────────────────────────────
        private async Task SafeRefresh()
        {
            try
            {
                var (sheet, cell) = await TryGetCurrentSheetAndCellKeyOrNullAsync().ConfigureAwait(false);

                // 1) presence
                await _backend.PresenceTouch(_nickname, sheet, cell).ConfigureAwait(false);

                // 2) 서버에서 잠금 스냅샷 가져오기
                var serverLocks = await _backend.FetchLocks().ConfigureAwait(false);

                // 2-1) 리스트로 고정
                var lockList = serverLocks?.ToList() ?? new List<LockInfo>();

                // 2-2) 내 로컬 잠금(_myLocalLocks)과 합집합 만들기
                lock (_myLocalLocks)
                {
                    foreach (var key in _myLocalLocks)
                    {
                        if (string.IsNullOrWhiteSpace(key))
                            continue;

                        bool exists = lockList.Any(lk =>
                            string.Equals(lk.ResourceKey, key, StringComparison.OrdinalIgnoreCase) &&
                            string.Equals(lk.Owner, _nickname, StringComparison.OrdinalIgnoreCase));

                        if (!exists)
                        {
                            lockList.Add(new LockInfo
                            {
                                ResourceKey = key,
                                Owner = _nickname
                            });
                        }
                    }
                }

                // 3) 시트별로 그룹핑해서 UI 반영
                var bySheet = lockList
                    .GroupBy(lk => XqlSheet.TryParse(lk.ResourceKey, out var desc) ? desc.Sheet : "")
                    .Where(g => !string.IsNullOrWhiteSpace(g.Key));

                // 이번 스냅샷 기준으로 실제 락이 존재하는 시트들
                var currentSheets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                lock (_lastLockSheets)
                {
                    // 3-1) 락이 존재하는 시트들에 대해 ApplyCollabLocks 호출
                    foreach (var g in bySheet)
                    {
                        var sheetName = g.Key;
                        currentSheets.Add(sheetName);
                        XqlSheetView.ApplyCollabLocks(sheetName, g, _nickname);
                    }

                    // 3-2) 이전에는 락이 있었지만, 이번 스냅샷에는 하나도 없는 시트들 정리
                    foreach (var s in _lastLockSheets)
                    {
                        if (!currentSheets.Contains(s))
                        {
                            // 빈 스냅샷으로 호출 → 이전 락 UI(테두리/툴팁/Locked) 복원
                            XqlSheetView.ApplyCollabLocks(s, Array.Empty<LockInfo>(), _nickname);
                        }
                    }

                    _lastLockSheets.Clear();
                    foreach (var s in currentSheets)
                        _lastLockSheets.Add(s);
                }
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
                if (string.IsNullOrWhiteSpace(resourceKey))
                    return false;

                resourceKey = resourceKey.Trim();

                await _backend.AcquireLock(resourceKey, _nickname).ConfigureAwait(false);

                // 로컬 캐시에 내가 잡은 잠금 기록
                lock (_myLocalLocks)
                {
                    _myLocalLocks.Add(resourceKey);
                }

                return true;
            }
            catch
            {
                return false;
            }
        }


        // XqlCollab.cs

        /// <summary>
        /// 내가 잡은 모든 잠금을 해제 (Unlock My Locks 메뉴에서 사용)
        /// </summary>
        public async Task<bool> ReleaseByMe()
        {
            try
            {
                // 1) 백엔드에서 내 닉네임으로 잡힌 모든 잠금 해제
                await _backend.ReleaseLocksBy(_nickname).ConfigureAwait(false);

                // 2) 로컬 캐시 초기화
                lock (_myLocalLocks)
                {
                    _myLocalLocks.Clear();
                }

                // 3) 바로 락 스냅샷 다시 반영 → 테두리/툴팁/Locked 상태 복원
                await SafeRefresh().ConfigureAwait(false);

                return true;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// UI에서 쓰기 좋은 별칭: 내 모든 잠금을 언락
        /// </summary>
        public Task<bool> UnlockMyLocks() => ReleaseByMe();


        /// <summary>
        /// 현재 Selection 에 해당하는 리소스 키들을 계산해서 한 번에 해제
        /// (Unlock Selection 메뉴에서 사용)
        /// 
        /// - 열 단위 락(col) + 셀 단위 락(cell)을 모두 계산
        /// - 리소스 키 포맷은 XqlSheet.ColumnKey / CellKey 와 동일:
        ///   col:Sheet:Table:HhRowChCol:dx=...
        ///   cell:Sheet:Table:HhRowChCol:dr=...:dc=...
        /// </summary>
        public async Task<bool> ReleaseSelection()
        {
            try
            {
                // 1) Excel에서 Selection 스냅샷 + 리소스 키 목록 만들기 (UI 스레드)
                var keys = await OnExcelThreadAsync<List<string>>(() =>
                {
                    var list = new List<string>();

                    using var wsW = SmartCom<Excel.Worksheet>.Wrap(XqlAddIn.App!.ActiveSheet as Excel.Worksheet);
                    if (wsW.Value == null) return list;

                    Excel.Range? sel = null;
                    try { sel = (Excel.Range)XqlAddIn.App!.Selection; } catch { }
                    if (sel == null) return list;

                    string sheetName = wsW.Value!.Name;

                    foreach (Excel.Range area in sel.Areas)
                    {
                        bool hasHeader = false;
                        int hRow = 0, hCol = 0, hCols = 0;
                        string tableName = "";

                        try
                        {
                            Excel.ListObject? lo = area.ListObject ?? XqlSheet.FindListObjectContaining(wsW.Value!, area);
                            if (lo?.HeaderRowRange != null)
                            {
                                hRow = lo.HeaderRowRange.Row;
                                hCol = lo.HeaderRowRange.Column;
                                hCols = lo.HeaderRowRange.Columns.Count;
                                tableName = XqlTableNameMap.Map(lo.Name, sheetName);
                                hasHeader = true;
                            }
                        }
                        catch
                        {
                        }

                        if (!hasHeader)
                        {
                            var hdr = XqlSheet.GetHeaderRange(wsW.Value!);
                            if (hdr != null)
                            {
                                hRow = hdr.Row;
                                hCol = hdr.Column;
                                hCols = hdr.Columns.Count;
                                tableName = XqlTableNameMap.Map(sheetName, sheetName);
                                hasHeader = true;
                            }
                        }

                        if (!hasHeader)
                            continue;

                        int row1 = area.Row;
                        int row2 = area.Row + area.Rows.Count - 1;
                        int col1 = area.Column;
                        int col2 = area.Column + area.Columns.Count - 1;

                        int colFrom = Math.Max(col1, hCol);
                        int colTo = Math.Min(col2, hCol + hCols - 1);

                        // 열 단위 락(col)
                        for (int c = colFrom; c <= colTo; ++c)
                        {
                            int colOffset = c - hCol;
                            if (colOffset < 0 || colOffset >= hCols) continue;

                            var colKey = XqlSheet.ColumnKey(sheetName, tableName, hRow, hCol, colOffset, null);
                            list.Add(colKey);
                        }

                        // 셀 단위 락(cell)
                        int dataStartRow = hRow + 1;
                        int fromRow = Math.Max(row1, dataStartRow);
                        if (fromRow > row2) continue;

                        for (int r = fromRow; r <= row2; ++r)
                        {
                            int rowOffset = r - dataStartRow;
                            for (int c = col1; c <= col2; ++c)
                            {
                                int colOffset = c - hCol;
                                if (colOffset < 0 || colOffset >= hCols) continue;

                                var cellKey = XqlSheet.CellKey(sheetName, tableName, hRow, hCol, rowOffset, colOffset);
                                list.Add(cellKey);
                            }
                        }
                    }

                    return list.Distinct(StringComparer.Ordinal).ToList();
                }).ConfigureAwait(false);

                if (keys.Count == 0) return true;

                // 2) 백엔드에 Selection 잠금 해제 요청 (내가 잡은 잠금만 삭제)
                await _backend.ReleaseLocksFor(_nickname, keys).ConfigureAwait(false);

                // 2-1) 로컬 캐시에서 선택한 키 제거
                lock (_myLocalLocks)
                {
                    foreach (var k in keys)
                        _myLocalLocks.Remove(k);
                }

                // 2-2) 바로 락 스냅샷 다시 반영 → 우측 테두리/툴팁/Locked 복원
                await SafeRefresh().ConfigureAwait(false);

                // 3) UI 피드백
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    try
                    {
                        var msg = $"선택 영역 잠금 해제({keys.Count}개)";
                        if (XqlAddIn.App!.Interactive && XqlAddIn.App.Ready)
                            XqlAddIn.App.StatusBar = msg;
                    }
                    catch
                    {
                    }
                });

                return true;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// 현재 Selection 을 잠금.
        /// wholeColumn == true 이면 선택된 열을 "열 단위(col)"로 잠금,
        /// false 이면 선택된 셀을 "셀 단위(cell)"로 잠금.
        ///
        /// 리소스 키는 XqlSheet.ColumnKey / CellKey 를 사용해서 생성하므로
        /// XqlSheet.TryParse / TryResolve / XqlSheetView.ApplyCollabLocks 와 완전히 호환된다.
        /// </summary>
        internal async Task AcquireCurrent(bool wholeColumn)
        {
            try
            {
                // 1) Excel 선택 영역에서 리소스 키 도출
                var result = await OnExcelThreadAsync<(List<string> Keys, string Display)>(() =>
                {
                    var keys = new List<string>();

                    using var wsW = SmartCom<Excel.Worksheet>.Wrap(XqlAddIn.App!.ActiveSheet as Excel.Worksheet);
                    if (wsW.Value == null) return (keys, "워크시트 없음");

                    Excel.Range? sel = null;
                    try { sel = (Excel.Range)XqlAddIn.App!.Selection; } catch { }
                    if (sel == null) return (keys, "선택 없음");

                    string sheetName = wsW.Value!.Name;
                    string display = $"{sheetName}!{sel.Address[false, false]}";

                    foreach (Excel.Range area in sel.Areas)
                    {
                        bool hasHeader = false;
                        int hRow = 0, hCol = 0, hCols = 0;
                        string tableName = "";

                        try
                        {
                            Excel.ListObject? lo = area.ListObject ?? XqlSheet.FindListObjectContaining(wsW.Value!, area);
                            if (lo?.HeaderRowRange != null)
                            {
                                hRow = lo.HeaderRowRange.Row;
                                hCol = lo.HeaderRowRange.Column;
                                hCols = lo.HeaderRowRange.Columns.Count;
                                tableName = XqlTableNameMap.Map(lo.Name, sheetName);
                                hasHeader = true;
                            }
                        }
                        catch
                        {
                        }

                        if (!hasHeader)
                        {
                            var hdr = XqlSheet.GetHeaderRange(wsW.Value!);
                            if (hdr != null)
                            {
                                hRow = hdr.Row;
                                hCol = hdr.Column;
                                hCols = hdr.Columns.Count;
                                tableName = XqlTableNameMap.Map(sheetName, sheetName);
                                hasHeader = true;
                            }
                        }

                        if (!hasHeader) continue;

                        int row1 = area.Row;
                        int row2 = area.Row + area.Rows.Count - 1;
                        int col1 = area.Column;
                        int col2 = area.Column + area.Columns.Count - 1;

                        if (wholeColumn)
                        {
                            int colFrom = Math.Max(col1, hCol);
                            int colTo = Math.Min(col2, hCol + hCols - 1);

                            for (int c = colFrom; c <= colTo; ++c)
                            {
                                int colOffset = c - hCol;
                                if (colOffset < 0 || colOffset >= hCols) continue;

                                var colKey = XqlSheet.ColumnKey(sheetName, tableName, hRow, hCol, colOffset, null);
                                keys.Add(colKey);
                            }
                        }
                        else
                        {
                            int dataStartRow = hRow + 1;
                            int fromRow = Math.Max(row1, dataStartRow);
                            if (fromRow > row2) continue;

                            for (int r = fromRow; r <= row2; ++r)
                            {
                                int rowOffset = r - dataStartRow;
                                for (int c = col1; c <= col2; ++c)
                                {
                                    int colOffset = c - hCol;
                                    if (colOffset < 0 || colOffset >= hCols) continue;

                                    var cellKey = XqlSheet.CellKey(sheetName, tableName, hRow, hCol, rowOffset, colOffset);
                                    keys.Add(cellKey);
                                }
                            }
                        }
                    }

                    var distinct = keys.Distinct(StringComparer.Ordinal).ToList();
                    return (distinct, display);
                }).ConfigureAwait(false);

                var resourceKeys = result.Keys;
                var displayText = result.Display;

                if (resourceKeys.Count == 0)
                {
                    MessageBox.Show("선택 영역에서 잠글 대상이 없습니다.\r\n(테이블 헤더 아래 데이터 영역에서만 잠금 가능합니다.)", "XQLite");
                    return;
                }

                // 2) 백엔드에 Acquire 요청
                int okCount = 0;
                foreach (var key in resourceKeys)
                {
                    if (await Acquire(key).ConfigureAwait(false))
                        okCount++;
                }

                // 2-1) 새로 획득한 락까지 포함해서 전체 스냅샷 재적용
                await SafeRefresh().ConfigureAwait(false);

                // 3) 결과 UI 피드백
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    try
                    {
                        var msg = okCount == resourceKeys.Count
                            ? $"잠금 획득({okCount}개): {displayText}"
                            : $"일부 잠금 실패 {okCount}/{resourceKeys.Count}: {displayText}";

                        if (XqlAddIn.App!.Interactive && XqlAddIn.App.Ready)
                            XqlAddIn.App.StatusBar = msg;
                    }
                    catch
                    {
                    }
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
                using var rng = SmartCom<Excel.Range>.Wrap(XqlAddIn.App!.Selection as Excel.Range);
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
                captureOnUi: () => key.Trim(),
                workOnBg: (k, token) =>
                {
                    var ok = XqlSheet.TryParse(k, out var desc);
                    return Task.FromResult(ok ? desc : (XqlSheet.RelDesc?)null);
                },
                applyOnUi: desc =>
                {
                    if (desc == null) { tcs.TrySetResult(false); return; }

                    try
                    {
                        if (XqlSheet.TryResolve(desc.Value, out var range, out _, out _))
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
                if (t.IsCanceled) tcs.TrySetCanceled(ct);
                else if (t.IsFaulted) tcs.TrySetResult(false);
            }, TaskScheduler.Default);

            return tcs.Task;
        }
    }
}
