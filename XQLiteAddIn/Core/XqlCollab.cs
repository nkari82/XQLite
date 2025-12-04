// XqlCollab.cs — HeaderLayout 기반 리팩토링 완전 적용 버전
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

        private readonly HashSet<string> _lastLockSheets = new(StringComparer.OrdinalIgnoreCase);

        public XqlCollab(IXqlBackend backend, string nickname, int refreshSec = 3)
        {
            _backend = backend ?? throw new ArgumentNullException(nameof(backend));
            _nickname = string.IsNullOrWhiteSpace(nickname) ? "anonymous" : nickname.Trim();

            _refresh = new Timer(async _ => await SafeRefresh().ConfigureAwait(false), null, Timeout.Infinite, Timeout.Infinite);
            _ = SafeRefresh();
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

            try
            {
                lock (_lastLockSheets)
                {
                    if (_lastLockSheets.Count == 0) return;

                    foreach (var sheet in _lastLockSheets.ToArray())
                    {
                        XqlSheetView.ApplyCollabLocks(sheet, Array.Empty<LockInfo>(), _nickname);
                    }

                    _lastLockSheets.Clear();
                }
            }
            catch { }
        }

        // 선택 변경 시 presence 디바운스
        public void SelectionChanged(string sheet, string cellAddr)
        {
            try
            {
                var now = NowMs();
                if (now - _lastPresenceMs < 800) return;

                var sig = $"{sheet}|{cellAddr}";
                if (sig == _lastPresenceSig) return;

                _lastPresenceSig = sig;
                _lastPresenceMs = now;

                var be = XqlAddIn.Backend;
                var nick = XqlConfig.Nickname ?? Environment.UserName;
                if (be == null || string.IsNullOrWhiteSpace(nick)) return;

                _ = be.PresenceTouch(nick, sheet, cellAddr);
            }
            catch { }
        }

        // ───────── Presence + Lock Refresh
        private async Task SafeRefresh()
        {
            try
            {
                var (sheet, cell) = await TryGetCurrentSheetAndCellKeyOrNullAsync().ConfigureAwait(false);

                await _backend.PresenceTouch(_nickname, sheet, cell).ConfigureAwait(false);

                var serverLocks = await _backend.FetchLocks().ConfigureAwait(false);
                var lockList = serverLocks?.ToList() ?? new List<LockInfo>();

                lock (_myLocalLocks)
                {
                    foreach (var key in _myLocalLocks)
                    {
                        if (string.IsNullOrWhiteSpace(key)) continue;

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

                var bySheet = lockList
                    .GroupBy(lk => XqlSheet.TryParse(lk.ResourceKey, out var desc) ? desc.Sheet : "")
                    .Where(g => !string.IsNullOrWhiteSpace(g.Key));

                var currentSheets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                lock (_lastLockSheets)
                {
                    foreach (var g in bySheet)
                    {
                        var sheetName = g.Key;
                        currentSheets.Add(sheetName);
                        XqlSheetView.ApplyCollabLocks(sheetName, g, _nickname);
                    }

                    foreach (var s in _lastLockSheets)
                    {
                        if (!currentSheets.Contains(s))
                        {
                            XqlSheetView.ApplyCollabLocks(s, Array.Empty<LockInfo>(), _nickname);
                        }
                    }

                    _lastLockSheets.Clear();
                    foreach (var s in currentSheets)
                        _lastLockSheets.Add(s);
                }
            }
            catch { }
        }

        // ───────── Lock API (상대키 기반)

        public async Task<bool> Acquire(string resourceKey)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(resourceKey))
                    return false;

                resourceKey = resourceKey.Trim();

                await _backend.AcquireLock(resourceKey, _nickname).ConfigureAwait(false);

                lock (_myLocalLocks)
                {
                    _myLocalLocks.Add(resourceKey);
                }

                return true;
            }
            catch { return false; }
        }

        public async Task<bool> ReleaseByMe()
        {
            try
            {
                await _backend.ReleaseLocksBy(_nickname).ConfigureAwait(false);

                lock (_myLocalLocks)
                {
                    _myLocalLocks.Clear();
                }

                await SafeRefresh().ConfigureAwait(false);

                return true;
            }
            catch { return false; }
        }

        public Task<bool> UnlockMyLocks() => ReleaseByMe();

        // ───────── next.md: 멀티 세그먼트 헤더 기반 ReleaseSelection
        public async Task<bool> ReleaseSelection()
        {
            try
            {
                var keys = await OnExcelThreadAsync<List<string>>(() =>
                {
                    var list = new List<string>();

                    using var wsW = SmartCom<Excel.Worksheet>.Wrap(XqlAddIn.App!.ActiveSheet as Excel.Worksheet);
                    if (wsW.Value == null) return list;

                    Excel.Range? sel = null;
                    try { sel = (Excel.Range)XqlAddIn.App!.Selection; } catch { }
                    if (sel == null) return list;

                    var ws = wsW.Value!;
                    string sheetName = ws.Name;

                    foreach (Excel.Range area in sel.Areas)
                    {
                        XqlHeaderLayout? layout = null;
                        string tableName = "";

                        try
                        {
                            Excel.ListObject? lo = area.ListObject ?? XqlSheet.FindListObjectContaining(ws, area);
                            if (lo?.HeaderRowRange != null)
                            {
                                if (XqlHeaderLayoutScanner.TryFromHeaderRange(ws, lo.HeaderRowRange, out var hl))
                                {
                                    layout = hl;
                                    tableName = XqlTableNameMap.Map(lo.Name, sheetName);
                                }
                            }
                        }
                        catch { }

                        if (layout == null)
                        {
                            if (XqlSheet.TryGetHeaderMarker(ws, out var hdr) && hdr != null)
                            {
                                if (XqlHeaderLayoutScanner.TryFromHeaderRange(ws, hdr, out var hl))
                                {
                                    layout = hl;
                                    tableName = XqlTableNameMap.Map(sheetName, sheetName);
                                }
                            }
                        }

                        if (layout == null)
                            continue;

                        int row1 = area.Row;
                        int row2 = area.Row + area.Rows.Count - 1;
                        int col1 = area.Column;
                        int col2 = area.Column + area.Columns.Count - 1;

                        // 열 단위 락
                        for (int c = col1; c <= col2; ++c)
                        {
                            if (!layout.TryMapExcelColumnToLogical(c, out var logicalCol))
                                continue;

                            var colKey = XqlSheet.ColumnKey(
                                sheetName,
                                tableName,
                                layout.HeaderRow,
                                layout.FirstHeaderCol,
                                logicalCol,
                                null);
                            list.Add(colKey);
                        }

                        // 셀 단위 락
                        for (int r = row1; r <= row2; ++r)
                        {
                            if (!layout.TryGetRowOffset(r, out var rowOffset))
                                continue;

                            for (int c = col1; c <= col2; ++c)
                            {
                                if (!layout.TryMapExcelColumnToLogical(c, out var logicalCol))
                                    continue;

                                var cellKey = XqlSheet.CellKey(
                                    sheetName,
                                    tableName,
                                    layout.HeaderRow,
                                    layout.FirstHeaderCol,
                                    rowOffset,
                                    logicalCol);
                                list.Add(cellKey);
                            }
                        }
                    }

                    return list.Distinct(StringComparer.Ordinal).ToList();
                }).ConfigureAwait(false);

                if (keys.Count == 0) return true;

                await _backend.ReleaseLocksFor(_nickname, keys).ConfigureAwait(false);

                lock (_myLocalLocks)
                {
                    foreach (var k in keys)
                        _myLocalLocks.Remove(k);
                }

                await SafeRefresh().ConfigureAwait(false);

                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    try
                    {
                        var msg = $"선택 영역 잠금 해제({keys.Count}개)";
                        if (XqlAddIn.App!.Interactive && XqlAddIn.App.Ready)
                            XqlAddIn.App.StatusBar = msg;
                    }
                    catch { }
                });

                return true;
            }
            catch { return false; }
        }

        // ───────── next.md: 멀티 세그먼트 헤더 기반 AcquireCurrent
        internal async Task AcquireCurrent(bool wholeColumn)
        {
            try
            {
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
                        XqlHeaderLayout? layout = null;
                        string tableName = "";

                        try
                        {
                            Excel.ListObject? lo = area.ListObject ?? XqlSheet.FindListObjectContaining(wsW.Value!, area);
                            if (lo?.HeaderRowRange != null)
                            {
                                if (XqlHeaderLayoutScanner.TryFromHeaderRange(wsW.Value!, lo.HeaderRowRange, out var hl))
                                {
                                    layout = hl;
                                    tableName = XqlTableNameMap.Map(lo.Name, sheetName);
                                }
                            }
                        }
                        catch { }

                        if (layout == null)
                        {
                            if (XqlSheet.TryGetHeaderMarker(wsW.Value!, out var hdr) && hdr != null)
                            {
                                if (XqlHeaderLayoutScanner.TryFromHeaderRange(wsW.Value!, hdr, out var hl))
                                {
                                    layout = hl;
                                    tableName = XqlTableNameMap.Map(sheetName, sheetName);
                                }
                            }
                        }

                        if (layout == null) continue;

                        int row1 = area.Row;
                        int row2 = area.Row + area.Rows.Count - 1;
                        int col1 = area.Column;
                        int col2 = area.Column + area.Columns.Count - 1;

                        if (wholeColumn)
                        {
                            for (int c = col1; c <= col2; ++c)
                            {
                                if (!layout.TryMapExcelColumnToLogical(c, out var logicalCol))
                                    continue;

                                var colKey = XqlSheet.ColumnKey(
                                    sheetName,
                                    tableName,
                                    layout.HeaderRow,
                                    layout.FirstHeaderCol,
                                    logicalCol,
                                    null);
                                keys.Add(colKey);
                            }
                        }
                        else
                        {
                            for (int r = row1; r <= row2; ++r)
                            {
                                if (!layout.TryGetRowOffset(r, out var rowOffset))
                                    continue;

                                for (int c = col1; c <= col2; ++c)
                                {
                                    if (!layout.TryMapExcelColumnToLogical(c, out var logicalCol))
                                        continue;

                                    var cellKey = XqlSheet.CellKey(
                                        sheetName,
                                        tableName,
                                        layout.HeaderRow,
                                        layout.FirstHeaderCol,
                                        rowOffset,
                                        logicalCol);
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

                int okCount = 0;
                foreach (var key in resourceKeys)
                {
                    if (await Acquire(key).ConfigureAwait(false))
                        okCount++;
                }

                await SafeRefresh().ConfigureAwait(false);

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
                    catch { }
                });
            }
            catch (Exception ex)
            {
                MessageBox.Show("Acquire 실패: " + ex.Message, "XQLite");
            }
        }

        // ───────── next.md: Presence도 HeaderLayout 기반
        private static Task<(string? sheet, string? cellKey)> TryGetCurrentSheetAndCellKeyOrNullAsync()
        {
            return OnExcelThreadAsync<(string?, string?)>(() =>
            {
                using var rngW = SmartCom<Excel.Range>.Wrap(XqlAddIn.App!.Selection as Excel.Range);
                if (rngW?.Value == null) return (null, null);
                var rng = rngW.Value;

                using var wsW = SmartCom<Excel.Worksheet>.Wrap((Excel.Worksheet)rng.Worksheet);
                if (wsW.Value == null) return (null, null);
                var ws = wsW.Value;

                Excel.Range? headerRange = null;
                string tableName = "";

                using var loW = SmartCom<Excel.ListObject>.Wrap(
                    rng.ListObject ?? XqlSheet.FindListObjectContaining(ws, rng));
                if (loW.Value?.HeaderRowRange != null)
                {
                    headerRange = loW.Value!.HeaderRowRange;
                    tableName = XqlTableNameMap.Map(loW.Value!.Name, ws.Name);
                }
                else
                {
                    if (XqlSheet.TryGetHeaderMarker(ws, out var hdr) && hdr != null)
                    {
                        headerRange = hdr;
                        tableName = XqlTableNameMap.Map(ws.Name, ws.Name);
                    }
                }

                if (headerRange == null)
                    return (ws.Name, null);

                if (!XqlHeaderLayoutScanner.TryFromHeaderRange(ws, headerRange, out var layout))
                    return (ws.Name, null);

                if (!layout.TryGetRowOffset(rng.Row, out var rowOffset))
                    return (ws.Name, null);

                if (!layout.TryMapExcelColumnToLogical(rng.Column, out var logicalCol))
                    return (ws.Name, null);

                string key = XqlSheet.CellKey(
                    ws.Name,
                    tableName,
                    layout.HeaderRow,
                    layout.FirstHeaderCol,
                    rowOffset,
                    logicalCol);

                return (ws.Name, key);
            });
        }

        // 키로 점프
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
                            using var rgW = SmartCom<Excel.Range>.Wrap(range);
                            rgW.Value?.Select();
                            tcs.TrySetResult(rgW.Value != null);
                        }
                        else tcs.TrySetResult(false);
                    }
                    catch { tcs.TrySetResult(false); }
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
