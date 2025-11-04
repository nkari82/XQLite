// XqlExcelInterop.cs — RCW cross-await 금지 + Excel 접근은 모두 OnExcelThreadAsync로 마샬링
using ExcelDna.Integration;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Input;
using static XQLite.AddIn.XqlCommon;
using Excel = Microsoft.Office.Interop.Excel;

namespace XQLite.AddIn
{
    internal sealed class XqlExcelInterop : IDisposable
    {
        private readonly Excel.Application _app;
        private readonly XqlSync _sync;
        private readonly XqlCollab _collab;
        private readonly XqlSheet _sheet;
        private readonly XqlBackup _backup;

        private bool _started;

        // 시트 이름 변경/삭제 추적용: Workbook.FullName + "|" + Worksheet.CodeName -> LastKnownSheetName
        private readonly Dictionary<string, string> _knownSheetNames = new(StringComparer.Ordinal);

        // ── Drop/Rename을 커밋 때만 반영하기 위한 대기열 (+ dedupe)
        private readonly object _opsLock = new();
        private readonly List<PendingOp> _pendingOps = new();

        private enum PendingKind { Drop, Rename }
        private sealed class PendingOp
        {
            public PendingKind Kind;
            public string TableOld = "";
            public string? TableNew; // Drop이면 null
        }

        public static event Action? SchemaChanged;
        public static event Action? RequestReevalCommit;

        public XqlExcelInterop(Excel.Application app, XqlSync sync, XqlCollab collab, XqlSheet sheet, XqlBackup backup)
        {
            _app = app ?? throw new ArgumentNullException(nameof(app));
            _sync = sync ?? throw new ArgumentNullException(nameof(sync));
            _collab = collab ?? throw new ArgumentNullException(nameof(collab));
            _sheet = sheet ?? throw new ArgumentNullException(nameof(sheet));
            _backup = backup ?? throw new ArgumentNullException(nameof(backup));
        }

        public void Start()
        {
            if (_started) return;
            _started = true;

            try
            {
                var app = ExcelDnaUtil.Application as Excel.Application;
                if (app != null)
                {
                    using var wb = SmartCom<Excel.Workbook>.Wrap(app.ActiveWorkbook);
                    var full = wb?.Value?.FullName;
                    if (!string.IsNullOrEmpty(full))
                        _sync.InitPersistentState(full!, XqlConfig.Project);

                    // 부팅 시 현재 통합문서의 시트 맵 스냅샷
                    SnapshotSheetNames(wb?.Value);
                }
            }
            catch { /* ignore */ }

            // 이벤트 핸들러
            _app.EnableEvents = true;
            _app.SheetChange += App_SheetChange;
            _app.SheetSelectionChange += App_SheetSelectionChange;
            _app.WorkbookOpen += App_WorkbookOpen;
            _app.WorkbookBeforeClose += App_WorkbookBeforeClose;

            // 시트 삭제/이름변경 감지
            _app.SheetBeforeDelete += App_SheetBeforeDelete;
            _app.SheetActivate += App_SheetActivate;
            _app.WorkbookNewSheet += App_WorkbookNewSheet;
        }

        public void Stop()
        {
            if (!_started) return;
            _started = false;

            _app.SheetChange -= App_SheetChange;
            _app.SheetSelectionChange -= App_SheetSelectionChange;
            _app.WorkbookOpen -= App_WorkbookOpen;
            _app.WorkbookBeforeClose -= App_WorkbookBeforeClose;

            _app.SheetBeforeDelete -= App_SheetBeforeDelete;
            _app.SheetActivate -= App_SheetActivate;
            _app.WorkbookNewSheet -= App_WorkbookNewSheet;

            _knownSheetNames.Clear();
            lock (_opsLock) _pendingOps.Clear();
        }

        public void Dispose() => Stop();

        // === Commit ===
        public async void Cmd_CommitSync()
        {
            try
            {
                // (A) ★ Rename/Drop 대기열을 가장 먼저 처리 (스키마 보정보다 앞!)
                if (XqlAddIn.Backend is IXqlBackend be0)
                    await FlushPendingTableOpsAsync(be0).ConfigureAwait(false);

                // (B) 커밋 전 스키마 보장(활성 시트만)
                await EnsureActiveSheetSchema().ConfigureAwait(false);

                // (C) Excel 스레드에서 스냅샷(스칼라만 보존)
                var snapshot = await OnExcelThreadAsync(() =>
                {
                    var app = ExcelDnaUtil.Application as Excel.Application;

                    // 익명 타입(모든 return 경로 동일 속성/순서 유지)
                    var ret = new
                    {
                        SheetName = "",
                        TableName = "",
                        KeyName = "id",
                        FirstDataRow = 0,
                        KeyAbsCol = 0,
                        Rows = new List<Dictionary<string, object?>>(),
                        TempRowToExcelRow = new Dictionary<string, int>(StringComparer.Ordinal),
                    };

                    using var wsW = SmartCom<Excel.Worksheet>.Wrap(app?.ActiveSheet as Excel.Worksheet);
                    if (wsW?.Value == null) return ret;

                    var sm = _sheet.GetOrCreateSheet(wsW.Value.Name);
                    using var header = SmartCom<Excel.Range>.Wrap(XqlSheetView.GetHeaderOrFallback(wsW.Value));
                    if (header?.Value == null) return ret;

                    var headers = XqlSheet.ComputeHeaderNames(header.Value);
                    string keyName = string.IsNullOrWhiteSpace(sm.KeyColumn) ? "id" : sm.KeyColumn!;
                    int keyIdx1 = XqlSheet.FindKeyColumnIndex(headers, keyName);
                    if (keyIdx1 <= 0) keyIdx1 = 1;

                    int firstDataRow = header.Value.Row + 1;
                    int lastDataRow = XqlCommon.GetLastDataRowUnified(wsW.Value, header.Value, firstDataRow, headers.Count);
                    if (lastDataRow < firstDataRow)
                    {
                        // 동형 익명 객체 재생성(컴파일 안전)
                        return new
                        {
                            SheetName = wsW.Value.Name,
                            TableName = (string.IsNullOrWhiteSpace(sm.TableName) ? wsW.Value.Name : sm.TableName!),
                            KeyName = keyName,
                            FirstDataRow = ret.FirstDataRow,
                            KeyAbsCol = ret.KeyAbsCol,
                            Rows = ret.Rows,
                            TempRowToExcelRow = ret.TempRowToExcelRow,
                        };
                    }

                    var rows = new List<Dictionary<string, object?>>();
                    var map = new Dictionary<string, int>(StringComparer.Ordinal);

                    for (int r = firstDataRow; r <= lastDataRow; r++)
                    {
                        object? idVal = GetCell(wsW.Value, r, header.Value.Column + keyIdx1 - 1);
                        string idStr = XqlCommon.Canonicalize(idVal) ?? "";

                        var obj = new Dictionary<string, object?>(StringComparer.Ordinal);
                        for (int i = 0; i < headers.Count; i++)
                        {
                            var col = headers[i];
                            if (string.IsNullOrWhiteSpace(col)) continue;
                            if (string.Equals(col, keyName, StringComparison.OrdinalIgnoreCase)) continue;
                            object? v = GetCell(wsW.Value, r, header.Value.Column + i);
                            obj[col] = v is DateTime dt ? dt : v;
                        }

                        if (!string.IsNullOrWhiteSpace(idStr))
                        {
                            obj[keyName] = idStr;
                            rows.Add(obj);
                        }
                        else
                        {
                            string clientRowKey = r.ToString();
                            obj["__row"] = clientRowKey;
                            map[clientRowKey] = r;
                            rows.Add(obj);
                        }
                    }

                    int keyAbsCol = header.Value.Column + keyIdx1 - 1;

                    return new
                    {
                        SheetName = wsW.Value.Name,
                        TableName = string.IsNullOrWhiteSpace(sm.TableName) ? wsW.Value.Name : sm.TableName!,
                        KeyName = keyName,
                        FirstDataRow = firstDataRow,
                        KeyAbsCol = keyAbsCol,
                        Rows = rows,
                        TempRowToExcelRow = map,
                    };
                }).ConfigureAwait(false);

                if (string.IsNullOrEmpty(snapshot.SheetName) || snapshot.Rows.Count == 0)
                    return;

                // (D) 서버 호출 (비-COM)
                if (XqlAddIn.Backend is IXqlBackend be)
                {
                    var resp = await be.UpsertRows(snapshot.TableName, snapshot.Rows).ConfigureAwait(false);
                    if (resp?.Errors is { Count: > 0 })
                        XqlLog.Warn("Commit errors (upsertRows): " + string.Join("; ", resp.Errors));

                    // (E) Assigned → Excel 스레드에서 반영
                    if (resp?.Assigned is { Count: > 0 } && snapshot.TempRowToExcelRow.Count > 0)
                    {
                        await OnExcelThreadAsync(() =>
                        {
                            var app = ExcelDnaUtil.Application as Excel.Application;
                            using var wsW = SmartCom<Excel.Worksheet>.Wrap(
                                XqlSheet.FindWorksheetByTable(app!, snapshot.TableName, out _)
                                ?? XqlSheet.FindWorksheet(app!, snapshot.SheetName));
                            if (wsW?.Value == null) return 0;

                            foreach (var a in resp.Assigned)
                            {
                                if (a == null || string.IsNullOrWhiteSpace(a.NewId) || string.IsNullOrWhiteSpace(a.TempRowKey))
                                    continue;
                                if (!snapshot.TempRowToExcelRow.TryGetValue(a.TempRowKey!, out var rowIdx))
                                    continue;

                                using var keyCell = SmartCom<Excel.Range>.Acquire(
                                    () => (Excel.Range)wsW.Value!.Cells[rowIdx, snapshot.KeyAbsCol]);

                                try { if (keyCell != null) keyCell.Value!.Value2 = a.NewId; }
                                catch { try { if (keyCell != null) keyCell.Value!.Value2 = a.NewId; } catch { } }
                            }
                            return 0;
                        }).ConfigureAwait(false);
                    }
                }

                // (F) 최신 반영을 위해 Pull (증분)
#pragma warning disable CS4014
                _sync.PullSince(null);
#pragma warning restore CS4014

                // (G) 동시성으로 잠깐 스키마가 어긋났을 수 있으니 보정
                await EnsureActiveSheetSchema().ConfigureAwait(false);
            }
            catch (Exception ex)
            {
                XqlLog.Warn("CommitSmart failed: " + ex.Message);
            }
        }

        public async void Cmd_PullOnly()
        {
            try { await _sync.PullSince(null); }
            catch (Exception ex) { XqlLog.Warn("PullOnly failed: " + ex.Message); }
        }

        public void Cmd_RecoverFromExcel() { var _ = _backup.RecoverFromExcel(); }

        private void App_WorkbookOpen(Excel.Workbook wb)
        {
            try
            {
                if (wb != null)
                {
                    _sync.InitPersistentState(wb.FullName, XqlConfig.Project);
                    SnapshotSheetNames(wb);
                }
            }
            catch { }
        }

        private void App_WorkbookBeforeClose(Excel.Workbook wb, ref bool Cancel)
        {
            // 협업 락 해제
            var _ = _collab.ReleaseByMe();

            // ★ 닫기 직전 보류된 Rename/Drop 최종 플러시(누락 방지)
            try
            {
                if (XqlAddIn.Backend is IXqlBackend be)
                {
                    FlushPendingTableOpsSync(be, timeoutMs: 3000);
                }
            }
            catch { /* ignore */ }

            try { _sync.Stop(); } catch { }
        }

        // ────────────────────────────────────────────────────────────────────
        // 시트 삭제/이름변경 감지
        // ────────────────────────────────────────────────────────────────────
        private void App_WorkbookNewSheet(Excel.Workbook Wb, object Sh)
        {
            try
            {
                var ws = Sh as Excel.Worksheet; if (ws == null) return;
                var key = MakeWsKey(ws);
                if (!string.IsNullOrEmpty(key))
                    _knownSheetNames[key] = ws.Name ?? "";
            }
            catch { }
        }

        private void App_SheetActivate(object Sh)
        {
            try
            {
                var ws = Sh as Excel.Worksheet; if (ws == null) return;
                CheckAndHandleRename(ws);
            }
            catch { }
        }

        private void App_SheetBeforeDelete(object Sh)
        {
            try
            {
                var ws = Sh as Excel.Worksheet;
                if (ws == null) return;

                // 내부 관리 시트(.xql_*)는 서버와 동기화하지 않음
                var sheetName = ws.Name ?? "";
                if (sheetName.StartsWith(".", StringComparison.Ordinal)) return;

                // 삭제 직전 테이블명 확정
                string table;
                if (XqlSheet.TryResolveTableName(ws, out var tbl) && !string.IsNullOrWhiteSpace(tbl))
                    table = tbl!;
                else
                {
                    var sm = _sheet.GetOrCreateSheet(sheetName);
                    table = string.IsNullOrWhiteSpace(sm.TableName) ? sheetName : sm.TableName!;
                }

                // 로컬 추적 캐시에서 제거
                var key = MakeKey(SafeWorkbookFullName(ws), SafeCodeName(ws));
                if (!string.IsNullOrEmpty(key)) _knownSheetNames.Remove(key!);

                // 드롭을 큐잉
                EnqueuePendingDrop(table);

                // 활성 시트 변경/포커스 이슈와 무관하게 "즉시" 한 번 플러시 시도 (백그라운드)
                if (XqlAddIn.Backend is IXqlBackend be)
                {
                    _ = Task.Run(async () =>
                                        {
                                            try { await FlushPendingTableOpsAsync(be).ConfigureAwait(false); }
                                            catch { /* ignore */ }
                                        });
                }
            }
            catch { }
        }
        // SelectionChange는 자주 오므로 여기서도 rename 검사(안전망)
        private void App_SheetSelectionChange(object Sh, Excel.Range Target)
        {
            try
            {
                var ws = Sh as Excel.Worksheet; if (ws == null) return;

                // 협업 선택 전송
                string sheet = ws.Name;
                string cell = Target?.Address[false, false] ?? "";
                XqlAddIn.Collab?.SelectionChanged(sheet, cell);

                // 이름 변경 체크
                CheckAndHandleRename(ws);
            }
            catch { }
        }

        // 실제 rename 감지/처리(큐 적재만)
        private void CheckAndHandleRename(Excel.Worksheet ws)
        {
            try
            {
                string wbFull = SafeWorkbookFullName(ws);
                string code = SafeCodeName(ws);
                string currName = ws.Name ?? "";
                if (string.IsNullOrWhiteSpace(wbFull) || string.IsNullOrWhiteSpace(code)) return;
                if (currName.StartsWith(".", StringComparison.Ordinal)) return; // 내부 시트 무시

                var key = MakeKey(wbFull, code);

                // 최초 관측이면 캐시만 세팅
                if (!_knownSheetNames.TryGetValue(key, out var prevName))
                {
                    _knownSheetNames[key] = currName;
                    return;
                }

                if (string.Equals(prevName, currName, StringComparison.Ordinal))
                    return; // 변경 없음

                // 실제 이름 변경 발생
                var sm = _sheet.GetOrCreateSheet(prevName);
                string tableOld = string.IsNullOrWhiteSpace(sm.TableName) ? prevName : sm.TableName!;
                string tableNew = currName;

                // 메타 갱신(로컬 즉시)
                sm.TableName = tableNew;
                _knownSheetNames[key] = currName;

                // ★ 즉시 서버 rename 대신 대기열에 적재(중복/상충 제거)
                EnqueuePendingRename(tableOld, tableNew);
            }
            catch { }
        }

        private static string MakeWsKey(Excel.Worksheet ws)
            => MakeKey(SafeWorkbookFullName(ws), SafeCodeName(ws));

        private static string MakeKey(string wbFull, string codeName)
            => $"{wbFull}|{codeName}";

        private static string SafeWorkbookFullName(Excel.Worksheet ws)
        {
            try { return ((Excel.Workbook)ws.Parent).FullName ?? ""; } catch { return ""; }
        }

        private static string SafeCodeName(Excel.Worksheet ws)
        {
            try { return ws.CodeName ?? ""; } catch { return ""; }
        }

        private void SnapshotSheetNames(Excel.Workbook? wb)
        {
            try
            {
                if (wb == null) return;
                foreach (Excel.Worksheet ws in wb.Worksheets)
                {
                    try
                    {
                        var key = MakeWsKey(ws);
                        if (!string.IsNullOrEmpty(key))
                            _knownSheetNames[key] = ws.Name ?? "";
                    }
                    catch { }
                }
            }
            catch { }
        }

        // ── 커밋 시 Rename/Drop 대기열 처리
        private async Task FlushPendingTableOpsAsync(IXqlBackend be)
        {
            List<PendingOp> batch;
            lock (_opsLock)
            {
                if (_pendingOps.Count == 0) return;
                batch = new List<PendingOp>(_pendingOps);
                _pendingOps.Clear();
            }

            foreach (var op in batch)
            {
                try
                {
                    if (op.Kind == PendingKind.Drop)
                    {
                        var ok = await be.TryDropTable(op.TableOld).ConfigureAwait(false);
                        if (!ok) XqlLog.Warn($"dropTable failed (pending): {op.TableOld}");
                    }
                    else if (op.Kind == PendingKind.Rename && !string.IsNullOrWhiteSpace(op.TableNew))
                    {
                        var ok = await be.TryRenameTable(op.TableOld, op.TableNew!).ConfigureAwait(false);
                        if (!ok) XqlLog.Warn($"renameTable failed (pending): {op.TableOld} -> {op.TableNew}");
                        else
                        {
                            try { XqlSheetView.RegisterTableSheet(op.TableNew!, op.TableNew!); } catch { }
                        }
                    }
                }
                catch (Exception ex)
                {
                    XqlLog.Warn($"pending op error [{op.Kind}] {op.TableOld}->{op.TableNew}: {ex.Message}");
                }
            }
        }

        // 워크북 종료 직전 동기 flush (타임아웃 방지용)
        private void FlushPendingTableOpsSync(IXqlBackend be, int timeoutMs)
        {
            try
            {
                var t = FlushPendingTableOpsAsync(be);
                t.Wait(Math.Max(500, timeoutMs));
            }
            catch { /* swallow */ }
        }

        // ── 대기열 적재 헬퍼(중복/상충 제거)
        private void EnqueuePendingDrop(string table)
        {
            if (string.IsNullOrWhiteSpace(table)) return;
            lock (_opsLock)
            {
                // 이미 같은 테이블에 대한 Drop이 있으면 무시
                if (_pendingOps.Any(p => p.Kind == PendingKind.Drop && string.Equals(p.TableOld, table, StringComparison.Ordinal)))
                    return;

                // 같은 테이블Old를 대상으로 한 Rename이 있었다면 → 최종적으로 Drop만 남기고 Rename 제거
                _pendingOps.RemoveAll(p => p.Kind == PendingKind.Rename && string.Equals(p.TableOld, table, StringComparison.Ordinal));

                _pendingOps.Add(new PendingOp { Kind = PendingKind.Drop, TableOld = table });
            }
            try { RequestReevalCommit?.Invoke(); } catch { }
        }

        private void EnqueuePendingRename(string oldName, string newName)
        {
            if (string.IsNullOrWhiteSpace(oldName) || string.IsNullOrWhiteSpace(newName)) return;
            if (string.Equals(oldName, newName, StringComparison.Ordinal)) return;

            lock (_opsLock)
            {
                // 이미 동일한 rename이 있다면 스킵
                if (_pendingOps.Any(p => p.Kind == PendingKind.Rename
                                          && string.Equals(p.TableOld, oldName, StringComparison.Ordinal)
                                          && string.Equals(p.TableNew, newName, StringComparison.Ordinal)))
                    return;

                // oldName에 대한 Drop이 큐에 있으면: Drop 우선이므로 rename 무시
                if (_pendingOps.Any(p => p.Kind == PendingKind.Drop && string.Equals(p.TableOld, oldName, StringComparison.Ordinal)))
                    return;

                // 연쇄 rename 압축: (A->B) 후 (B->C) 들어오면 (A->C)로 병합
                var idx = _pendingOps.FindIndex(p => p.Kind == PendingKind.Rename && string.Equals(p.TableOld, oldName, StringComparison.Ordinal));
                if (idx >= 0)
                {
                    _pendingOps[idx].TableNew = newName;
                }
                else
                {
                    _pendingOps.Add(new PendingOp { Kind = PendingKind.Rename, TableOld = oldName, TableNew = newName });
                }
            }
            try { RequestReevalCommit?.Invoke(); } catch { }
        }

        // ────────────────────────────────────────────────────────────────────
        // 이하 변경 없음(핵심 변경은 위의 삭제/rename 큐 + 플러시 + 커밋 순서)
        // 헤더/데이터 범위 해석, OnChange 편집전송, 스키마 보정 등은 기존 그대로 유지
        // ────────────────────────────────────────────────────────────────────

        private static (Excel.Range? header, Excel.Range? data, Excel.ListObject? lo) ResolveHeaderAndData(Excel.Worksheet sh)
        {
            var header = XqlSheetView.ResolveHeader(sh, null, XqlAddIn.Sheet!)
                         ?? (XqlSheet.TryGetHeaderMarker(sh, out var mk) ? mk : XqlSheet.GetHeaderRange(sh));
            if (header == null) return (null, null, null);

            var lo = XqlSheet.FindListObjectContaining(sh, header);
            if (lo?.DataBodyRange != null) return (header, lo.DataBodyRange, lo);

            using var first = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)header.Offset[1, 0]);
            using var last = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)sh.Cells[sh.Rows.Count, header.Column + header.Columns.Count - 1]);
            var data = sh.Range[first.Value, last.Value];
            return (header, data, lo);
        }

        private void App_SheetChange(object Sh, Excel.Range target)
        {
            try
            {
                var sh = Sh as Excel.Worksheet; if (sh == null) return;

                var sm = _sheet.GetOrCreateSheet(sh.Name);
                var (header, data, lo) = ResolveHeaderAndData(sh);
                if (header == null || data == null) return;

                using (var hitHeader = SmartCom<Excel.Range>.Wrap(SafeIntersect(sh.Application, target, header)))
                {
                    if (hitHeader?.Value != null)
                    {
                        XqlSheetView.InvalidateHeaderCache(sh.Name);
                        try { SchemaChanged?.Invoke(); } catch { }
                        try { RequestReevalCommit?.Invoke(); } catch { }
                        return;
                    }
                }

                using var intersect = SmartCom<Excel.Range>.Wrap(SafeIntersect(sh.Application, target, data));
                if (intersect?.Value == null) return;

                var table = string.IsNullOrWhiteSpace(sm.TableName) ? sh.Name : sm.TableName!;
                var keyColName = string.IsNullOrWhiteSpace(sm.KeyColumn) ? "id" : sm.KeyColumn!;

                using var areas = SmartCom<Excel.Range>.Wrap(intersect.Value.Areas);
                int areaCount = areas?.Value?.Count ?? 0;
                for (int ai = 1; ai <= areaCount; ai++)
                {
                    using var area = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)areas!.Value![ai]);
                    if (area?.Value == null) continue;

                    foreach (Excel.Range rawCell in area.Value.Cells)
                    {
                        using var cell = SmartCom<Excel.Range>.Wrap(rawCell);
                        using var hdrCell = SmartCom<Excel.Range>.Acquire(() =>
                        {
                            int hdrIdx = cell!.Value!.Column - header!.Column + 1;
                            if (hdrIdx < 1 || hdrIdx > header!.Columns.Count) return null;
                            return (Excel.Range)header!.Cells[1, hdrIdx];
                        });

                        if (hdrCell?.Value == null) continue;

                        string? colName = (hdrCell.Value.Value2 as string)?.Trim();
                        if (string.IsNullOrWhiteSpace(colName))
                            colName = XqlCommon.ColumnIndexToLetter(hdrCell.Value.Column);

                        int keyAbsCol = XqlSheet.FindKeyColumnAbsolute(header, sm.KeyColumn);

                        using var keyCell = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)sh.Cells[cell!.Value!.Row, keyAbsCol]);
                        string? rowKey = keyCell?.Value?.Value2?.ToString();

                        object? value = cell?.Value?.Value2;
                        _sync.EnqueueIfChanged(table, rowKey!, colName!, value);
                    }
                }
            }
            catch (Exception ex)
            {
                XqlLog.Warn("OnWorksheetChange: " + ex.Message);
            }
        }

        private static Excel.Range? SafeIntersect(Excel.Application app, Excel.Range a, Excel.Range b)
        { try { return app.Intersect(a, b) as Excel.Range; } catch { return null; } }

        private async Task EnsureActiveSheetSchema()
        {
            if (XqlAddIn.Backend is not IXqlBackend be) return;

            var snap = await XqlCommon.OnExcelThreadAsync(() =>
            {
                var result = new SchemaSnapshot();
                var app = ExcelDnaUtil.Application as Excel.Application;
                if (app == null) return result;

                using var ws = SmartCom<Excel.Worksheet>.Wrap(app.ActiveSheet as Excel.Worksheet);
                if (ws?.Value == null) return result;

                var sm = _sheet.GetOrCreateSheet(ws.Value.Name);

                var (hdr, names0) = XqlSheet.GetHeaderAndNames(ws.Value);
                using var header = SmartCom<Excel.Range>.Wrap(hdr);
                if (header?.Value == null || names0 is not { Count: > 0 }) return result;

                var normalizedHeader = NormalizeHeaderNamesWithLetters(header.Value, names0);

                _sheet.EnsureColumns(ws.Value.Name, normalizedHeader);

                result.SheetName = ws.Value.Name;
                result.Table = string.IsNullOrWhiteSpace(sm.TableName) ? ws.Value.Name : sm.TableName!;
                result.Key = string.IsNullOrWhiteSpace(sm.KeyColumn) ? "id" : sm.KeyColumn!;
                result.HeaderNames = normalizedHeader;
                result.Meta = sm;
                result.HasHeader = true;
                return result;
            });

            if (!snap.HasHeader) return;

            await be.TryCreateTable(snap.Table!, snap.Key!).ConfigureAwait(false);
            XqlSheetView.InvalidateHeaderCache(snap.SheetName!);

            var serverCols = await be.GetTableColumns(snap.Table!).ConfigureAwait(false);
            var serverSet = new HashSet<string>(serverCols.Select(c => c.name), StringComparer.OrdinalIgnoreCase);

            var renames = InferRenamesByIndex(serverCols, snap.HeaderNames!);
            if (renames.Count > 0)
            {
                try { await be.TryRenameColumns(snap.Table!, renames).ConfigureAwait(false); }
                catch (Exception ex) { XqlLog.Warn("RenameColumns skipped: " + ex.Message); }
                finally
                {
                    serverCols = await be.GetTableColumns(snap.Table!).ConfigureAwait(false);
                    serverSet = new HashSet<string>(serverCols.Select(c => c.name), StringComparer.OrdinalIgnoreCase);
                    XqlSheetView.InvalidateHeaderCache(snap.SheetName!);
                }
            }

            var desired = BuildDesiredColumnSpec(snap.Meta!, snap.HeaderNames!);
            var alters = InferAlters(serverCols, desired);
            if (alters.Count > 0)
            {
                try { await be.TryAlterColumns(snap.Table!, alters).ConfigureAwait(false); }
                catch (Exception ex) { XqlLog.Warn("AlterColumns skipped: " + ex.Message); }
            }

            var addTargets = snap.HeaderNames!
                .Where(n => !string.IsNullOrWhiteSpace(n))
                .Where(n => !serverSet.Contains(n))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();

            if (addTargets.Count > 0)
            {
                var defs = addTargets.Select(name =>
                {
                    if (!snap.Meta!.Columns.TryGetValue(name, out var ct))
                    {
                        ct = new XqlSheet.ColumnType { Kind = XqlSheet.ColumnKind.Text, Nullable = true };
                        snap.Meta!.SetColumn(name, ct);
                    }
                    return new ColumnDef
                    {
                        Name = name,
                        Kind = ct.Kind switch
                        {
                            XqlSheet.ColumnKind.Int => "integer",
                            XqlSheet.ColumnKind.Real => "real",
                            XqlSheet.ColumnKind.Bool => "bool",
                            XqlSheet.ColumnKind.Date => "integer",
                            XqlSheet.ColumnKind.Json => "json",
                            _ => "text"
                        },
                        NotNull = !ct.Nullable,
                        Check = null
                    };
                }).ToList();

                try { await be.TryAddColumns(snap.Table!, defs).ConfigureAwait(false); }
                catch (Exception ex) { XqlLog.Warn("AddColumns skipped: " + ex.Message); }
                finally { XqlSheetView.InvalidateHeaderCache(snap.SheetName!); }
            }

            {
                var metaCols = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { snap.Key!, "row_version", "updated_at", "deleted" };
                var headerSet = new HashSet<string>(snap.HeaderNames!, StringComparer.OrdinalIgnoreCase);

                var drop = serverCols
                    .Where(c => !c.pk && !metaCols.Contains(c.name))
                    .Select(c => c.name?.Trim() ?? "")
                    .Where(n => n.Length > 0)
                    .Where(n => !headerSet.Contains(n))
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .ToList();

                if (drop.Count > 0)
                {
                    try { await be.TryDropColumns(snap.Table!, drop).ConfigureAwait(false); }
                    catch (Exception ex) { XqlLog.Warn("DropColumns skipped: " + ex.Message); }
                    finally { XqlSheetView.InvalidateHeaderCache(snap.SheetName!); }
                }
            }

            try { XqlSheetView.RegisterTableSheet(snap.Table!, snap.SheetName!); } catch { }
        }

        private sealed class SchemaSnapshot
        {
            public bool HasHeader;
            public string? SheetName;
            public string? Table;
            public string? Key;
            public List<string>? HeaderNames;
            public XqlSheet.Meta? Meta;
        }

        private static List<string> NormalizeHeaderNamesWithLetters(Excel.Range header, IList<string> names)
        {
            if (header == null) throw new ArgumentNullException(nameof(header));
            if (names == null) throw new ArgumentNullException(nameof(names));

            var result = new List<string>(names.Count);
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            for (int i = 0; i < names.Count; i++)
            {
                using var cell = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)header.Cells[1, i + 1]);

                try
                {
                    if (cell.Value?.MergeCells is bool m && m)
                    {
                        using var ma = SmartCom<Excel.Range>.Wrap(cell.Value.MergeArea);
                        using var rep = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)ma!.Value!.Cells[1, 1]);
                        if (rep?.Value != null) cell.Detach();
                    }
                }
                catch { }

                string s = (names[i] ?? string.Empty).Trim();

                if (string.IsNullOrWhiteSpace(s))
                {
                    try { s = Convert.ToString(cell.Value?.Text) ?? ""; } catch { }
                    if (string.IsNullOrWhiteSpace(s))
                        try { s = Convert.ToString(cell.Value?.Value2) ?? ""; } catch { }
                    if (string.IsNullOrWhiteSpace(s))
                        if (cell.Value != null) s = XqlCommon.ColumnIndexToLetter(cell.Value.Column);
                }

                if (string.IsNullOrWhiteSpace(s) && cell.Value != null)
                    s = XqlCommon.ColumnIndexToLetter(cell.Value.Column);

                var name = (s ?? "").Trim();
                if (used.Contains(name))
                {
                    int n = 2; string candidate;
                    do { candidate = $"{name}_{n++}"; } while (used.Contains(candidate));
                    name = candidate;
                }

                result.Add(name);
                used.Add(name);
            }

            return result;
        }

        private static List<RenameDef> InferRenamesByIndex(IReadOnlyList<ColumnInfo> serverCols, IList<string> header)
        {
            var renames = new List<RenameDef>();
            if (serverCols.Count == 0 || header.Count == 0) return renames;

            var bizCols = serverCols.Where(c => !c.pk && !IsReserved(c.name)).ToList();
            int lim = Math.Min(bizCols.Count, header.Count);

            for (int i = 0; i < lim; i++)
            {
                var oldName = (bizCols[i].name ?? "").Trim();
                var newName = (header[i] ?? "").Trim();
                if (string.IsNullOrEmpty(oldName) || string.IsNullOrEmpty(newName)) continue;
                if (oldName.Equals(newName, StringComparison.OrdinalIgnoreCase)) continue;
                renames.Add(new RenameDef { From = oldName, To = newName });
            }

            return renames
                .Where(r => !string.IsNullOrWhiteSpace(r.From) && !string.IsNullOrWhiteSpace(r.To)
                         && !r.From.Equals(r.To, StringComparison.OrdinalIgnoreCase))
                .GroupBy(r => (From: r.From.ToLowerInvariant(), To: r.To.ToLowerInvariant()))
                .Select(g => g.First())
                .ToList();
        }

        private static bool IsReserved(string name)
            => string.Equals(name, "row_version", StringComparison.OrdinalIgnoreCase)
            || string.Equals(name, "updated_at", StringComparison.OrdinalIgnoreCase)
            || string.Equals(name, "deleted", StringComparison.OrdinalIgnoreCase);

        private static Dictionary<string, (string Type, bool NotNull, string? Check)> BuildDesiredColumnSpec(XqlSheet.Meta sm, IEnumerable<string> headerNames)
        {
            var result = new Dictionary<string, (string, bool, string?)>(StringComparer.OrdinalIgnoreCase);
            foreach (var n in headerNames)
            {
                if (string.IsNullOrWhiteSpace(n)) continue;
                if (!sm.Columns.TryGetValue(n, out var ct))
                {
                    ct = new XqlSheet.ColumnType { Kind = XqlSheet.ColumnKind.Text, Nullable = true };
                    sm.SetColumn(n, ct);
                }
                string type = ct.Kind switch
                {
                    XqlSheet.ColumnKind.Int => "integer",
                    XqlSheet.ColumnKind.Real => "real",
                    XqlSheet.ColumnKind.Bool => "bool",
                    XqlSheet.ColumnKind.Date => "integer",
                    XqlSheet.ColumnKind.Json => "json",
                    _ => "text"
                };
                bool notNull = !ct.Nullable;
                result[n] = (type, notNull, null);
            }
            return result;
        }

        private static List<AlterDef> InferAlters(IEnumerable<ColumnInfo> serverCols, Dictionary<string, (string Type, bool NotNull, string? Check)> desired)
        {
            var list = new List<AlterDef>();
            foreach (var sc in serverCols)
            {
                if (sc.pk) continue;
                if (IsReserved(sc.name)) continue;
                if (!desired.TryGetValue(sc.name, out var want)) continue;

                var serverType = (sc.type ?? "").Trim();
                var wantType = want.Type.Trim();

                bool typeDiff = !serverType.Equals(wantType, StringComparison.OrdinalIgnoreCase);
                bool nnDiff = sc.notnull != want.NotNull;

                if (typeDiff || nnDiff)
                {
                    list.Add(new AlterDef
                    {
                        Name = sc.name,
                        ToType = typeDiff ? wantType : null,
                        ToNotNull = nnDiff ? want.NotNull : null,
                        ToCheck = null
                    });
                }
            }
            return list;
        }

        private static object? GetCell(Excel.Worksheet w, int row, int col)
        {
            using var c = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)w.Cells[row, col]);
            try { var v = c.Value?.Value2; return v ?? null; } catch { return null; }
        }
    }
}
