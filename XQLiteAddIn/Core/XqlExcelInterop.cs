using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Threading.Tasks;
using static XQLite.AddIn.XqlCommon;
using Excel = Microsoft.Office.Interop.Excel;

namespace XQLite.AddIn
{
    internal sealed class XqlExcelInterop : IDisposable
    {
        private readonly XqlSync _sync;
        private readonly XqlCollab _collab;
        private readonly XqlSheet _sheet;
        private readonly XqlBackup _backup;

        private bool _started;

        // 프로그램적 갱신 시 SheetChange 무시 플래그
        private bool _squelchSheetChange;

        // ─────────────────────────────────────────────
        // 컬럼 DROP 안전장치:
        //
        // - 키: project + workbookPath + tableName
        // - 값: 이 워크북/테이블에서 "한 번이라도 헤더에 등장했던 컬럼 이름들" 집합
        //
        // 정책:
        //   * 서버 컬럼 DROP 은,
        //       1) 현재 헤더에는 없고,
        //       2) 이 세션에서 "헤더에 있었던 적이 있는" 컬럼만 대상으로 한다.
        //
        //   → 어떤 워크북이 처음부터 B 컬럼이 없었다면
        //     그 워크북 때문에 서버의 B 가 삭제될 일은 없다.
        // ─────────────────────────────────────────────
        private static readonly Dictionary<string, HashSet<string>> _seenHeaderColumnsByTable =
            new(StringComparer.OrdinalIgnoreCase);

        // ─────────────────────────────────────────────
        // 초기 풀 타이밍 최적화:
        //
        // - XqlSync.Start() 에서는 더 이상 PullSince(0)를 호출하지 않음.
        // - 대신
        //     * WorkbookOpen / NewWorkbook 시점에 "그 워크북의 ActiveSheet" 기준으로 한 번,
        //     * 이후 SheetActivate 시점에(이미 안 했다면) 한 번
        //   초기 Pull 을 시도한다.
        //
        //   * 키: project + workbookFullName
        //   * 값: 이 워크북에 대해 초기 Pull을 한 번이라도 수행했는지 여부
        //
        //   + 보강:
        //     - 실제 Pull 은 약간 딜레이 후,
        //       아직도 동일 워크북/시트 위에 있을 때만 PullSince(null)를 수행.
        // ─────────────────────────────────────────────
        private static readonly HashSet<string> _initialPullDoneForWorkbook =
            new(StringComparer.OrdinalIgnoreCase);
        private static readonly object _initialPullLock = new();

        public static event System.Action? SchemaChanged;
        public static event System.Action? RequestReevalSync;
        // 선택 셀/시트 변경 시 리본 헤더 UI 재평가용 이벤트
        public static event System.Action? RequestReevalHeaderUi;

        public XqlExcelInterop(XqlSync sync, XqlCollab collab, XqlSheet sheet, XqlBackup backup)
        {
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
                using var wb = SmartCom<Excel.Workbook>.Wrap(XqlAddIn.App!.ActiveWorkbook);
                var full = wb?.Value?.FullName;
                if (!string.IsNullOrEmpty(full))
                    _sync.InitPersistentState(full!, XqlConfig.Project);
            }
            catch { }

            try { XqlAddIn.App!.EnableEvents = true; } catch { }

            // 자동 푸시/풀 타이머 및 구독 활성화
            try { _sync.Start(); } catch { }

            var events = (Excel.AppEvents_Event)XqlAddIn.App!;

            events.SheetChange += App_SheetChange;
            events.SheetActivate += App_SheetActivate;
            events.SheetTableUpdate += App_SheetTableUpdate;
            events.SheetSelectionChange += App_SheetSelectionChange;

            events.NewWorkbook += App_NewWorkbook;
            events.WorkbookOpen += App_WorkbookOpen;
            events.WorkbookBeforeClose += App_WorkbookBeforeClose;
            events.WorkbookBeforeSave += App_WorkbookBeforeSave;
            events.WorkbookNewSheet += App_WorkbookNewSheet;

            events.SheetBeforeDelete += App_SheetBeforeDelete;
        }

        public void Stop()
        {
            if (!_started) return;
            _started = false;
            try
            {
                var events = (Excel.AppEvents_Event)XqlAddIn.App!;

                events.SheetChange -= App_SheetChange;
                events.SheetActivate -= App_SheetActivate;
                events.SheetTableUpdate -= App_SheetTableUpdate;
                events.SheetSelectionChange -= App_SheetSelectionChange;

                events.NewWorkbook -= App_NewWorkbook;
                events.WorkbookOpen -= App_WorkbookOpen;
                events.WorkbookBeforeClose -= App_WorkbookBeforeClose;
                events.WorkbookBeforeSave -= App_WorkbookBeforeSave;
                events.WorkbookNewSheet -= App_WorkbookNewSheet;

                events.SheetBeforeDelete -= App_SheetBeforeDelete;
            }
            catch { }
        }

        public void Dispose() => Stop();

        // ===== Commit: Task 래핑 (async void 지양)
        public void Cmd_CommitSync() => _ = Cmd_CommitSyncAsync();

        public async Task Cmd_CommitSyncAsync()
        {
            // 0) 먼저 프로그레시브 링 띄우기 (Excel UI 스레드에서)
            await OnExcelThreadAsync(() =>
            {
                XqlSyncProgressForm.ShowSingleton();
                return 0;
            }).ConfigureAwait(false);

            try
            {
                var renamePairs = new List<(string oldTable, string newTable, string sheetName)>();

                // (A) 워크북 전체 시트에서 테이블명/시트명 차이 감지
                await OnExcelThreadAsync(() =>
                {
                    using var wbW = SmartCom<Excel.Workbook>.Wrap(XqlAddIn.App!.ActiveWorkbook);
                    var wb = wbW?.Value;
                    if (wb == null) return 0;

                    foreach (Excel.Worksheet ws in wb.Worksheets)
                    {
                        try
                        {
                            var sheetNameNow = ws.Name ?? "";
                            if (sheetNameNow.StartsWith(".", StringComparison.Ordinal)) continue;

                            var sm = _sheet.GetOrCreateSheet(sheetNameNow);

                            if (string.IsNullOrWhiteSpace(sm.TableName))
                            {
                                if (XqlSheet.TryResolveTableName(ws, out var canonical) && !string.IsNullOrWhiteSpace(canonical))
                                    sm.TableName = canonical!;
                                else
                                    sm.TableName = sheetNameNow;
                            }

                            if (!string.Equals(sm.TableName, sheetNameNow, StringComparison.Ordinal))
                                renamePairs.Add((sm.TableName, sheetNameNow, sheetNameNow));
                        }
                        catch { }
                    }
                    return 0;
                }).ConfigureAwait(false);

                // (B) 스키마 정합성 확보 (테이블 생성/추가/ALTER, DROP 은 매우 보수적으로)
                await EnsureActiveSheetSchema().ConfigureAwait(false);

                // (C) 신규행 스냅샷 (id 비어있는 행만 UpsertRows로 처리)
                var snapshot = await OnExcelThreadAsync(() =>
                {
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

                    using var wsW = SmartCom<Excel.Worksheet>.Wrap(XqlAddIn.App!.ActiveSheet as Excel.Worksheet);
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

                    string resolvedTable = ResolveTableNameLocal(wsW.Value, sm);

                    if (lastDataRow < firstDataRow)
                    {
                        return new
                        {
                            SheetName = wsW.Value.Name,
                            TableName = resolvedTable,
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

                        // 신규행만 커밋
                        if (string.IsNullOrWhiteSpace(idStr))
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
                        TableName = resolvedTable,
                        KeyName = keyName,
                        FirstDataRow = firstDataRow,
                        KeyAbsCol = keyAbsCol,
                        Rows = rows,
                        TempRowToExcelRow = map,
                    };
                }).ConfigureAwait(false);

                // (D) 신규행 UpsertRows
                if (!string.IsNullOrEmpty(snapshot.SheetName) && snapshot.Rows.Count > 0)
                {
                    if (XqlAddIn.Backend is IXqlBackend beUpsert)
                    {
                        var resp = await beUpsert.UpsertRows(snapshot.TableName, snapshot.Rows).ConfigureAwait(false);
                        if (resp?.Errors is { Count: > 0 })
                            XqlLog.Warn("Commit errors (upsertRows): " + string.Join("; ", resp.Errors));

                        // ID 배정 결과를 Excel에 반영(id 컬럼만)
                        if (resp?.Assigned is { Count: > 0 } && snapshot.TempRowToExcelRow.Count > 0)
                        {
                            await OnExcelThreadAsync(() =>
                            {
                                using var wsW = SmartCom<Excel.Worksheet>.Wrap(
                                    XqlSheet.FindWorksheetByTable(snapshot.TableName, out _)
                                    ?? XqlSheet.FindWorksheet(snapshot.SheetName));
                                if (wsW?.Value == null) return 0;

                                var app = XqlAddIn.App;
                                bool prevEnable = true;
                                try { prevEnable = app!.EnableEvents; } catch { }
                                try
                                {
                                    _squelchSheetChange = true;
                                    try { app!.EnableEvents = false; } catch { }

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
                                }
                                finally
                                {
                                    try { app!.EnableEvents = prevEnable; } catch { }
                                    _squelchSheetChange = false;
                                }
                                return 0;
                            }).ConfigureAwait(false);
                        }
                    }
                }

                // (E) 테이블 이름 변경 처리
                if (renamePairs.Count > 0 && XqlAddIn.Backend is IXqlBackend beRename)
                {
                    string project = XqlConfig.Project ?? "default";

                    foreach (var (oldTable, newTable, sheetName) in renamePairs)
                    {
                        try
                        {
                            bool ok = await beRename.TryRenameTable(oldTable, newTable).ConfigureAwait(false);
                            if (ok)
                            {
                                _sheet.OnServerRenameSuccess(sheetName, oldTable, newTable);
                            }
                            else
                            {
                                EnqueuePendingRenameProjectAware(project, oldTable, newTable);
                            }
                        }
                        catch
                        {
                            EnqueuePendingRenameProjectAware(project, oldTable, newTable);
                        }
                    }
                }

                // (F) 펜딩 셀 변경(기존 행 수정분) 즉시 플러시
                await _sync.FlushAllPendingsNowAsync(processTableOpsFirst: true).ConfigureAwait(false);

                // 최신 데이터 Pull (per-table max_row_version 기반 게이팅은 XqlSync 안에서 처리)
                {
                    var _ = _sync.PullSince(null);
                }

                // Pull 이후 한 번 더 스키마 정합성 확인 (이때도 DROP 은 보수적으로 동작)
                await EnsureActiveSheetSchema().ConfigureAwait(false);
            }
            catch (Exception ex)
            {
                XqlLog.Warn("CommitSmart failed: " + ex.Message);
            }
            finally
            {
                // UI에서 링 내려주기
                try
                {
                    await OnExcelThreadAsync(() =>
                    {
                        XqlSyncProgressForm.HideSingleton();
                        return 0;
                    }).ConfigureAwait(false);
                }
                catch
                {
                    // 무시
                }
            }
        }

        public async void Cmd_PullOnly()
        {
            try { await _sync.PullSince(null); }
            catch (Exception ex) { XqlLog.Warn("PullOnly failed: " + ex.Message); }
        }

        public void Cmd_RecoverFromExcel() { var _ = _backup.RecoverFromExcel(); }

        // ────────────────────────────────
        // Lock / Unlock Commands
        // ────────────────────────────────

        // 현재 선택 영역 잠금 (셀 단위)
        public void Cmd_LockSelection()
        {
            _ = Cmd_LockSelectionAsync(false);
        }

        // 현재 선택 영역 열 단위 잠금 (컬럼 전체 잠금)
        public void Cmd_LockSelectionColumns()
        {
            _ = Cmd_LockSelectionAsync(true);
        }

        // 현재 선택 영역 잠금 해제 (내가 가진 잠금 중, 이 Selection에 해당하는 것만 해제)
        public void Cmd_UnlockSelection()
        {
            _collab.ReleaseSelection().ConfigureAwait(false);
        }

        // 내가 가진 모든 잠금 해제 (Unlock My Locks)
        public void Cmd_UnlockMyLocks()
        {
            _collab.UnlockMyLocks().ConfigureAwait(false);
        }

        private async Task Cmd_LockSelectionAsync(bool wholeColumn)
        {
            try
            {
                await _collab.AcquireCurrent(wholeColumn).ConfigureAwait(false);
            }
            catch (Exception ex)
            {
                XqlLog.Warn("Cmd_LockSelection failed: " + ex.Message);
            }
        }

        // ────────────────────────────────
        // Excel 이벤트 핸들러
        // ────────────────────────────────

        private void App_NewWorkbook(Excel.Workbook wb)
        {
            // 새 통합문서도 기존 통합문서와 동일하게 처리
            App_WorkbookOpen(wb);
        }

        private void App_WorkbookOpen(Excel.Workbook wb)
        {
            try
            {
                if (wb != null)
                {
                    _sync.InitPersistentState(wb.FullName, XqlConfig.Project);

                    // 🔹 XQLite 시트들에 대해 UserInterfaceOnly 보호 재적용
                    foreach (Excel.Worksheet ws in wb.Worksheets)
                    {
                        try
                        {
                            if (!XqlSheet.TryGetHeaderMarker(ws, out var hdr) || hdr == null)
                                continue; // XQLite 헤더 없는 시트 → 건들지 않음

                            var sm = XqlAddIn.Sheet?.GetOrCreateSheet(ws.Name);
                            if (sm == null) continue;

                            // 이 함수 안에서 Unprotect 후,
                            // 헤더/ID 잠금 + Protect(UserInterfaceOnly: true)를 다시 건다.
                            XqlSheetView.ApplyProtectionForHeaderAndIdOnly(ws, hdr, sm);
                        }
                        catch
                        {
                            // 한 시트에서 터져도 다른 시트 처리 계속
                        }
                    }

                    // 워크북이 막 열려서 화면에 올라온 첫 순간에는
                    // SheetActivate 이벤트가 안 들어올 수 있으므로,
                    // 여기서 ActiveSheet 기준으로 초기 Pull 을 한 번 시도한다.
                    try
                    {
                        var activeWs = wb.ActiveSheet as Excel.Worksheet;
                        if (activeWs != null)
                            TryKickoffInitialPullForWorkbookAndSheet(activeWs);
                    }
                    catch { }
                }
            }
            catch { }
        }

        // ─────────────────────────────────────────────────────────────
        // 저장 전 UI 청소 연결
        // ─────────────────────────────────────────────────────────────
        private void App_WorkbookBeforeSave(Excel.Workbook wb, bool SaveAsUI, ref bool Cancel)
        {
            // 1. 펜딩 데이터 플러시
            try
            {
                _sync.FlushAllPendingsNowAsync(processTableOpsFirst: true).GetAwaiter().GetResult();
            }
            catch (Exception ex)
            {
                XqlLog.Warn("FlushPendings failed before save: " + ex.Message);
            }

            // 2. [추가] 저장 전에 락 UI(빗금, 툴팁, 테두리) 제거
            try
            {
                // 화면 갱신 잠시 중단 (속도 향상)
                bool oldUpdating = true;
                try { oldUpdating = XqlAddIn.App!.ScreenUpdating; XqlAddIn.App!.ScreenUpdating = false; } catch { }

                XqlSheetView.RemoveAllLockVisuals(wb);

                try { XqlAddIn.App!.ScreenUpdating = oldUpdating; } catch { }
            }
            catch (Exception ex)
            {
                XqlLog.Error("Critical: Lock UI Cleanup Failed. " + ex.Message);
            }
        }

        private void App_WorkbookBeforeClose(Excel.Workbook wb, ref bool Cancel)
        {
            Debug.WriteLine(string.Format("App_WorkbookBeforeClose: {0}", Cancel));

#if false
            try { _sync.FlushAllPendingsNowAsync(processTableOpsFirst: true).GetAwaiter().GetResult(); } catch { }
#endif
            try { _sync.Stop(); } catch { }
            try { XqlSheet.SaveMetaToActiveWorkbookIfAny(); } catch { }
        }

        private void App_SheetActivate(object Sh)
        {
            Excel.Worksheet? ws = null;
            try
            {
                ws = Sh as Excel.Worksheet;
                if (ws == null) return;
                Debug.WriteLine(string.Format("App_SheetActivate: {0}", ws.Name));
            }
            catch { }

            if (ws != null)
            {
                // 시트가 실제로 화면에 활성화된 시점에서
                // 이 워크북에 대해 한 번만 (딜레이 후) 초기 Pull을 수행한다.
                TryKickoffInitialPullForWorkbookAndSheet(ws);
            }

            // 리본에 씽크 버튼 재평가를 요청합니다.
            try { RequestReevalSync?.Invoke(); } catch { }
        }

        /// <summary>
        /// 특정 워크북/시트에 대해, 프로세스 생애 동안 단 한 번만
        /// (약간의 딜레이 후, 아직도 같은 워크북/시트일 때만) PullSince(null)을 비동기로 호출.
        /// </summary>
        private void TryKickoffInitialPullForWorkbookAndSheet(Excel.Worksheet wsAtActivate)
        {
            try
            {
                // 워크북 추출
                using var wbW = SmartCom<Excel.Workbook>.Wrap(wsAtActivate.Parent as Excel.Workbook);
                var wb = wbW?.Value;
                if (wb == null) return;

                var full = wb.FullName;
                if (string.IsNullOrEmpty(full)) return;

                var proj = XqlConfig.Project ?? "default";
                var wbKey = $"{proj}::{full}";

                lock (_initialPullLock)
                {
                    if (_initialPullDoneForWorkbook.Contains(wbKey))
                        return;

                    _initialPullDoneForWorkbook.Add(wbKey);
                }

                // 호출 시점의 시트 이름 캡처
                var sheetNameAtActivate = wsAtActivate.Name;

                // 딜레이 후, 여전히 같은 워크북/시트 위에 있을 때만 초기 Pull 실행
                _ = Task.Run(async () =>
                {
                    try
                    {
                        await Task.Delay(300).ConfigureAwait(false);

                        bool stillSameSheet = await OnExcelThreadAsync(() =>
                        {
                            using var wbW2 = SmartCom<Excel.Workbook>.Wrap(XqlAddIn.App!.ActiveWorkbook);
                            var wb2 = wbW2?.Value;
                            if (wb2 == null) return false;
                            if (!string.Equals(wb2.FullName, full, StringComparison.OrdinalIgnoreCase))
                                return false;

                            using var wsActiveW = SmartCom<Excel.Worksheet>.Wrap(XqlAddIn.App!.ActiveSheet as Excel.Worksheet);
                            var wsActive = wsActiveW?.Value;
                            if (wsActive == null) return false;

                            return string.Equals(wsActive.Name, sheetNameAtActivate, StringComparison.OrdinalIgnoreCase);
                        }).ConfigureAwait(false);

                        if (!stillSameSheet) return;

                        await _sync.PullSince(null).ConfigureAwait(false);
                    }
                    catch (Exception ex)
                    {
                        XqlLog.Warn("InitialPull (delayed) failed: " + ex.Message);
                    }
                });
            }
            catch
            {
            }
        }

        private void App_WorkbookNewSheet(Excel.Workbook Wb, object Sh)
        {
            // 리본에 씽크 버튼 재평가를 요청합니다.
            try { RequestReevalSync?.Invoke(); } catch { }

            try
            {
                var ws = Sh as Excel.Worksheet; if (ws == null) return;
                Debug.WriteLine(string.Format("App_WorkbookNewSheet: {0}", ws.Name));
            }
            catch { }
        }

        private void App_SheetBeforeDelete(object Sh)
        {
            try
            {
                var ws = Sh as Excel.Worksheet;
                if (ws == null) return;

                var sheetName = ws.Name ?? "";
                if (sheetName.StartsWith(".", StringComparison.Ordinal)) return;

                // 워크북 가져오기
                Excel.Workbook? wb = null;
                try { wb = ws.Parent as Excel.Workbook; } catch { }

                // XqlSheet 쪽 공용 삭제 헬퍼 사용
                XqlAddIn.Sheet?.HandleSheetDeleted(
                    wb!,
                    sheetName,
                    table =>
                    {
                        EnqueuePendingDropProjectAware(XqlConfig.Project ?? "default", table);
                        return true;
                    });

                var _ = _sync.FlushAllPendingsNowAsync(processTableOpsFirst: true);
            }
            catch { }
        }

        private void App_SheetSelectionChange(object Sh, Excel.Range Target)
        {
            try
            {
                Excel.Worksheet? ws = Sh as Excel.Worksheet; if (ws == null) return;
                string sheet = ws.Name;
                string cell = Target?.Address[false, false] ?? "";
                XqlAddIn.Collab?.SelectionChanged(sheet, cell);

                // 선택 셀 변경 시, 리본의 컬럼 타입 메뉴 라벨/Enabled 재평가
                try { RequestReevalHeaderUi?.Invoke(); } catch { }
            }
            catch { }
        }

        private void App_SheetChange(object Sh, Excel.Range target)
        {
            try
            {
                if (_squelchSheetChange) return; // 프로그램적 갱신은 무시

                var sh = Sh as Excel.Worksheet; if (sh == null) return;

                var sm = _sheet.GetOrCreateSheet(sh.Name);
                var (header, data, lo) = ResolveHeaderAndData(sh);
                if (header == null || data == null) return;

                // 1) 헤더 변경이면 스키마 변경 이벤트만 쏘고 종료
                using (var hitHeader = SmartCom<Excel.Range>.Wrap(SafeIntersect(target, header)))
                {
                    if (hitHeader?.Value != null)
                    {
                        XqlSheetView.InvalidateHeaderCache(sh.Name);
                        try { SchemaChanged?.Invoke(); } catch { }
                        try { RequestReevalSync?.Invoke(); } catch { }
                        return;
                    }
                }

                // 2) 데이터 영역과 교집합만 처리
                using var intersect = SmartCom<Excel.Range>.Wrap(SafeIntersect(target, data));
                if (intersect?.Value == null) return;

                // 헤더/메타 기반으로 테이블/키컬럼 결정
                var table = ResolveTableNameLocal(sh, sm);
                var keyColName = string.IsNullOrWhiteSpace(sm.KeyColumn) ? "id" : sm.KeyColumn!;

                // 키 열 절대 인덱스(헤더 범위에서 찾기)
                int keyAbsCol = XqlSheet.FindKeyColumnAbsolute(header, keyColName);
                if (keyAbsCol <= 0) keyAbsCol = header.Column; // 실패 시 첫 열 폴백

                // 변경된 모든 셀을 단순 루프 (Areas 신경쓰지 않고 Cells 열거)
                foreach (Excel.Range rawCell in intersect.Value.Cells)
                {
                    using var cell = SmartCom<Excel.Range>.Wrap(rawCell);
                    if (cell?.Value == null) continue;

                    // 해당 셀에 대응하는 헤더 셀 찾기
                    int hdrIdx = cell.Value.Column - header.Column + 1;
                    if (hdrIdx < 1 || hdrIdx > header.Columns.Count) continue;

                    using var hdrCell = SmartCom<Excel.Range>.Acquire(() =>
                        (Excel.Range)header.Cells[1, hdrIdx]);

                    if (hdrCell?.Value == null) continue;

                    string? colName = (hdrCell.Value.Value2 as string)?.Trim();
                    if (string.IsNullOrWhiteSpace(colName))
                        colName = XqlCommon.ColumnIndexToLetter(hdrCell.Value.Column);

                    if (string.IsNullOrWhiteSpace(colName))
                        continue;

                    // 🔒 키 컬럼(id)은 절대 큐잉하지 않는다 (서버가 배정/관리)
                    if (string.Equals(colName, keyColName, StringComparison.OrdinalIgnoreCase))
                        continue;

                    using var keyCell = SmartCom<Excel.Range>.Acquire(
                        () => (Excel.Range)sh.Cells[cell.Value.Row, keyAbsCol]);

                    // 키 문자열화는 Canonicalize 사용(숫자/텍스트 혼용 안정화)
                    string? rowKey = XqlCommon.Canonicalize(keyCell?.Value?.Value2);

                    // 신규행(키 없음)은 큐잉하지 않는다 → Commit 경로에서 UpsertRows로 처리
                    if (string.IsNullOrWhiteSpace(rowKey))
                        continue;

                    object? value = cell.Value.Value2;
                    _sync.EnqueueIfChanged(table, rowKey!, colName!, value);
                }
            }
            catch (Exception ex)
            {
                XqlLog.Warn("OnWorksheetChange: " + ex.Message);
            }
        }

        private void App_SheetTableUpdate(object Sh, Excel.TableObject Target)
        {
            Debug.WriteLine("TableUpdate");
        }

        private static (Excel.Range? header, Excel.Range? data, Excel.ListObject? lo) ResolveHeaderAndData(Excel.Worksheet sh)
        {
            var header = XqlSheetView.ResolveHeader(sh, null, XqlAddIn.Sheet!)
                         ?? (XqlSheet.TryGetHeaderMarker(sh, out var mk) ? mk : null);
            if (header == null) return (null, null, null);

            var lo = XqlSheet.FindListObjectContaining(sh, header);
            if (lo?.DataBodyRange != null) return (header, lo.DataBodyRange, lo);

            using var first = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)header.Offset[1, 0]);
            using var last = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)sh.Cells[sh.Rows.Count, header.Column + header.Columns.Count - 1]);
            var data = sh.Range[first.Value, last.Value];
            return (header, data, lo);
        }

        private static Excel.Range? SafeIntersect(Excel.Range a, Excel.Range b)
        {
            try { return XqlAddIn.App!.Intersect(a, b) as Excel.Range; }
            catch { return null; }
        }

        // ────────────────────────────────
        // 스키마 정합성 보장
        // ────────────────────────────────

        private async Task EnsureActiveSheetSchema()
        {
            if (XqlAddIn.Backend is not IXqlBackend be) return;

            var snap = await XqlCommon.OnExcelThreadAsync(() =>
            {
                var result = new SchemaSnapshot();

                using var ws = SmartCom<Excel.Worksheet>.Wrap(XqlAddIn.App!.ActiveSheet as Excel.Worksheet);
                if (ws?.Value == null) return result;

                var sm = _sheet.GetOrCreateSheet(ws.Value.Name);

                if (!XqlSheet.TryGetHeaderMarker(ws.Value, out var hdrRange, out var names0))
                    return result;

                if (hdrRange == null || names0 == null) return result;

                using var header = SmartCom<Excel.Range>.Wrap(hdrRange);
                if (header?.Value == null || names0 is not { Count: > 0 }) return result;

                var normalizedHeader = NormalizeHeaderNamesWithLetters(header.Value, names0);

                _sheet.EnsureColumns(ws.Value.Name, normalizedHeader);

                var tableResolved = ResolveTableNameLocal(ws.Value, sm);

                // 워크북 경로 추출
                string? workbookPath = null;
                try
                {
                    var wb = ws.Value.Parent as Excel.Workbook;
                    workbookPath = wb?.FullName;
                }
                catch { }

                result.SheetName = ws.Value.Name;
                result.Table = tableResolved;
                result.Key = string.IsNullOrWhiteSpace(sm.KeyColumn) ? "id" : sm.KeyColumn!;
                result.HeaderNames = normalizedHeader;
                result.Meta = sm;
                result.WorkbookPath = workbookPath;
                result.HasHeader = true;
                return result;
            });

            if (!snap.HasHeader) return;

            // 이 테이블/워크북에 대해 "본 적 있는 헤더 컬럼" 집합 업데이트
            var proj = XqlConfig.Project ?? "default";
            var tableName = snap.Table ?? string.Empty;
            var tableScopeKey = MakeTableScopeKey(proj, snap.WorkbookPath, tableName);

            lock (_seenHeaderColumnsByTable)
            {
                if (!_seenHeaderColumnsByTable.TryGetValue(tableScopeKey, out var seen))
                {
                    seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    _seenHeaderColumnsByTable[tableScopeKey] = seen;
                }

                foreach (var n in snap.HeaderNames!)
                {
                    var col = (n ?? "").Trim();
                    if (col.Length == 0) continue;
                    seen.Add(col);
                }
            }

            await be.TryCreateTable(snap.Table!, snap.Key!).ConfigureAwait(false);
            XqlSheetView.InvalidateHeaderCache(snap.SheetName!);

            var serverCols = await be.GetTableColumns(snap.Table!).ConfigureAwait(false);
            var serverSet = new HashSet<string>(serverCols.Select(c => c.name), StringComparer.OrdinalIgnoreCase);

            var renames = InferRenamesByIndex(serverCols, snap.HeaderNames!, snap.Meta!);
            if (renames.Count > 0)
            {
                try
                {
                    await be.TryRenameColumns(snap.Table!, renames).ConfigureAwait(false);

                    // 메타 컬럼 키도 from → to 로 맞춰준다
                    foreach (var r in renames)
                    {
                        if (snap.Meta!.Columns.TryGetValue(r.From, out var ct))
                        {
                            snap.Meta.Columns.Remove(r.From);
                            snap.Meta.Columns[r.To] = ct;

                            if (string.IsNullOrWhiteSpace(ct.Name))
                                ct.Name = r.From;
                        }
                    }
                }
                catch (Exception ex)
                {
                    XqlLog.Warn("RenameColumns skipped: " + ex.Message);
                }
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
                    var sqlType = ct.Kind switch
                    {
                        XqlSheet.ColumnKind.Int => "INTEGER",
                        XqlSheet.ColumnKind.Real => "REAL",
                        XqlSheet.ColumnKind.Bool => "INTEGER",
                        XqlSheet.ColumnKind.Date => "TEXT",
                        XqlSheet.ColumnKind.Json => "JSON",
                        _ => "TEXT"
                    };
                    return new ColumnDef
                    {
                        Name = name,
                        Kind = sqlType,
                        NotNull = !ct.Nullable,
                        Check = null
                    };
                }).ToList();

                try { await be.TryAddColumns(snap.Table!, defs).ConfigureAwait(false); }
                catch (Exception ex) { XqlLog.Warn("AddColumns skipped: " + ex.Message); }
                finally { XqlSheetView.InvalidateHeaderCache(snap.SheetName!); }
            }

            // ─────────────────────────────────────────────
            // 컬럼 DROP 로직 (매우 보수적):
            //
            //   - metaCols(키/메타) 제외
            //   - 현재 헤더에 없는 컬럼만 후보
            //   - 그리고 "이 워크북/테이블에서 한 번이라도 헤더에 있었던 컬럼"만 실제 DROP 대상
            //
            //   → 오래된 워크북이 처음부터 B 를 몰랐으면 절대 B 를 지우지 않는다.
            // ─────────────────────────────────────────────
            {
                var metaCols = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
                {
                    snap.Key!,
                    "row_version",
                    "updated_at",
                    "deleted"
                };
                var headerSet = new HashSet<string>(snap.HeaderNames!, StringComparer.OrdinalIgnoreCase);

                HashSet<string>? seenCols = null;
                lock (_seenHeaderColumnsByTable)
                {
                    _seenHeaderColumnsByTable.TryGetValue(tableScopeKey, out seenCols);
                }

                var drop = serverCols
                    .Where(c => !c.pk && !metaCols.Contains(c.name))
                    .Select(c => c.name?.Trim() ?? "")
                    .Where(n => n.Length > 0)
                    .Where(n => !headerSet.Contains(n))                  // 지금 헤더에는 없음
                    .Where(n => seenCols != null && seenCols.Contains(n)) // 예전에 이 헤더에서 본 적은 있음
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
            public string? WorkbookPath;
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

        private static List<RenameDef> InferRenamesByIndex(
            IReadOnlyList<ColumnInfo> serverCols,
            IList<string> header,
            XqlSheet.Meta meta)
        {
            var renames = new List<RenameDef>();
            if (serverCols == null || header == null || meta == null ||
                serverCols.Count == 0 || header.Count == 0)
                return renames;

            // 1) 서버 비즈니스 컬럼 이름 집합 (pk/예약 컬럼 제외)
            var serverBizNames = serverCols
                .Where(c => !c.pk && !IsReserved(c.name))
                .Select(c => (c.name ?? string.Empty).Trim())
                .Where(n => n.Length > 0)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();

            var serverBizSet = new HashSet<string>(serverBizNames, StringComparer.OrdinalIgnoreCase);

            // 2) 헤더 비즈니스 컬럼 이름 집합
            //    - PK 이름(id 등)과 예약 컬럼(row_version 등)은 제외
            var pkNames = new HashSet<string>(
                serverCols
                    .Where(c => c.pk)
                    .Select(c => (c.name ?? string.Empty).Trim())
                    .Where(n => n.Length > 0),
                StringComparer.OrdinalIgnoreCase);

            var headerBizNames = header
                .Select(h => (h ?? string.Empty).Trim())
                .Where(h => h.Length > 0)
                .Where(h => !pkNames.Contains(h))
                .Where(h => !IsReserved(h))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();

            var headerBizSet = new HashSet<string>(headerBizNames, StringComparer.OrdinalIgnoreCase);

            // 3) 집합 차이로 rename 후보 구하기
            var removed = serverBizNames.Where(n => !headerBizSet.Contains(n)).ToList(); // 서버에는 있었는데 헤더에서 사라진 컬럼
            var added = headerBizNames.Where(n => !serverBizSet.Contains(n)).ToList();   // 헤더에 새로 생긴 컬럼

            if (removed.Count != 1 || added.Count != 1)
                return renames; // 여러 개 동시에 바뀐 복잡한 경우는 보수적으로 무시

            var from = removed[0];
            var to = added[0];

            if (string.IsNullOrWhiteSpace(from) ||
                string.IsNullOrWhiteSpace(to) ||
                from.Equals(to, StringComparison.OrdinalIgnoreCase))
                return renames;

            // 4) 메타의 OriginalName 을 통해 "진짜 이어지는 컬럼"인지 한 번 더 검증 (옵션이지만 안전)
            bool likelySame =
                meta.Columns.Values.Any(ct =>
                    !string.IsNullOrWhiteSpace(ct.Name) &&
                    ct.Name.Equals(from, StringComparison.OrdinalIgnoreCase));

            if (!likelySame)
            {
                // 필요하다면 여기서 그냥 return renames 해서 rename 건너뛰어도 된다.
            }

            renames.Add(new RenameDef { From = from, To = to });
            return renames;
        }

        private static bool IsReserved(string name)
            => string.Equals(name, "row_version", StringComparison.OrdinalIgnoreCase)
            || string.Equals(name, "updated_at", StringComparison.OrdinalIgnoreCase)
            || string.Equals(name, "deleted", StringComparison.OrdinalIgnoreCase);

        private static Dictionary<string, (string Type, bool NotNull, string? Check)>
            BuildDesiredColumnSpec(XqlSheet.Meta sm, IEnumerable<string> headerNames)
        {
            var result = new Dictionary<string, (string, bool, string?)>(StringComparer.OrdinalIgnoreCase);
            foreach (var n in headerNames)
            {
                if (string.IsNullOrWhiteSpace(n)) continue;

                if (!sm.Columns.TryGetValue(n, out var ct))
                {
                    ct = new XqlSheet.ColumnType { Kind = XqlSheet.ColumnKind.Text, Nullable = true };

                    // 새로 생긴 컬럼이면, 현재 헤더 이름을 "원래 이름"으로 기록
                    ct.Name = n;

                    sm.SetColumn(n, ct);
                }
                else
                {
                    // 기존 컬럼인데 OriginalName 이 비어있으면 한 번 채워둔다
                    if (string.IsNullOrWhiteSpace(ct.Name))
                        ct.Name = n;
                }

                string sqlType = ct.Kind switch
                {
                    XqlSheet.ColumnKind.Int => "INTEGER",
                    XqlSheet.ColumnKind.Real => "REAL",
                    XqlSheet.ColumnKind.Bool => "INTEGER",
                    XqlSheet.ColumnKind.Date => "TEXT",
                    XqlSheet.ColumnKind.Json => "JSON",
                    _ => "TEXT"
                };
                bool notNull = !ct.Nullable;
                result[n] = (sqlType, notNull, null);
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
                var wantType = (want.Type ?? "").Trim();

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

        // 로컬 테이블명 해석(헤더/메타 우선, 폴백 시트명)
        private static string ResolveTableNameLocal(Excel.Worksheet ws, XqlSheet.Meta sm)
        {
            try
            {
                if (XqlSheet.TryResolveTableName(ws, out var t) && !string.IsNullOrWhiteSpace(t))
                    return t!;
            }
            catch { }
            return string.IsNullOrWhiteSpace(sm.TableName) ? ws.Name : sm.TableName!;
        }

        // 테이블 스코프 키 생성 (project + workbook path + tableName)
        private static string MakeTableScopeKey(string? project, string? workbookPath, string? tableName)
        {
            project ??= "default";
            workbookPath ??= "";
            tableName ??= "";
            return $"{project}::{workbookPath}::{tableName}";
        }

        // ─────────────────────────────────────────────────────────────
        // 펜딩 등록 래퍼 (프로젝트 포함)
        // ─────────────────────────────────────────────────────────────
        private void EnqueuePendingRenameProjectAware(string project, string oldName, string newName)
        {
            try { _sync.EnqueuePendingRename(project, oldName, newName); } catch { }
        }

        private void EnqueuePendingDropProjectAware(string project, string table)
        {
            try { _sync.EnqueuePendingDrop(project, table); } catch { }
        }
    }
}
