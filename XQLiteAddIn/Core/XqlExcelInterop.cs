using Microsoft.Office.Interop.Excel;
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
        private bool _eventsHooked;

        // ===== 강한 참조용 이벤트 델리게이트 필드들 (COM 연결점 보존)
        private Excel.AppEvents_SheetChangeEventHandler? _ehSheetChange;
        private Excel.AppEvents_SheetTableUpdateEventHandler? _ehSheetTableUpdate;
        private Excel.AppEvents_SheetSelectionChangeEventHandler? _ehSheetSelectionChange;

        private Excel.AppEvents_WorkbookOpenEventHandler? _ehWorkbookOpen;
        private Excel.AppEvents_WorkbookBeforeCloseEventHandler? _ehWorkbookBeforeClose;
        private Excel.AppEvents_WorkbookBeforeSaveEventHandler? _ehWorkbookBeforeSave;
        private Excel.AppEvents_SheetBeforeDeleteEventHandler? _ehSheetBeforeDelete;
        private Excel.AppEvents_WorkbookNewSheetEventHandler? _ehWorkbookNewSheet;

        // 프로그램적 갱신 시 SheetChange 무시 플래그
        private bool _squelchSheetChange;

        public static event System.Action? SchemaChanged;
        public static event System.Action? RequestReevalCommit;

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

            HookExcelEvents();
        }

        public void Stop()
        {
            if (!_started) return;
            _started = false;
            try { UnhookExcelEvents(); } catch { }
        }

        public void Dispose() => Stop();

        // ===== 이벤트 구독/해제 (강참조 유지 + 이중구독 방지)
        private void HookExcelEvents()
        {
            if (_eventsHooked) return;
            var app = XqlAddIn.App;
            if (app == null) return;

            try
            {
                _ehSheetChange = new Excel.AppEvents_SheetChangeEventHandler(App_SheetChange);
                _ehSheetTableUpdate = new Excel.AppEvents_SheetTableUpdateEventHandler(App_SheetTableUpdate);
                _ehSheetSelectionChange = new Excel.AppEvents_SheetSelectionChangeEventHandler(App_SheetSelectionChange);

                _ehWorkbookOpen = new Excel.AppEvents_WorkbookOpenEventHandler(App_WorkbookOpen);
                _ehWorkbookBeforeClose = new Excel.AppEvents_WorkbookBeforeCloseEventHandler(App_WorkbookBeforeClose);
                _ehWorkbookBeforeSave = new Excel.AppEvents_WorkbookBeforeSaveEventHandler(App_WorkbookBeforeSave);

                _ehSheetBeforeDelete = new Excel.AppEvents_SheetBeforeDeleteEventHandler(App_SheetBeforeDelete);
                _ehWorkbookNewSheet = new Excel.AppEvents_WorkbookNewSheetEventHandler(App_WorkbookNewSheet);

                app.SheetChange += _ehSheetChange;
                app.SheetTableUpdate += _ehSheetTableUpdate;
                app.SheetSelectionChange += _ehSheetSelectionChange;

                app.WorkbookOpen += _ehWorkbookOpen;
                app.WorkbookBeforeClose += _ehWorkbookBeforeClose;
                app.WorkbookBeforeSave += _ehWorkbookBeforeSave;

                app.SheetBeforeDelete += _ehSheetBeforeDelete;
                app.WorkbookNewSheet += _ehWorkbookNewSheet;

                _eventsHooked = true;
            }
            catch
            {
                try { UnhookExcelEvents(); } catch { }
            }
        }

        private void UnhookExcelEvents()
        {
            if (!_eventsHooked)
            {
                ClearDelegateRefs();
                return;
            }

            var app = XqlAddIn.App;
            if (app == null)
            {
                ClearDelegateRefs();
                _eventsHooked = false;
                return;
            }

            try
            {
                if (_ehSheetChange != null) app.SheetChange -= _ehSheetChange;
                if (_ehSheetTableUpdate != null) app.SheetTableUpdate -= _ehSheetTableUpdate;
                if (_ehSheetSelectionChange != null) app.SheetSelectionChange -= _ehSheetSelectionChange;

                if (_ehWorkbookOpen != null) app.WorkbookOpen -= _ehWorkbookOpen;
                if (_ehWorkbookBeforeClose != null) app.WorkbookBeforeClose -= _ehWorkbookBeforeClose;
                if (_ehWorkbookBeforeSave != null) app.WorkbookBeforeSave -= _ehWorkbookBeforeSave;

                if (_ehSheetBeforeDelete != null) app.SheetBeforeDelete -= _ehSheetBeforeDelete;
                if (_ehWorkbookNewSheet != null) app.WorkbookNewSheet -= _ehWorkbookNewSheet;
            }
            catch { }
            finally
            {
                ClearDelegateRefs();
                _eventsHooked = false;
            }

            void ClearDelegateRefs()
            {
                _ehSheetChange = null;
                _ehSheetTableUpdate = null;
                _ehSheetSelectionChange = null;

                _ehWorkbookOpen = null;
                _ehWorkbookBeforeClose = null;
                _ehWorkbookBeforeSave = null;

                _ehSheetBeforeDelete = null;
                _ehWorkbookNewSheet = null;
            }
        }

        // ===== Commit: Task 래핑 (async void 지양)
        public void Cmd_CommitSync() => _ = Cmd_CommitSyncAsync();

        public async Task Cmd_CommitSyncAsync()
        {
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

                // (B) 스키마 정합성 확보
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

#pragma warning disable CS4014
                _sync.PullSince(null);
#pragma warning restore CS4014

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
                }
            }
            catch { }
        }

        private void App_WorkbookBeforeSave(Excel.Workbook wb, bool SaveAsUI, ref bool Cancel)
        {
            try { _sync.FlushAllPendingsNowAsync(processTableOpsFirst: true).GetAwaiter().GetResult(); } catch { }
        }

        private void App_WorkbookBeforeClose(Excel.Workbook wb, ref bool Cancel)
        {
            var _ = _collab.ReleaseByMe();
            try { _sync.FlushAllPendingsNowAsync(processTableOpsFirst: true).GetAwaiter().GetResult(); } catch { }
            try { _sync.Stop(); } catch { }
            try { XqlSheet.SaveMetaToActiveWorkbookIfAny(); } catch { }
        }

        private void App_WorkbookNewSheet(Excel.Workbook Wb, object Sh)
        {
            try
            {
                var ws = Sh as Excel.Worksheet; if (ws == null) return;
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

                string table;
                if (XqlSheet.TryResolveTableName(ws, out var tbl) && !string.IsNullOrWhiteSpace(tbl))
                    table = tbl!;
                else
                {
                    var sm = _sheet.GetOrCreateSheet(sheetName);
                    table = string.IsNullOrWhiteSpace(sm.TableName) ? sheetName : sm.TableName!;
                }

                EnqueuePendingDropProjectAware(XqlConfig.Project ?? "default", table);

#pragma warning disable CS4014
                _sync.FlushAllPendingsNowAsync(processTableOpsFirst: true);
#pragma warning restore CS4014
            }
            catch { }
        }

        private void App_SheetSelectionChange(object Sh, Excel.Range Target)
        {
            try
            {
                var ws = Sh as Excel.Worksheet; if (ws == null) return;
                string sheet = ws.Name;
                string cell = Target?.Address[false, false] ?? "";
                XqlAddIn.Collab?.SelectionChanged(sheet, cell);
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
                        try { RequestReevalCommit?.Invoke(); } catch { }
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

        private void App_SheetTableUpdate(object Sh, TableObject Target)
        {
            Debug.WriteLine("TableUpdate");
        }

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

        private static Excel.Range? SafeIntersect(Excel.Range a, Excel.Range b)
        {
            try { return XqlAddIn.App!.Intersect(a, b) as Excel.Range; }
            catch { return null; }
        }

        private async Task EnsureActiveSheetSchema()
        {
            if (XqlAddIn.Backend is not IXqlBackend be) return;

            var snap = await XqlCommon.OnExcelThreadAsync(() =>
            {
                var result = new SchemaSnapshot();

                using var ws = SmartCom<Excel.Worksheet>.Wrap(XqlAddIn.App!.ActiveSheet as Excel.Worksheet);
                if (ws?.Value == null) return result;

                var sm = _sheet.GetOrCreateSheet(ws.Value.Name);

                var (hdr, names0) = XqlSheet.GetHeaderAndNames(ws.Value);
                using var header = SmartCom<Excel.Range>.Wrap(hdr);
                if (header?.Value == null || names0 is not { Count: > 0 }) return result;

                var normalizedHeader = NormalizeHeaderNamesWithLetters(header.Value, names0);

                _sheet.EnsureColumns(ws.Value.Name, normalizedHeader);

                var tableResolved = ResolveTableNameLocal(ws.Value, sm);

                result.SheetName = ws.Value.Name;
                result.Table = tableResolved;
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
