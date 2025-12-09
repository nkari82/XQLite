using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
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
        public void Cmd_Sync() => _ = Cmd_SyncAsync(isAutoTrigger: false);

        public async Task Cmd_SyncAsync(bool isAutoTrigger = false)
        {
            // 0) Primary Key/헤더 필수 가드 (서버 호출 이전, 프로그레스바 이전)
            var pkOk = await OnExcelThreadAsync(() =>
            {
                using var wsW = SmartCom<Excel.Worksheet>.Wrap(XqlAddIn.App!.ActiveSheet as Excel.Worksheet);
                if (wsW?.Value == null)
                {
                    // 활성 시트가 없으면 그냥 아무 것도 안 함
                    return true;
                }

                var ws = wsW.Value;
                var sm = _sheet.GetOrCreateSheet(ws.Name);

                // 시트 메타에 KeyColumn 이 지정되지 않은 경우
                var keyName = (sm.KeyColumn ?? string.Empty).Trim();
                if (string.IsNullOrWhiteSpace(keyName))
                {
                    if (!isAutoTrigger)
                    {
                        MessageBox.Show(
                            "이 시트에는 Primary Key가 지정되어 있지 않습니다.\r\n" +
                            "리본의 Primary Key 지정 기능으로 PK를 먼저 설정한 후 Sync를 실행해 주세요.",
                            "XQLite",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning);
                    }
                    return false;
                }

                // 헤더 범위 찾기
                using var header = SmartCom<Excel.Range>.Wrap(XqlSheetView.GetHeaderOrFallback(ws));
                if (header?.Value == null)
                {
                    if (!isAutoTrigger)
                    {
                        MessageBox.Show(
                            "이 시트에서 헤더 영역을 찾을 수 없습니다.\r\n" +
                            "헤더를 설치한 후 Sync를 실행해 주세요.",
                            "XQLite",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning);
                    }
                    return false;
                }

                // 헤더 텍스트 검사
                var headers = XqlSheet.ComputeHeaderNames(header.Value);
                if (headers.Count == 0)
                {
                    if (!isAutoTrigger)
                    {
                        MessageBox.Show(
                            "헤더에 유효한 컬럼 이름이 없습니다.\r\n" +
                            "헤더를 다시 구성한 후 Sync를 실행해 주세요.",
                            "XQLite",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning);
                    }
                    return false;
                }

                // KeyColumn 이 실제 헤더에 존재하는지 확인
                int keyIdx1 = XqlSheet.FindKeyColumnIndex(headers, keyName);
                if (keyIdx1 <= 0)
                {
                    if (!isAutoTrigger)
                    {
                        MessageBox.Show(
                            $"시트 메타에 설정된 Primary Key 컬럼 '{keyName}'을(를)\r\n" +
                            "헤더에서 찾을 수 없습니다.\r\n" +
                            "리본에서 PK를 다시 지정하거나 헤더를 확인해 주세요.",
                            "XQLite",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning);
                    }
                    return false;
                }

                return true;
            }).ConfigureAwait(false);

            if (!pkOk)
            {
                // PK/헤더 조건을 만족하지 못하면 Sync 전체를 스킵
                return;
            }

            // 1) UI 피드백 (수동일 때만 링 표시)
            if (!isAutoTrigger)
            {
                await OnExcelThreadAsync(() =>
                {
                    XqlSyncProgressForm.ShowSingleton();
                    return 0;
                }).ConfigureAwait(false);
            }

            bool success = false;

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

                // (C) 현재 활성 시트 스냅샷 (+ desiredSchema)
                var snapshot = await OnExcelThreadAsync(() =>
                {
                    var ret = new
                    {
                        SheetName = "",
                        TableName = "",
                        KeyName = "",
                        FirstDataRow = 0,
                        KeyAbsCol = 0,
                        Rows = new List<Dictionary<string, object?>>(),
                        TempRowToExcelRow = new Dictionary<string, int>(StringComparer.Ordinal),
                        DesiredSpec = new Dictionary<string, (string Type, bool NotNull, string? Check)>(StringComparer.OrdinalIgnoreCase),
                    };

                    // 현재 활성 시트
                    using var wsW = SmartCom<Excel.Worksheet>.Wrap(XqlAddIn.App!.ActiveSheet as Excel.Worksheet);
                    if (wsW?.Value == null)
                        return ret;

                    var ws = wsW.Value;

                    // 시트 메타 (없으면 생성)
                    var sm = _sheet.GetOrCreateSheet(ws.Name);

                    // 헤더 범위
                    using var header = SmartCom<Excel.Range>.Wrap(XqlSheetView.GetHeaderOrFallback(ws));
                    if (header?.Value == null)
                        return ret;

                    // 헤더 텍스트 배열
                    var headers = XqlSheet.ComputeHeaderNames(header.Value);
                    if (headers.Count == 0)
                        return ret;

                    // HeaderLayout 스캔 필수 (폴백 없음)
                    if (!XqlHeaderLayoutScanner.TryFromHeaderRange(ws, header.Value, out var layout) || layout == null)
                    {
                        XqlLog.Warn($"Cmd_SyncAsync: header layout parse failed (sheet={ws.Name}).");
                        return ret;
                    }

                    // 키 컬럼 이름/논리 인덱스(1-base)
                    string keyName = sm.KeyColumn ?? "";
                    if (string.IsNullOrWhiteSpace(keyName))
                    {
                        XqlLog.Warn($"Cmd_SyncAsync: KeyColumn is not set for sheet '{ws.Name}'. Sync aborted.");
                        return ret;
                    }

                    int keyIdx1 = XqlSheet.FindKeyColumnIndex(headers, keyName);
                    if (keyIdx1 <= 0)
                    {
                        XqlLog.Warn($"Cmd_SyncAsync: key column '{keyName}' not found in header on sheet '{ws.Name}'. Sync aborted.");
                        return ret;
                    }

                    int firstDataRow = header.Value.Row + 1;
                    int lastDataRow = XqlCommon.GetLastDataRowUnified(ws, header.Value, firstDataRow, headers.Count);

                    string resolvedTable = ResolveTableNameLocal(ws, sm);

                    // desiredSpec (컬럼 타입/NotNull 정보) 구성
                    var desiredSpec = BuildDesiredColumnSpec(sm, headers);

                    // 데이터 없으면 desiredSpec 만 채운 상태로 리턴
                    if (lastDataRow < firstDataRow)
                    {
                        return new
                        {
                            SheetName = ws.Name,
                            TableName = resolvedTable,
                            KeyName = keyName,
                            FirstDataRow = firstDataRow,
                            KeyAbsCol = 0,
                            Rows = new List<Dictionary<string, object?>>(),
                            TempRowToExcelRow = new Dictionary<string, int>(StringComparer.Ordinal),
                            DesiredSpec = desiredSpec,
                        };
                    }

                    var rows = new List<Dictionary<string, object?>>();
                    var map = new Dictionary<string, int>(StringComparer.Ordinal);

                    // HeaderLayout 기반으로 실제 PK 열 계산 (폴백 없음)
                    if (!layout.TryMapLogicalToExcel(keyIdx1 - 1, out var keyExcelCol))
                    {
                        XqlLog.Warn($"Cmd_SyncAsync: key column mapping failed (sheet={ws.Name}, key={keyName}).");
                        return ret;
                    }

                    // 데이터 영역 스캔 (모든 컬럼도 HeaderLayout 기반)
                    for (int r = firstDataRow; r <= lastDataRow; r++)
                    {
                        object? idVal = GetCell(ws, r, keyExcelCol);
                        string idStr = XqlCommon.Canonicalize(idVal) ?? "";

                        var obj = new Dictionary<string, object?>(StringComparer.Ordinal);

                        // 모든 헤더 컬럼 → 논리 컬럼 기준으로 순회
                        for (int i = 0; i < headers.Count; i++)
                        {
                            var col = headers[i];
                            if (string.IsNullOrWhiteSpace(col)) continue;
                            if (string.Equals(col, keyName, StringComparison.OrdinalIgnoreCase)) continue;

                            if (!layout.TryMapLogicalToExcel(i, out var colExcel))
                                continue;

                            object? v = GetCell(ws, r, colExcel);
                            obj[col] = v is DateTime dt ? dt : v;
                        }

                        if (string.IsNullOrWhiteSpace(idStr))
                        {
                            // 신규행: __row 로만 식별, 서버가 NewId 배정
                            string clientRowKey = r.ToString();
                            obj["__row"] = clientRowKey;
                            map[clientRowKey] = r;
                            rows.Add(obj);
                        }
                        else
                        {
                            // 기존행: PK 포함해서 UPDATE/INSERT
                            obj[keyName] = idVal is DateTime dtKey ? dtKey : idVal;
                            rows.Add(obj);
                        }
                    }

                    int keyAbsCol = keyExcelCol;

                    return new
                    {
                        SheetName = ws.Name,
                        TableName = resolvedTable,
                        KeyName = keyName,
                        FirstDataRow = firstDataRow,
                        KeyAbsCol = keyAbsCol,
                        Rows = rows,
                        TempRowToExcelRow = map,
                        DesiredSpec = desiredSpec,
                    };
                }).ConfigureAwait(false);

                // (D) 스키마 + 데이터 통합 SyncRows 호출
                if (!string.IsNullOrEmpty(snapshot.TableName) &&
                    XqlAddIn.Backend is IXqlBackend beSync)
                {
                    bool hasSchemaSpec = snapshot.DesiredSpec != null && snapshot.DesiredSpec.Count > 0;

                    // 1) desiredSchema payload 구성 (server index.ts 의 applyDesiredSchema와 호환)
                    var columns = hasSchemaSpec
                        ? snapshot.DesiredSpec
                            .Select(kvp => new
                            {
                                name = kvp.Key,
                                type = kvp.Value.Type,
                                notNull = kvp.Value.NotNull,
                                pk = string.Equals(kvp.Key, snapshot.KeyName, StringComparison.OrdinalIgnoreCase),
                            })
                            .Cast<object>()
                            .ToArray()
                        : Array.Empty<object>();

                    var desiredSchema = new
                    {
                        table = snapshot.TableName,
                        columns
                    };

                    // 2) rowChanges (SyncRowChange) 변환
                    var req = new SyncRequest
                    {
                        BaseSchemaHash = _sync.LastSchemaHash ?? string.Empty,
                        DesiredSchema = desiredSchema,
                        Mode = SyncMode.Full, // 스키마 + 데이터 동시
                    };

                    foreach (var row in snapshot.Rows)
                    {
                        var change = new SyncRowChange
                        {
                            Table = snapshot.TableName,
                            RowKey = "",
                        };

                        // PK → row_key
                        if (row.TryGetValue(snapshot.KeyName, out var pkVal) && pkVal != null)
                        {
                            var rk = XqlCommon.Canonicalize(pkVal);
                            if (!string.IsNullOrWhiteSpace(rk))
                                change.RowKey = rk!;
                        }

                        // 나머지 컬럼들 → cells (PK 는 여기서 제거)
                        foreach (var kv in row)
                        {
                            if (string.Equals(kv.Key, snapshot.KeyName, StringComparison.OrdinalIgnoreCase))
                                continue;

                            change.Cells[kv.Key] = kv.Value;
                        }

                        // 완전히 빈 패치는 보내지 않음
                        if (change.RowKey.Length == 0 && change.Cells.Count == 0)
                            continue;

                        req.RowChanges.Add(change);
                    }

                    // ✅ 데이터 0행이어도, 스키마 스펙이 있으면 SyncRows 한 번 태운다
                    if (req.RowChanges.Count > 0 || hasSchemaSpec)
                    {
                        var resp = await beSync.SyncRows(req).ConfigureAwait(false);

                        // schema_hash 업데이트
                        if (!string.IsNullOrWhiteSpace(resp.SchemaHash))
                        {
                            _sync.UpdateSchemaHash(resp.SchemaHash);
                        }

                        if (resp.Errors is { Count: > 0 })
                        {
                            var msg = string.Join("; ", resp.Errors);
                            XqlLog.Warn("Commit errors (sync): " + msg);

                            // 🔴 SCHEMA_HASH_MISMATCH 처리
                            if (resp.Errors.Any(e =>
                                    e.IndexOf("schema_hash_mismatch", StringComparison.OrdinalIgnoreCase) >= 0))
                            {
                                try
                                {
                                    await _sync.PullSince(0).ConfigureAwait(false);
                                }
                                catch (Exception ex)
                                {
                                    XqlLog.Warn("Full Pull after schema_hash_mismatch failed: " + ex.Message);
                                }

                                if (!isAutoTrigger)
                                {
                                    MessageBox.Show(
                                        "서버 쪽 DB 스키마가 변경되어, 최신 스키마로 다시 데이터를 받아왔습니다.\r\n" +
                                        "변경된 스키마 기준으로 한 번 더 Sync를 실행해 주세요.",
                                        "XQLite",
                                        MessageBoxButtons.OK,
                                        MessageBoxIcon.Information);
                                }

                                success = false;
                                return; // 이후 단계 중단
                            }

                            // 다른 에러들은 로그만 남기고 흐름 계속
                        }

                        // (E) 서버에서 배정한 ID를 Excel에 반영 (신규행)
                        if (resp.Assigned is { Count: > 0 } && snapshot.TempRowToExcelRow.Count > 0)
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
                                        if (a == null ||
                                            string.IsNullOrWhiteSpace(a.NewId) ||
                                            string.IsNullOrWhiteSpace(a.TempRowKey))
                                            continue;

                                        if (!snapshot.TempRowToExcelRow.TryGetValue(a.TempRowKey!, out var rowIdx))
                                            continue;

                                        using var keyCell = SmartCom<Excel.Range>.Acquire(
                                            () => (Excel.Range)wsW.Value.Cells[rowIdx, snapshot.KeyAbsCol]);

                                        if (keyCell?.Value == null) continue;

                                        try
                                        {
                                            keyCell.Value.Value2 = a.NewId;
                                        }
                                        catch { }
                                    }
                                }
                                finally
                                {
                                    _squelchSheetChange = false;
                                    try { app!.EnableEvents = prevEnable; } catch { }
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

                // (F) 펜딩(컬럼/테이블/셀)을 서버로 flush + 이후 새 데이터 Pull
                try
                {
                    await _sync.FlushAllPendingsNowAsync(processTableOpsFirst: true).ConfigureAwait(false);
                }
                catch (Exception ex)
                {
                    XqlLog.Warn("FlushAllPendingsNowAsync failed: " + ex.Message);
                }

                try
                {
                    var _ = _sync.PullSince(null);
                }
                catch (Exception ex)
                {
                    XqlLog.Warn("PullSince after commit failed: " + ex.Message);
                }

                // Pull 이후 한 번 더 스키마 정합성 확인
                await EnsureActiveSheetSchema().ConfigureAwait(false);

                success = true;
            }
            catch (Exception ex)
            {
                XqlLog.Warn("Sync failed: " + ex.Message);
                if (!isAutoTrigger) MessageBox.Show("Sync 실패: " + ex.Message, "XQLite");
            }
            finally
            {
                if (success)
                {
                    _sync.Start();
                }

                if (!isAutoTrigger)
                {
                    await OnExcelThreadAsync(() =>
                    {
                        XqlSyncProgressForm.HideSingleton();
                        return 0;
                    }).ConfigureAwait(false);
                }
            }
        }

        // ────────────────────────────────
        // Lock / Unlock Commands
        // ────────────────────────────────

        // 현재 선택 영역 잠금 (셀 단위)
        public void Cmd_LockSelection()
        {
            _ = Cmd_LockSelectionAsync(false);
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
                    // 기존: 워크북별 영속 상태 초기화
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
                            XqlSheetView.ApplySheetUiProtection(ws, hdr, sm);
                        }
                        catch
                        {
                            // 한 시트에서 터져도 다른 시트 처리 계속
                        }
                    }

                    // ───────────────────────────────────────
                    // 워크북 단위 "초기 Pull" 최적화
                    //
                    // - key = project + workbookFullName
                    // - 한 워크북당 한 번만 자동 Sync 시도
                    // - ActiveSheet 에 XQLite 헤더가 있을 때만 수행
                    // - isAutoTrigger=true 로 호출 → Progress 링 미표시
                    // ───────────────────────────────────────
                    try
                    {
                        string proj = XqlConfig.Project ?? "default";
                        string path;
                        try
                        {
                            path = wb.FullName;
                            if (string.IsNullOrWhiteSpace(path))
                                path = wb.Name ?? "";
                        }
                        catch
                        {
                            path = wb.Name ?? "";
                        }

                        string key = $"{proj}::{path}";
                        bool shouldFire = false;

                        lock (_initialPullLock)
                        {
                            if (!_initialPullDoneForWorkbook.Contains(key))
                            {
                                _initialPullDoneForWorkbook.Add(key);
                                shouldFire = true;
                            }
                        }

                        if (shouldFire)
                        {
                            try
                            {
                                var activeWs = wb.ActiveSheet as Excel.Worksheet;
                                if (activeWs != null)
                                {
                                    if (XqlSheet.TryGetHeaderMarker(activeWs, out var hdr) && hdr != null)
                                    {
                                        var sm = XqlAddIn.Sheet?.GetOrCreateSheet(activeWs.Name);
                                        if (sm != null)
                                        {
                                            // Workbook 이 막 열려서 올라온 첫 시트에 대해
                                            // 한 번만 자동 Sync 수행 (헤더가 있는 경우에만)
                                            _ = Cmd_SyncAsync(isAutoTrigger: true);
                                        }
                                    }
                                }
                            }
                            catch
                            {
                                // 자동 Sync 실패는 조용히 무시 (사용자 수동 Sync 가능)
                            }
                        }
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
                if (XqlSheet.TryGetHeaderMarker(ws, out var hdr) && hdr != null)
                {
                    _ = Cmd_SyncAsync();
                }
            }

            // 리본에 씽크 버튼 재평가를 요청합니다.
            try { RequestReevalSync?.Invoke(); } catch { }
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

                // XqlSheet 쪽 공용 삭제 헬퍼 사용
                XqlAddIn.Sheet?.HandleSheetDeleted(
                    ws,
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

                var sh = Sh as Excel.Worksheet;
                if (sh == null) return;

                var sm = _sheet.GetOrCreateSheet(sh.Name);

                // 🔸 PK가 지정되지 않은 시트는 변경 큐잉 자체를 하지 않는다.
                // 리본 UI에서 이미 "PK 하나라도 있어야 Sync 가능"을 보장하므로,
                // 여기서도 방어적으로 바로 리턴해 버린다.
                if (string.IsNullOrWhiteSpace(sm.KeyColumn))
                    return;

                var (header, data, lo) = ResolveHeaderAndData(sh);
                if (header == null || data == null) return;

                // 1) 헤더 변경이면 스키마 변경 이벤트만 쏘고 종료
                using (var hitHeader = SmartCom<Excel.Range>.Wrap(SafeIntersect(target, header)))
                {
                    if (hitHeader?.Value != null)
                    {
                        // ★ PK 헤더 이름이 변경되었으면 메타(KeyColumn + ColumnTypes)도 같이 갱신
                        TryUpdateMetaKeyColumnOnHeaderChange(sh, sm, header, hitHeader.Value);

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
                var keyColName = sm.KeyColumn!; // 위에서 이미 null/empty 체크

                // 키 열 절대 인덱스(헤더 범위에서 찾기) — ❌ 더 이상 첫 열 폴백 없음
                int keyAbsCol = XqlCommon.FindColumnAbsolute(header, keyColName);
                if (keyAbsCol <= 0)
                {
                    XqlLog.Warn($"App_SheetChange: key column '{keyColName}' not found on sheet '{sh.Name}'.");
                    return;
                }

                // ───── HeaderLayout 우선: 멀티세그먼트/이동 헤더 대응 ─────
                if (!XqlHeaderLayoutScanner.TryFromHeaderRange(sh, header, out var layout) || layout == null)
                    return; // ❌ 더 이상 단일구간 폴백 없음

                // 변경된 모든 셀을 단순 루프 (Areas 신경쓰지 않고 Cells 열거)
                foreach (Excel.Range rawCell in intersect.Value.Cells)
                {
                    using var cell = SmartCom<Excel.Range>.Wrap(rawCell);
                    if (cell?.Value == null) continue;

                    Excel.Range? hdrCellRaw = null;

                    // 이 열이 레이아웃에 속하지 않으면(메타/여백 등) 무시
                    int col = cell.Value.Column;
                    if (!layout.TryMapExcelColumnToLogical(col, out var _))
                        continue;

                    try
                    {
                        hdrCellRaw = (Excel.Range)sh.Cells[layout.HeaderRow, col];
                    }
                    catch
                    {
                        hdrCellRaw = null;
                    }

                    if (hdrCellRaw == null)
                        continue;

                    using var hdrCell = SmartCom<Excel.Range>.Wrap(hdrCellRaw);
                    if (hdrCell?.Value == null) continue;

                    string? colName = (hdrCell.Value.Value2 as string)?.Trim();
                    if (string.IsNullOrWhiteSpace(colName))
                        colName = XqlCommon.ColumnIndexToLetter(hdrCell.Value.Column);

                    if (string.IsNullOrWhiteSpace(colName))
                        continue;

                    // 🔒 키 컬럼(PK)은 절대 큐잉하지 않는다 (서버가 배정/관리)
                    if (string.Equals(colName, keyColName, StringComparison.OrdinalIgnoreCase))
                        continue;

                    using var keyCell = SmartCom<Excel.Range>.Acquire(
                        () => (Excel.Range)sh.Cells[cell.Value.Row, keyAbsCol]);

                    // 키 문자열화는 Canonicalize 사용(숫자/텍스트 혼용 안정화)
                    string? rowKey = XqlCommon.Canonicalize(keyCell?.Value?.Value2);

                    // 신규행(키 없음)은 큐잉하지 않는다 → Commit 경로에서 SyncRows로 처리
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

        /// <summary>
        /// 헤더 셀 변경 시, 만약 Primary Key 컬럼의 헤더 이름이 변경된 것이라면
        ///   - Meta.KeyColumn 을 새 이름으로 바꾸고
        ///   - sm.Columns 의 키도 oldKey → newName 으로 옮겨서
        ///     PK 컬럼의 타입(INT) 등 메타 정보를 보존한다.
        /// </summary>
        private static void TryUpdateMetaKeyColumnOnHeaderChange(
            Excel.Worksheet ws,
            XqlSheet.Meta sm,
            Excel.Range header,
            Excel.Range hitHeader)
        {
            try
            {
                var oldKey = sm.KeyColumn;
                if (string.IsNullOrWhiteSpace(oldKey))
                    return;

                // 이번에 바뀐 헤더 셀이 "단일 셀"인 경우만 처리 (병합 등 복잡 케이스는 스킵)
                int changedCount;
                try { changedCount = hitHeader.Cells.Count; } catch { changedCount = 0; }
                if (changedCount != 1)
                    return;

                Excel.Range? cell = null;
                try { cell = (Excel.Range)hitHeader.Cells[1, 1]; } catch { }
                if (cell == null)
                    return;

                string newName = Convert.ToString(cell.Value2)?.Trim() ?? "";
                if (string.IsNullOrWhiteSpace(newName))
                    return;

                // 헤더 전체 이름 재계산
                var headerNames = XqlSheet.ComputeHeaderNames(header);

                // 아직도 oldKey 가 헤더에 있으면 → PK 헤더가 옮겨진 게 아니라 다른 컬럼이 변한 것
                int idxOldKey = XqlSheet.FindKeyColumnIndex(headerNames, oldKey);
                if (idxOldKey > 0)
                    return;

                // 여기까지 왔으면 "기존 KeyColumn(oldKey)은 더 이상 헤더에 없고,
                //   방금 바뀐 셀에 newName 이 들어간 상황"으로 보고
                //   oldKey → newName 으로 PK 이름 변경으로 처리한다.

                // ColumnType 메타 재매핑
                XqlSheet.ColumnType? ct;
                if (sm.Columns.TryGetValue(oldKey, out ct!))
                {
                    sm.Columns.Remove(oldKey);
                    sm.Columns[newName] = ct;
                }
                else
                {
                    // 혹시 메타에 없으면 기본 INT 컬럼으로 하나 만들어 준다
                    ct = new XqlSheet.ColumnType
                    {
                        Kind = XqlSheet.ColumnKind.Int,
                        Nullable = false
                    };
                    sm.SetColumn(newName, ct);
                }

                // ColumnType 내부 이름도 새 이름으로 맞춰 둔다
                ct.Name = newName;

                // PK 이름 업데이트
                sm.KeyColumn = newName;

                // 메타 저장
                XqlSheet.SaveMetaToActiveWorkbookIfAny();

                XqlLog.Info($"TryUpdateMetaKeyColumnOnHeaderChange: PK header renamed on sheet '{ws.Name}' : '{oldKey}' -> '{newName}'.");
            }
            catch
            {
                // PK 이름 자동 갱신 실패는 조용히 무시 (최악의 경우 사용자가 리본에서 다시 지정)
            }
        }

        private static (Excel.Range? header, Excel.Range? data, Excel.ListObject? lo) ResolveHeaderAndData(Excel.Worksheet sh)
        {
            var header = XqlSheetView.ResolveHeader(sh, null, XqlAddIn.Sheet!)
                         ?? (XqlSheet.TryGetHeaderMarker(sh, out var mk) ? mk : null);
            if (header == null) return (null, null, null);

            var lo = XqlSheet.FindListObjectContaining(sh, header);
            if (lo?.DataBodyRange != null) return (header, lo.DataBodyRange, lo);

            int headerRow;
            int colCount;
            try { headerRow = header.Row; } catch { headerRow = 1; }
            try { colCount = header.Columns.Count; } catch { colCount = 0; }

            if (colCount <= 0)
                return (header, null, lo);

            int minCol = int.MaxValue;
            int maxCol = 0;

            // 모든 헤더 셀을 돌면서 실제 Column 범위 계산 (멀티 세그먼트 대응)
            for (int i = 1; i <= colCount; i++)
            {
                try
                {
                    using var hc = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)header.Cells[1, i]);
                    if (hc?.Value == null) continue;
                    int c = hc.Value.Column;
                    if (c < minCol) minCol = c;
                    if (c > maxCol) maxCol = c;
                }
                catch
                {
                    // ignore
                }
            }

            if (minCol == int.MaxValue || maxCol == 0)
            {
                // 폴백: 기존 방식 그대로
                minCol = header.Column;
                maxCol = header.Column + Math.Max(1, colCount) - 1;
            }

            using var first = SmartCom<Excel.Range>.Acquire(
                () => (Excel.Range)sh.Cells[headerRow + 1, minCol]);
            using var last = SmartCom<Excel.Range>.Acquire(
                () => (Excel.Range)sh.Cells[sh.Rows.Count, maxCol]);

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
                result.Key = sm.KeyColumn ?? "";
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

        // ─────────────────────────────────────────────
        // 헤더/서버 스키마 기반 컬럼 rename 추론
        //   - 1단계: PK 컬럼(rename) 을 KeyColumn 기준으로 별도 처리
        //   - 2단계: 기존 비즈니스 컬럼(rename) 로직 그대로 유지
        //     (PK/예약 컬럼 제외한 removed/added 1:1 매칭)
        // ─────────────────────────────────────────────
        private static List<RenameDef> InferRenamesByIndex(
            IReadOnlyList<ColumnInfo> serverCols,
            IList<string> header,
            XqlSheet.Meta meta)
        {
            var renames = new List<RenameDef>();

            if (serverCols == null || header == null || meta == null ||
                serverCols.Count == 0 || header.Count == 0)
                return renames;

            // 0) PK rename 우선 처리
            //    - 서버 PK 이름과 메타의 KeyColumn 이 다르고
            //    - 헤더에는 새 PK 이름만 있고, 옛 PK 이름은 없을 때만 rename 으로 본다.
            try
            {
                var serverPk = serverCols.FirstOrDefault(c => c.pk)?.name;
                var headerPk = (meta.KeyColumn ?? string.Empty).Trim();

                serverPk = (serverPk ?? string.Empty).Trim();

                if (!string.IsNullOrWhiteSpace(serverPk) &&
                    !string.IsNullOrWhiteSpace(headerPk) &&
                    !serverPk.Equals(headerPk, StringComparison.OrdinalIgnoreCase) &&
                    !IsReserved(serverPk) &&
                    !IsReserved(headerPk))
                {
                    var headerSet = new HashSet<string>(
                        header.Where(h => !string.IsNullOrWhiteSpace(h))
                              .Select(h => h.Trim()),
                        StringComparer.OrdinalIgnoreCase);

                    // 헤더에는 새 PK 이름이 존재하고, 옛 PK 이름은 더 이상 없을 때만 rename 인정
                    if (headerSet.Contains(headerPk) && !headerSet.Contains(serverPk))
                    {
                        renames.Add(new RenameDef
                        {
                            From = serverPk,
                            To = headerPk
                        });
                    }
                }
            }
            catch
            {
                // PK rename 추론 실패는 조용히 무시하고, 비즈니스 컬럼 rename 만 계속 시도
            }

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

            // 3) 집합 차이로 일반 컬럼 rename 후보 구하기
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
                    ct.Name!.Equals(from, StringComparison.OrdinalIgnoreCase));

            if (!likelySame)
            {
                // 필요하다면 여기서 그냥 return renames 해서 rename 건너뛰어도 된다.
                // 지금은 "조금 덜 보수적으로" from → to 를 허용.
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
