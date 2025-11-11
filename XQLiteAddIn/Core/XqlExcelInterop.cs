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
            catch { /* ignore */ }

            try { XqlAddIn.App!.EnableEvents = true; } catch { }

            HookExcelEvents();
        }

        public void Stop()
        {
            if (!_started) return;
            _started = false;

            try { UnhookExcelEvents(); } catch { }
        }

        public void Dispose() => Stop();

        private void HookExcelEvents()
        {
            try
            {
                XqlAddIn.App!.SheetChange += App_SheetChange;
                XqlAddIn.App!.SheetTableUpdate += App_SheetTableUpdate;
                XqlAddIn.App!.SheetSelectionChange += App_SheetSelectionChange;

                XqlAddIn.App!.WorkbookOpen += App_WorkbookOpen;
                XqlAddIn.App!.WorkbookBeforeClose += App_WorkbookBeforeClose;
                XqlAddIn.App!.WorkbookBeforeSave += App_WorkbookBeforeSave;

                XqlAddIn.App!.SheetBeforeDelete += App_SheetBeforeDelete;
                // XqlAddIn.App!.SheetActivate += App_SheetActivate; // 보조 안전망 미사용
                XqlAddIn.App!.WorkbookNewSheet += App_WorkbookNewSheet;
            }
            catch { }
        }

        private void UnhookExcelEvents()
        {
            try
            {
                XqlAddIn.App!.SheetChange -= App_SheetChange;
                XqlAddIn.App!.SheetTableUpdate -= App_SheetTableUpdate;
                XqlAddIn.App!.SheetSelectionChange -= App_SheetSelectionChange;

                XqlAddIn.App!.WorkbookOpen -= App_WorkbookOpen;
                XqlAddIn.App!.WorkbookBeforeClose -= App_WorkbookBeforeClose;
                XqlAddIn.App!.WorkbookBeforeSave -= App_WorkbookBeforeSave;

                XqlAddIn.App!.SheetBeforeDelete -= App_SheetBeforeDelete;
                // XqlAddIn.App!.SheetActivate -= App_SheetActivate;
                XqlAddIn.App!.WorkbookNewSheet -= App_WorkbookNewSheet;
            }
            catch { }
        }

        // === Commit (신규 upsert → rename 시도 → 펜딩 flush → pull → 스키마 보정) ===
        public async void Cmd_CommitSync()
        {
            try
            {
                // (A0) 커밋 직전: 메타 초기화/리네임 후보 수집 (실제 rename은 나중에)
                var renamePairs = new List<(string oldTable, string newTable, string sheetName)>();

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
                            if (sheetNameNow.StartsWith(".", StringComparison.Ordinal)) continue; // 내부 시트 제외

                            var sm = _sheet.GetOrCreateSheet(sheetNameNow);

                            // 최초 커밋: 메타가 비어 있으면 헤더/WS Prop/기존 메타로 테이블명 해석 시도
                            if (string.IsNullOrWhiteSpace(sm.TableName))
                            {
                                if (XqlSheet.TryResolveTableName(ws, out var canonical) && !string.IsNullOrWhiteSpace(canonical))
                                    sm.TableName = canonical!;
                                else
                                    sm.TableName = sheetNameNow; // 최후의 폴백
                            }

                            // rename 후보만 수집 (실제 rename은 데이터 커밋 이후)
                            if (!string.Equals(sm.TableName, sheetNameNow, StringComparison.Ordinal))
                            {
                                renamePairs.Add((sm.TableName, sheetNameNow, sheetNameNow));
                            }
                        }
                        catch { /* continue */ }
                    }
                    return 0;
                }).ConfigureAwait(false);

                // (B) 커밋 전 스키마 보장(활성 시트만)
                await EnsureActiveSheetSchema().ConfigureAwait(false);

                // (C) Excel 스레드 스냅샷(스칼라만, 신규행만 커밋)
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

                // (D) 신규행 Upsert
                if (!string.IsNullOrEmpty(snapshot.SheetName) && snapshot.Rows.Count > 0)
                {
                    if (XqlAddIn.Backend is IXqlBackend beUpsert)
                    {
                        var resp = await beUpsert.UpsertRows(snapshot.TableName, snapshot.Rows).ConfigureAwait(false);
                        if (resp?.Errors is { Count: > 0 })
                            XqlLog.Warn("Commit errors (upsertRows): " + string.Join("; ", resp.Errors));

                        // Assigned → Excel에 반영
                        if (resp?.Assigned is { Count: > 0 } && snapshot.TempRowToExcelRow.Count > 0)
                        {
                            await OnExcelThreadAsync(() =>
                            {
                                using var wsW = SmartCom<Excel.Worksheet>.Wrap(
                                    XqlSheet.FindWorksheetByTable(snapshot.TableName, out _)
                                    ?? XqlSheet.FindWorksheet(snapshot.SheetName));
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
                }

                // (E) 이제서야 Rename 시도. (헤더 기반 서버, project 인자 불필요)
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
                                // 리네임 성공 → 메타 단일화 처리
                                _sheet.OnServerRenameSuccess(sheetName, oldTable, newTable);
                            }
                            else
                            {
                                // 실패 시 펜딩(프로젝트 포함)으로 남겨 재시도
                                EnqueuePendingRenameProjectAware(project, oldTable, newTable);
                            }
                        }
                        catch
                        {
                            EnqueuePendingRenameProjectAware(project, oldTable, newTable);
                        }
                    }
                }

                // (F) 펜딩 최종 플러시(특히 rename/drop 포함)
                await _sync.FlushAllPendingsNowAsync(processTableOpsFirst: true).ConfigureAwait(false);

#pragma warning disable CS4014
                // (G) 최신 반영을 위해 증분 Pull
                _sync.PullSince(null);
#pragma warning restore CS4014

                // (H) 리네임 직후 스키마 보정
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

                // 삭제 테이블명은 헤더/메타를 통해 확정
                string table;
                if (XqlSheet.TryResolveTableName(ws, out var tbl) && !string.IsNullOrWhiteSpace(tbl))
                    table = tbl!;
                else
                {
                    var sm = _sheet.GetOrCreateSheet(sheetName);
                    table = string.IsNullOrWhiteSpace(sm.TableName) ? sheetName : sm.TableName!;
                }

                // 프로젝트 포함 펜딩 등록 (서버 호출은 XqlSync가 처리)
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
                var sh = Sh as Excel.Worksheet; if (sh == null) return;

                var sm = _sheet.GetOrCreateSheet(sh.Name);
                var (header, data, lo) = ResolveHeaderAndData(sh);
                if (header == null || data == null) return;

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

                using var intersect = SmartCom<Excel.Range>.Wrap(SafeIntersect(target, data));
                if (intersect?.Value == null) return;

                // 항상 헤더/메타 우선 해석 (rename 직후에도 정확)
                var table = ResolveTableNameLocal(sh, sm);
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
        { try { return XqlAddIn.App!.Intersect(a, b) as Excel.Range; } catch { return null; } }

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

                // 테이블명 해석 통일(메타 우선/폴백)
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
        // 펜딩 등록 래퍼 (프로젝트 포함) — 서버 호출은 XqlSync가 담당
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
