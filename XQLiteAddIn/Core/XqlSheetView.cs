//#define FIXME1
using ExcelDna.Integration;
using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Windows.Forms;
using static XQLite.AddIn.XqlCommon;
using Excel = Microsoft.Office.Interop.Excel;
using MessageBox = System.Windows.Forms.MessageBox;

namespace XQLite.AddIn
{
    /// <summary>
    /// 시트 UI 전담: 메타 헤더(시트당 하나) 삽입/삭제/새로고침/정보 + 주석/테두리/데이터 검증.
    /// XqlSheet 인스턴스를 통해 메타 레지스트리 및 유틸 사용.
    /// </summary>
    internal static class XqlSheetView
    {
        private const string Caption = "XQLite";
        private const string TooltipShapeName = "_XQL_Tooltip_Shape"; // 툴팁 도형 이름

        private static readonly object _sumLock = new();
        private static HashSet<string> _sumTables = new(StringComparer.Ordinal);
        private static int _sumAffected, _sumConflicts, _sumErrors, _sumBatches;
        private static long _sumStartTicks;

        // 문자열 매핑 캐시(⚠ COM 보관 금지)
        private static readonly ConcurrentDictionary<string, string> _tableToSheet = new(StringComparer.Ordinal);

        // sheetName → (cellAddress → LockVisual)
        private static readonly Dictionary<string, Dictionary<string, LockVisual>> _lastLockVisualsBySheet
            = new Dictionary<string, Dictionary<string, LockVisual>>(StringComparer.OrdinalIgnoreCase);

        // sheetName → 마지막 잠금 스냅샷 서명(ResourceKey+Owner 기준)
        private static readonly Dictionary<string, string> _lastLockSignaturesBySheet
            = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        private const string LockCommentPrefix = "[XQLock]";

        // ───────────────────────── 공통 파이프라인
        private enum HeaderOp { Install, Refresh, Remove }

        // 스펙: 헤더를 지정한 순서로 강제 정렬하고 싶은 경우 사용 (null이면 현 상태 유지)
        private readonly struct HeaderSpec
        {
            public readonly IList<string> Columns;
            public HeaderSpec(IList<string> columns) { Columns = columns; }
        }

        private sealed class LockVisual
        {
            public string Address = "";
            public string Owner = "";
            public bool IsMine = true;
            public bool Locked = false;

            // [배경/패턴 백업]
            public Excel.XlPattern OriginalPattern = Excel.XlPattern.xlPatternNone;
            public double OriginalPatternColorIndex = (double)Excel.XlColorIndex.xlColorIndexAutomatic;
            public double OriginalPatternColor = 0;
            public object OriginalPatternTintAndShade = 0.0;

            // ★ 유저 배경색(Color + ColorIndex) 백업 필수
            public double OriginalColor = 0; // 실제 Color 값
            public double OriginalColorIndex = (double)Excel.XlColorIndex.xlColorIndexAutomatic;

            // [하이퍼링크 & 폰트 백업]
            public bool HadHyperlink = false;
            public double OriginalFontColor = 0;
            public Excel.XlUnderlineStyle OriginalUnderline = Excel.XlUnderlineStyle.xlUnderlineStyleNone;
        }


        private static bool RunHeaderPipeline(HeaderOp op)
        {
            using var wsW = SmartCom<Excel.Worksheet>.Wrap((Excel.Worksheet)XqlAddIn.App!.ActiveSheet);
            if (wsW.Value == null) return false;

            try
            {
                return ExecuteHeaderPipeline(wsW.Value!, op, null);
            }
            catch (Exception ex)
            {
                var msg = op switch
                {
                    HeaderOp.Install => "InstallHeader failed: ",
                    HeaderOp.Refresh => "RefreshHeader failed: ",
                    _ => "RemoveHeader failed: "
                };
                try { MessageBox.Show(msg + ex.Message, Caption); } catch { }
                return false;
            }
        }

        // 스펙을 받아서 컬럼 순서를 “강제”할 수도 있는 본체
        private static bool ExecuteHeaderPipeline(Excel.Worksheet ws, HeaderOp op, HeaderSpec? spec)
        {
            // 1. Remove: 마커가 있으면 지움
            if (op == HeaderOp.Remove)
            {
                if (XqlSheet.TryGetHeaderMarker(ws, out var hdr))
                {
                    ClearHeaderUi(ws, hdr, removeMarker: true);
                    InvalidateHeaderCache(ws.Name);
                }
                return true;
            }

            var sheetSvc = XqlAddIn.Sheet;
            if (sheetSvc == null) { /*...*/ return false; }

            // 2. Install: 이미 있으면 중단
            if (op == HeaderOp.Install && XqlSheet.TryGetHeaderMarker(ws, out _))
            {
                try { MessageBox.Show("이미 이 시트에는 헤더가 설치되어 있습니다.\r\n헤더를 제거한 뒤 다시 시도하세요.", Caption, MessageBoxButtons.OK, MessageBoxIcon.Warning); } catch { }
                return false;
            }

            // 3. 헤더 범위 결정
            Excel.Range? hdrCandidate = null;

            if (op == HeaderOp.Install)
            {
                // 설치 시에는 반드시 사용자가 선택한 영역(Selection)을 사용
                var sel = GetSelection(ws);
                if (sel != null)
                {
                    // 선택된 영역의 첫 행만 헤더로 사용 (다중 행 선택 시 첫 행)
                    try
                    {
                        int r = sel.Row;
                        int c1 = sel.Column;
                        int c2 = c1 + sel.Columns.Count - 1;
                        using var s = SmartCom<Excel.Range>.Wrap((Excel.Range)ws.Cells[r, c1]);
                        using var e = SmartCom<Excel.Range>.Wrap((Excel.Range)ws.Cells[r, c2]);
                        hdrCandidate = SmartCom<Excel.Range>.Wrap(ws.Range[s.Value, e.Value]).Detach();
                    }
                    catch { }
                }

                if (hdrCandidate == null)
                {
                    try { MessageBox.Show("헤더로 사용할 행을 선택(Selection)한 후 설치해주세요.", Caption, MessageBoxButtons.OK, MessageBoxIcon.Warning); } catch { }
                    return false;
                }
            }
            else // Refresh
            {
                // Refresh 시에는 기존 마커가 있어야 함
                if (!XqlSheet.TryGetHeaderMarker(ws, out hdrCandidate) || hdrCandidate == null)
                {
                    // 마커가 없으면 리스트 객체(표) 확인
                    var sel = GetSelection(ws);
                    if (sel != null)
                    {
                        var lo = XqlSheet.FindListObjectContaining(ws, sel);
                        if (lo?.HeaderRowRange != null) hdrCandidate = lo.HeaderRowRange;
                    }
                }

                if (hdrCandidate == null)
                {
                    try { MessageBox.Show("설치된 헤더를 찾을 수 없습니다.", Caption, MessageBoxButtons.OK, MessageBoxIcon.Warning); } catch { }
                    return false;
                }
            }

            using var hdrW = SmartCom<Excel.Range>.Wrap(hdrCandidate);

            // 마커 재바인딩 (위치 보정)
            RebindMarkerIfMoved(ws, hdrW.Value!);

            var sm = sheetSvc.GetOrCreateSheet(ws.Name);
            if (string.IsNullOrWhiteSpace(sm.KeyColumn)) sm.KeyColumn = "id";

            using (new ExcelBatchScope())
            {
                _ = NormalizeHeaderAndMark(ws, hdrW.Value!, sm, ws.Name, spec.HasValue ? spec.Value.Columns : null);
            }

            var tableName = string.IsNullOrWhiteSpace(sm.TableName) ? ws.Name : sm.TableName;
            RegisterTableSheet(tableName, ws.Name);
            InvalidateHeaderCache(ws.Name);
            return true;
        }

        // ───────────────────────── Public API (Ribbon에서 호출)
        internal static bool InstallHeader() => RunHeaderPipeline(HeaderOp.Install);
        internal static void RefreshHeader() => RunHeaderPipeline(HeaderOp.Refresh);
        internal static void RemoveHeader() => RunHeaderPipeline(HeaderOp.Remove);

        // ───────────────────────── 기존/보조 로직

        private static string ColumnTooltipFor(XqlSheet.Meta sm, string colName)
        {
            try
            {
                if (string.Equals(colName, sm.KeyColumn, StringComparison.OrdinalIgnoreCase))
                    return "INTEGER • NOT NULL • PRIMARY KEY";

                if (!string.IsNullOrWhiteSpace(colName) &&
                    sm.Columns != null &&
                    sm.Columns.TryGetValue(colName, out var ct) && ct != null)
                {
                    try { return ct.ToTooltip(); } catch { /* fall through */ }
                    return $"{ct.Kind} • {(ct.Nullable ? "NULL OK" : "NOT NULL")}";
                }
            }
            catch { /* ignore */ }

            return "TEXT • NULL OK";
        }

        internal static IReadOnlyDictionary<int, string> BuildHeaderTooltips(XqlSheet.Meta sm, Excel.Range header)
        {
            int capacity = 1;
            try { capacity = Math.Max(1, header?.Columns.Count ?? 0); } catch { capacity = 1; }

            var tips = new Dictionary<int, string>(capacity);
            if (header == null) return tips;

            int cols = 0;
            try { cols = header.Columns.Count; } catch { cols = 0; }
            for (int i = 1; i <= cols; i++)
            {
                using var h = SmartCom<Excel.Range>.Wrap((Excel.Range)header.Cells[1, i]);
                string? colName = null;
                try { colName = (h.Value?.Value2 as string)?.Trim(); } catch { colName = null; }
                if (string.IsNullOrEmpty(colName))
                {
                    try { colName = XqlCommon.ColumnIndexToLetter(h.Value!.Column); } catch { colName = null; }
                }
                tips[i] = ColumnTooltipFor(sm, colName ?? "");
            }
            return tips;
        }

        internal static void ShowHeaderInfo()
        {
            using var wsW = SmartCom<Excel.Worksheet>.Wrap((Excel.Worksheet)XqlAddIn.App!.ActiveSheet);
            if (wsW.Value == null) return;

            // [FIX] GetHeaderOrFallback 대신 TryGetHeaderMarker 사용
            if (!XqlSheet.TryGetHeaderMarker(wsW.Value, out var headerRange, out var names))
            {
                try { MessageBox.Show("헤더를 찾을 수 없습니다.", "XQLite"); } catch { }
                return;
            }

            using var headerW = SmartCom<Excel.Range>.Wrap(headerRange);

            try
            {
                RebindMarkerIfMoved(wsW.Value, headerW.Value!); // 마커 갱신

                var sheet = XqlAddIn.Sheet!;
                var sm = sheet.GetOrCreateSheet(wsW.Value.Name);
                var sb = new System.Text.StringBuilder();
                var addr = headerW?.Value!.Address[true, true, Excel.XlReferenceStyle.xlA1, false];
                sb.AppendLine($"{wsW.Value.Name}!{addr}");
                sb.AppendLine($"Start: Col {XqlCommon.ColumnIndexToLetter(headerW!.Value!.Column)} ({headerW.Value.Column}), Row {headerW.Value.Row}  |  Data @ {headerW.Value.Row + 1}");
                sb.AppendLine();

                int cols = 0;
                try { cols = headerW.Value.Columns.Count; } catch { cols = 0; }

                for (int i = 1; i <= cols; i++)
                {
                    using var h = SmartCom<Excel.Range>.Wrap((Excel.Range)headerW.Value.Cells[1, i]);
                    var name = (h.Value?.Value2 as string)?.Trim();
                    if (string.IsNullOrEmpty(name)) name = XqlCommon.ColumnIndexToLetter(h.Value!.Column);

                    if (sm.Columns.TryGetValue(name!, out var ct))
                        sb.AppendLine($"{wsW.Value.Name}.{name}\r\n{ct.ToTooltip()}");
                    else
                        sb.AppendLine($"{wsW.Value.Name}.{name}\r\nTEXT • NULL OK");

                    sb.AppendLine();
                }
                try { MessageBox.Show(sb.ToString().TrimEnd(), "XQLite"); } catch { }
            }
            catch (Exception ex) { try { MessageBox.Show("ShowMetaHeaderInfo failed: " + ex.Message, "XQLite"); } catch { } }
        }

        // [FIX] GetHeaderOrFallback -> GetHeaderSafe (Strict)
        // 이 함수는 마커나 표가 없으면 null을 반환함
        internal static Excel.Range? GetHeaderSafe(Excel.Worksheet ws)
        {
            if (XqlSheet.TryGetHeaderMarker(ws, out var hdr)) return hdr;

            // 선택 영역이 표 안에 있으면 표 헤더
            using var selW = SmartCom<Excel.Range>.Wrap(GetSelection(ws));
            if (selW.Value != null)
            {
                var lo = XqlSheet.FindListObjectContaining(ws, selW.Value);
                if (lo?.HeaderRowRange != null) return lo.HeaderRowRange;
            }
            return null;
        }

        // ───────────────────────── Header Resolve / Marker
        internal static Excel.Range? ResolveHeader(Excel.Worksheet ws, Excel.Range? sel, XqlSheet sheet)
        {
            if (ws == null) return null;
            if (sel != null)
            {
                var loSel = sel.ListObject ?? XqlSheet.FindListObjectContaining(ws, sel);
                if (loSel?.HeaderRowRange != null) return loSel.HeaderRowRange;

                int r = sel.Row; int c1 = sel.Column; int c2 = c1 + sel.Columns.Count - 1;
                using var s = SmartCom<Excel.Range>.Wrap(ws.Cells[r, c1] as Excel.Range);
                using var e = SmartCom<Excel.Range>.Wrap(ws.Cells[r, c2] as Excel.Range);
                return SmartCom<Excel.Range>.Wrap(ws.Range[s.Value, e.Value]).Detach();
            }
            return null;
        }

        internal static bool TryGetSelectedHeaderNameOrWarn(
            Excel.Worksheet ws, out string? colName, string title = "XQLite")
        {
            colName = null;
            if (!TryGetHeaderSelectedColumn(ws, out _, out var name))
            {
                try
                {
                    MessageBox.Show(
                        "컬럼 타입은 '헤더의 한 셀'을 선택한 상태에서만 변경할 수 있습니다.\r\n" +
                        "헤더(1행)에서 해당 컬럼명을 클릭하고 다시 시도하세요.",
                        title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                catch { /* ignore */ }
                return false;
            }
            colName = name;
            return true;
        }

        private static bool TryGetHeaderSelectedColumn(Excel.Worksheet ws, out Excel.Range? headerCell, out string? colName)
        {
            headerCell = null; colName = null;
            if (ws == null) return false;

            var hdr = GetHeaderOrFallback(ws);
            if (hdr == null) return false;

            Excel.Range? sel = null;
            try { sel = (Excel.Range)ws.Application.Selection; } catch { }
            if (sel == null) return false;

            var inter = XqlCommon.Intersect(ws, hdr, sel);
            if (inter == null) return false;

            int cells = 1;
            try { cells = inter.Cells.Count; } catch { }
            if (cells != 1) return false;

            Excel.Range cell;
            try { cell = (Excel.Range)inter.Cells[1, 1]; } catch { return false; }

            string name = null!;
            try { name = Convert.ToString(cell.Value2)?.Trim() ?? ""; } catch { }
            if (string.IsNullOrEmpty(name))
            {
                try { name = XqlCommon.ColumnIndexToLetter(cell.Column); } catch { name = ""; }
            }
            if (string.IsNullOrEmpty(name)) return false;

            headerCell = cell;
            colName = name;
            return true;
        }

        private static Excel.Range? GetSelection(Excel.Worksheet ws)
        {
            try { return (Excel.Range)ws.Application.Selection; }
            catch { return null; }
        }

        // ───────────────────────── UI Helpers (Comments / Borders / Tooltips / Validation)

        private static List<string> BuildHeaderNames(Excel.Range header)
            => XqlSheet.ComputeHeaderNames(header);

        private static string SafeCommentText(Excel.Comment c)
        {
            try { return (c.Text() ?? "").Trim(); } catch { return ""; }
        }

        internal static void SetHeaderTooltips(Excel.Range header, IReadOnlyDictionary<int, string> tips)
        {
            if (header == null || tips == null || tips.Count == 0) return;

            using var batch = new XqlCommon.ExcelBatchScope();
            int cols = 0;
            try { cols = header.Columns.Count; } catch { cols = 0; }

            for (int i = 1; i <= cols; i++)
            {
                using var cell = SmartCom<Excel.Range>.Wrap((Excel.Range)header.Cells[1, i]);
                Excel.Comment? cmt = null;
                try
                {
                    var text = tips.TryGetValue(i, out var t) ? t : string.Empty;
                    if (!string.IsNullOrEmpty(text) && text.Length > 512)
                        text = text.Substring(0, 509) + "...";

                    if (string.IsNullOrEmpty(text))
                    {
                        try { cell.Value?.Comment?.Delete(); } catch { }
                        continue;
                    }

                    cmt = cell.Value?.Comment;
                    if (cmt != null)
                    {
                        var cur = SafeCommentText(cmt);
                        if (string.Equals(cur, text, StringComparison.Ordinal)) continue;

                        try { cmt.Text(text); }
                        catch
                        {
                            try { cmt.Delete(); } catch { }
                            try { cell.Value?.AddComment(text); } catch { /* ignore */ }
                        }
                    }
                    else
                    {
                        try { cell.Value?.AddComment(text); } catch { /* ignore */ }
                    }
                }
                finally { /* RCW는 GC 위임 */ }
            }
        }

        internal static void RefreshTooltipsIfHeaderEdited(Excel.Worksheet ws, Excel.Range target)
        {
            if (ws == null || target == null) return;
            var sheetSvc = XqlAddIn.Sheet; if (sheetSvc == null) return;

            Excel.Range? marker = null;
            bool isHeaderEdit = false;
            string sheetName = ws.Name;

            try
            {
                if (XqlSheet.TryGetHeaderMarker(ws, out marker))
                {
                    using var inter = SmartCom<Excel.Range>.Wrap(ws.Application.Intersect(marker, target));
                    isHeaderEdit = inter.Value != null;
                }

                if (!isHeaderEdit)
                {
                    var lo = XqlSheet.FindListObjectContaining(ws, target);
                    var hdr = lo?.HeaderRowRange;
                    if (hdr != null)
                    {
                        using var hit = SmartCom<Excel.Range>.Wrap(XqlCommon.Intersect(ws, hdr, target));
                        isHeaderEdit = hit.Value != null;
                    }
                }

                if (!isHeaderEdit) return;

                _ = XqlCommon.OnExcelThreadAsync(() =>
                {
                    using var ws2 = SmartCom<Excel.Worksheet>.Wrap(XqlSheet.FindWorksheet(sheetName));
                    if (ws2.Value == null) return (object?)null;

                    using var header2 = SmartCom<Excel.Range>.Wrap(XqlSheet.TryGetHeaderMarker(ws2.Value, out var h) ? h : null);
                    var sm = sheetSvc.GetOrCreateSheet(sheetName);
                    if (header2.Value != null)
                        ApplyHeaderUi(ws2.Value, header2.Value!, sm, withValidation: true);
                    return (object?)null;
                });
            }
            finally { /* marker는 TryGetHeaderMarker 반환이므로 여기서 해제 금지 */ }
        }

        internal static void ApplyDataValidationForHeader(Excel.Worksheet ws, Excel.Range header, XqlSheet.Meta sm)
        {
            if (ws == null || header == null || sm == null) return;

            using var batch = new ExcelBatchScope();

            int colCount = 0, hdrRow = 1, hdrCol0 = 1;
            try { colCount = header.Columns.Count; } catch { colCount = 0; }
            try { hdrRow = header.Row; } catch { hdrRow = 1; }
            try { hdrCol0 = header.Column; } catch { hdrCol0 = 1; }
            if (colCount <= 0) return;

            var lo = XqlSheet.FindListObjectContaining(ws, header);

            int firstDataRow = hdrRow + 1;
            int lastDataRow = XqlCommon.GetLastDataRowUnified(ws, header, firstDataRow, colCount);
            if (lastDataRow < firstDataRow) lastDataRow = firstDataRow;

            for (int i = 1; i <= colCount; i++)
            {
                using var h = SmartCom<Excel.Range>.Wrap((Excel.Range)header.Cells[1, i]);

                string? name = null;
                try { name = (h.Value?.Value2 as string)?.Trim(); } catch { name = null; }
                if (string.IsNullOrEmpty(name))
                {
                    int absCol = hdrCol0 + i - 1;
                    name = XqlCommon.ColumnIndexToLetter(absCol);
                }

                bool isIdCol = !string.IsNullOrWhiteSpace(sm.KeyColumn) &&
                               string.Equals(name, sm.KeyColumn, StringComparison.OrdinalIgnoreCase);

                try { if (h.Value != null) h.Value.Locked = isIdCol; } catch { }

                int absColForThis = hdrCol0 + i - 1;
                var target = ResolveColumnDataRange(ws, header, lo, absColForThis, firstDataRow, lastDataRow);

                if (target != null && target.Rows.Count > 0)
                {
                    if (isIdCol)
                    {
                        // ⬇️ 검증 제거 + 잠금만 유지
                        try { target.Validation.Delete(); } catch { }
                        try { target.Locked = true; } catch { }
                        // 헤더셀도 잠금 유지
                        try { if (h.Value != null) h.Value.Locked = true; } catch { }
                    }
                    else
                    {
                        try { target.Validation.Delete(); } catch { }
                        try { target.Locked = false; } catch { }

                        if (!string.IsNullOrEmpty(name) && sm.Columns.TryGetValue(name!, out var ct))
                        {
                            try { ApplyValidationForKind(target, ct.Kind); } catch { }
                        }
                    }
                }
            }

            ApplyProtectionForHeaderAndIdOnly(ws, header, sm);
        }

        // ─────────────────────────────────────────────────────────────────
        internal static void MarkTouchedCell(Excel.Range rg)
        {
            if (rg == null) return;
            try
            {
                var interior = rg.Interior;
                interior.Pattern = Excel.XlPattern.xlPatternSolid;
                interior.Color = 0x00CCFFCC;
            }
            catch { /* ignore */ }
        }

        internal static void MarkInvalidCell(Excel.Range rg)
        {
            if (rg == null) return;
            try
            {
                var interior = rg.Interior;
                interior.Pattern = Excel.XlPattern.xlPatternSolid;
                interior.Color = 0x00CCCCFF;
            }
            catch { /* ignore */ }
        }

        internal static void TryClearInvalidMark(Excel.Range rg) => TryClearColor(rg, 0x00CCCCFF);
        internal static void TryClearTouchedMark(Excel.Range rg) => TryClearColor(rg, 0x00CCFFCC);
        private static void TryClearColor(Excel.Range rg, int colorBgr)
        {
            if (rg == null) return;
            try
            {
                var it = rg.Interior;
                int cur = Convert.ToInt32(it.Color);
                if (cur == colorBgr)
                    it.ColorIndex = Excel.XlColorIndex.xlColorIndexNone;
            }
            catch { /* ignore */ }
        }

        internal static void RecoverSummaryBegin()
        {
            lock (_sumLock)
            {
                _sumTables = new HashSet<string>(StringComparer.Ordinal);
                _sumAffected = _sumConflicts = _sumErrors = _sumBatches = 0;
                _sumStartTicks = System.Diagnostics.Stopwatch.GetTimestamp();
            }
        }

        internal static void RecoverSummaryPush(string table, int affected, int conflicts, int errors)
        {
            lock (_sumLock)
            {
                _sumTables.Add(table ?? "");
                _sumAffected += Math.Max(0, affected);
                _sumConflicts += Math.Max(0, conflicts);
                _sumErrors += Math.Max(0, errors);
                _sumBatches++;
            }
        }

        internal static void RecoverSummaryShow(string? title = "Recover Summary")
        {
            _ = XqlCommon.OnExcelThreadAsync(() =>
            {
                using var wbW = SmartCom<Excel.Workbook>.Wrap(XqlAddIn.App!.ActiveWorkbook);
                if (wbW.Value == null) return (object?)null;

                using var wsW = SmartCom<Excel.Worksheet>.Wrap(FindOrCreateSheet(wbW.Value, "_XQL_Summary"));
                if (wsW.Value == null) return (object?)null;

                try
                {
                    wsW.Value.Cells.ClearContents();
                    wsW.Value.Cells.ClearFormats();

                    int tables = _sumTables.Count;
                    double elapsedMs = TicksToMs(System.Diagnostics.Stopwatch.GetTimestamp() - _sumStartTicks);

                    Put(wsW.Value, 1, 1, title!, bold: true, size: 16);
                    Put(wsW.Value, 3, 1, "Tables"); Put(wsW.Value, 3, 2, tables.ToString());
                    Put(wsW.Value, 4, 1, "Batches"); Put(wsW.Value, 4, 2, _sumBatches.ToString());
                    Put(wsW.Value, 5, 1, "Affected Rows"); Put(wsW.Value, 5, 2, _sumAffected.ToString());
                    Put(wsW.Value, 6, 1, "Conflicts"); Put(wsW.Value, 6, 2, _sumConflicts.ToString());
                    Put(wsW.Value, 7, 1, "Errors"); Put(wsW.Value, 7, 2, _sumErrors.ToString());
                    Put(wsW.Value, 8, 1, "Elapsed (ms)"); Put(wsW.Value, 8, 2, elapsedMs.ToString("0"));

                    using var box = SmartCom<Excel.Range>.Wrap(wsW.Value.Range[wsW.Value.Cells[1, 1], wsW.Value.Cells[9, 3]]);
                    try
                    {
                        var interior = box.Value!.Interior;
                        interior.Pattern = Excel.XlPattern.xlPatternSolid;
                        interior.Color = 0x00F0F0F0;
                        box.Value!.Borders.LineStyle = Excel.XlLineStyle.xlContinuous;
                    }
                    catch { }

                    ((Excel.Range)wsW.Value.Columns["A:C"]).AutoFit();
                }
                catch { }

                return (object?)null;

                static void Put(Excel.Worksheet w, int r0, int c0, string text, bool bold = false, int? size = null)
                {
                    using var cell = SmartCom<Excel.Range>.Wrap((Excel.Range)w.Cells[r0, c0]);
                    if (cell.Value == null) return;
                    cell.Value.Value2 = text;
                    if (bold) cell.Value.Font.Bold = true;
                    if (size.HasValue) cell.Value.Font.Size = size.Value;
                }

                static double TicksToMs(long ticks)
                {
                    double freq = System.Diagnostics.Stopwatch.Frequency;
                    return ticks * 1000.0 / freq;
                }
            });
        }

        internal static void AppendConflicts(IEnumerable<object>? conflicts)
        {
            if (conflicts == null) return;
            var items = conflicts.ToList();
            if (items.Count == 0) return;

            _ = XqlCommon.OnExcelThreadAsync(() =>
            {
                using var wbW = SmartCom<Excel.Workbook>.Wrap(XqlAddIn.App!.ActiveWorkbook);
                if (wbW.Value == null) return (object?)null;

                using var wsW = SmartCom<Excel.Worksheet>.Wrap(FindOrCreateSheet(wbW.Value, "_XQL_Conflicts"));
                if (wsW.Value == null) return (object?)null;

                try
                {
                    // 표 존재 여부를 이름으로 우선 확인
                    Excel.ListObject? lo = null;
                    try
                    {
                        lo = wsW.Value.ListObjects
                             .Cast<Excel.ListObject?>()
                             .FirstOrDefault(t => string.Equals(t?.Name, "_XQL_Conflicts_Table", StringComparison.OrdinalIgnoreCase));
                    }
                    catch { lo = null; }

                    if (lo == null)
                    {
                        // 헤더 및 표 최초 생성
                        string[] headers = { "Timestamp", "Table", "RowKey", "Column", "Local", "Server", "Type", "Message", "Sheet", "Address" };
                        for (int i = 0; i < headers.Length; i++)
                            ((Excel.Range)wsW.Value.Cells[1, i + 1]).Value2 = headers[i];

                        using var hdr = SmartCom<Excel.Range>.Wrap(wsW.Value.Range[wsW.Value.Cells[1, 1], wsW.Value.Cells[1, headers.Length]]);
                        try
                        {
                            lo = wsW.Value.ListObjects.Add(Excel.XlListObjectSourceType.xlSrcRange, hdr.Value, Type.Missing, Excel.XlYesNoGuess.xlYes);
                            try { lo.Name = "_XQL_Conflicts_Table"; } catch { /* ignore */ }
                        }
                        catch { /* 표 생성 실패 시 표 없이 일반 범위에 작성 */ }
                    }

                    foreach (var cf in items)
                    {
                        Excel.Range rowRange;

                        if (lo != null)
                        {
                            // 표 내부에 행 추가
                            Excel.ListRow? lr = null;
                            try { lr = lo.ListRows.Add(); } catch { lr = null; }

                            if (lr?.Range != null)
                                rowRange = lr.Range;
                            else
                            {
                                // 표 추가 실패 시 범위 폴백
                                XqlSheet.TryGetUsedBounds(wsW.Value, out var fr, out var fc, out var lr2, out var lc2);
                                int next = Math.Max(2, (lr2 <= 1 ? 1 : lr2) + 1);
                                rowRange = wsW.Value.Range[wsW.Value.Cells[next, 1], wsW.Value.Cells[next, 10]];
                            }
                        }
                        else
                        {
                            // 표가 없으면 마지막 행 계산 후 직접 작성
                            XqlSheet.TryGetUsedBounds(wsW.Value, out var fr, out var fc, out var lr2, out var lc2);
                            int next = Math.Max(2, (lr2 <= 1 ? 1 : lr2) + 1);
                            rowRange = wsW.Value.Range[wsW.Value.Cells[next, 1], wsW.Value.Cells[next, 10]];
                        }

                        using var row = SmartCom<Excel.Range>.Wrap(rowRange);

                        string ts = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff");
                        string tbl = Prop(cf, "Table");
                        string rk = Prop(cf, "RowKey");
                        string col = Prop(cf, "Column");
                        string msg = Prop(cf, "Message");

                        string kind = Prop(cf, "Kind");

                        // 구버전/옵셔널 대비 백업 경로 포함
                        string localVer = Prop(cf, "LocalVersion");
                        if (string.IsNullOrWhiteSpace(localVer)) localVer = Prop(cf, "Local");

                        string serverVer = Prop(cf, "ServerVersion");
                        if (string.IsNullOrWhiteSpace(serverVer)) serverVer = Prop(cf, "Server");

                        string sh = Prop(cf, "Sheet");
                        string addr = Prop(cf, "Address");

                        ((Excel.Range)row.Value!.Cells[1, 1]).Value2 = ts;
                        ((Excel.Range)row.Value!.Cells[1, 2]).Value2 = tbl;
                        ((Excel.Range)row.Value!.Cells[1, 3]).Value2 = rk;
                        ((Excel.Range)row.Value!.Cells[1, 4]).Value2 = col;
                        ((Excel.Range)row.Value!.Cells[1, 5]).Value2 = localVer;   // ✅ LocalVersion
                        ((Excel.Range)row.Value!.Cells[1, 6]).Value2 = serverVer;  // ✅ ServerVersion
                        ((Excel.Range)row.Value!.Cells[1, 7]).Value2 = kind;       // ✅ Kind
                        ((Excel.Range)row.Value!.Cells[1, 8]).Value2 = msg;
                        ((Excel.Range)row.Value!.Cells[1, 9]).Value2 = sh;
                        ((Excel.Range)row.Value!.Cells[1, 10]).Value2 = addr;

                        try
                        {
                            var interior = row.Value!.Interior;
                            interior.Pattern = Excel.XlPattern.xlPatternSolid;
                            interior.Color = 0x00CCCCFF;
                        }
                        catch { }

                        if (!string.IsNullOrWhiteSpace(sh) && !string.IsNullOrWhiteSpace(addr))
                        {
                            try
                            {
                                string subAddr = $"'{sh.Replace("'", "''")}'!{addr}";
                                wsW.Value.Hyperlinks.Add(Anchor: row.Value!.Cells[1, 10], Address: "", SubAddress: subAddr, TextToDisplay: addr);
                            }
                            catch { }
                        }
                    }
                }
                catch { }

                return (object?)null;

                static string Prop(object o, string name)
                    => Convert.ToString(PropObj(o, name), CultureInfo.InvariantCulture) ?? "";
                static object? PropObj(object o, string name)
                    => o.GetType().GetProperty(name, BindingFlags.Public | BindingFlags.Instance | BindingFlags.IgnoreCase)?.GetValue(o);
            });
        }

        // ───────────────────────── 통합 엔트리: 헤더(plan) + 행 패치(patches)
        internal static void ApplyPlanAndPatches(IReadOnlyDictionary<string, List<string>>? plan, IReadOnlyList<RowPatch>? patches)
        {
            if ((plan == null || plan.Count == 0) && (patches == null || patches.Count == 0))
                return;

            var tables = new HashSet<string>(StringComparer.Ordinal);
            if (plan is { Count: > 0 })
                foreach (var t in plan.Keys.Where(s => !string.IsNullOrWhiteSpace(s))) tables.Add(t);
            if (patches is { Count: > 0 })
                foreach (var t in patches.Select(p => p.Table).Where(s => !string.IsNullOrWhiteSpace(s))) tables.Add(t);

            var serverColsByTable = new Dictionary<string, List<ColumnInfo>>(StringComparer.Ordinal);
            try
            {
                if (XqlAddIn.Backend is IXqlBackend be)
                {
                    foreach (var tbl in tables)
                    {
                        try { serverColsByTable[tbl] = be.GetTableColumns(tbl).GetAwaiter().GetResult(); }
                        catch { }
                    }
                }
            }
            catch { }

            _ = XqlCommon.OnExcelThreadAsync(() =>
            {
                using var _batch = new XqlCommon.ExcelBatchScope();

                // 1) plan: 원하는 컬럼 스펙으로 각 테이블 헤더를 정확히 정렬·보장
                //    ⚠️ 새 시트 자동 생성 금지 — 존재하는 시트에서만 수행
                if (plan is { Count: > 0 })
                {
                    foreach (var (table, cols0) in plan)
                    {
                        if (string.IsNullOrWhiteSpace(table)) continue;
                        var cols = cols0?.Where(s => !string.IsNullOrWhiteSpace(s)).ToList() ?? new List<string>();
                        if (cols.Count == 0) continue;

                        string? targetSheet = null;

                        // 캐시 매핑 → 동일명 시트 → 테이블 마커 매핑 순
                        if (TryGetCachedSheetForTable(table, out var cached)) targetSheet = cached;
                        if (targetSheet == null) targetSheet = XqlSheet.FindWorksheet(table)?.Name;
                        if (targetSheet == null)
                        {
                            using var wsByTable = SmartCom<Excel.Worksheet>.Wrap(XqlSheet.FindWorksheetByTable(table, out _));
                            targetSheet = wsByTable.Value?.Name;
                        }

                        if (string.IsNullOrWhiteSpace(targetSheet))
                            continue; // ❌ 존재하지 않으면 건드리지 않음

                        using (var wsW2 = SmartCom<Excel.Worksheet>.Wrap(XqlSheet.FindWorksheet(targetSheet!)))
                        {
                            if (wsW2.Value != null)
                            {
                                var spec = new HeaderSpec(cols);
                                ExecuteHeaderPipeline(wsW2.Value, HeaderOp.Refresh, spec);
                                RegisterTableSheet(table, wsW2.Value.Name);
                            }
                        }
                    }
                }

                // 2) 서버 스키마 → 메타 반영 + 헤더 UI/Validation 재적용
                foreach (var tbl in tables)
                {
                    try
                    {
                        using var wsW = SmartCom<Excel.Worksheet>.Wrap(XqlSheet.FindWorksheetByTable(tbl, out var smeta));
                        if (wsW.Value == null || smeta == null) continue;

                        if (serverColsByTable.TryGetValue(tbl, out var infos) && infos != null)
                            ApplyServerColumnsToMeta(smeta, infos);
                        else if (string.IsNullOrWhiteSpace(smeta.KeyColumn))
                            smeta.KeyColumn = "id";

                        var lo = XqlSheet.FindListObjectByTable(wsW.Value, tbl);
                        using var headerW = SmartCom<Excel.Range>.Wrap(lo?.HeaderRowRange ?? (XqlSheet.TryGetHeaderMarker(wsW.Value, out var m) ? m : null));

                        if (headerW.Value != null)
                        {
                            ApplyHeaderUi(wsW.Value, headerW.Value, smeta, withValidation: true);
                        }
                    }
                    catch { }
                }

                // 3) 패치 적용
                if (patches is { Count: > 0 })
                {
                    InternalApplyCore(patches);
                }

                return (object?)null;
            });
        }

        private static Excel.Range? ResolveColumnDataRange(
            Excel.Worksheet ws, Excel.Range header, Excel.ListObject? lo, int absCol,
            int firstDataRow, int lastDataRow)
        {
            // 테이블 바디 우선
            if (lo?.DataBodyRange != null)
            {
                try
                {
                    var body = lo.DataBodyRange;
                    if (body != null && body.Rows.Count > 0)
                    {
                        int rel = absCol - body.Column + 1;
                        if (rel >= 1 && rel <= body.Columns.Count)
                            return (Excel.Range)body.Columns[rel];
                    }
                }
                catch { /* ignore */ }
            }

            // 일반 범위
            try
            {
                var tl = (Excel.Range)ws.Cells[firstDataRow, absCol];
                var br = (Excel.Range)ws.Cells[Math.Max(firstDataRow, lastDataRow), absCol];
                return ws.Range[tl, br];
            }
            catch { return null; }
        }

        // XqlSheetView 내부, private helpers 영역
        private static (Excel.Range header, List<string> names) NormalizeHeaderAndMark(
            Excel.Worksheet ws, Excel.Range currentHeader, XqlSheet.Meta smeta,
            string tableName, IList<string>? specColumnsOrNull)
        {
            // 1) 헤더 구성 확정: 스펙 우선, 없으면 id 1열 보정 + 이름 재구성
            Excel.Range newHeader;
            List<string> names;

            if (specColumnsOrNull is { Count: > 0 })
            {
                newHeader = UpdateHeaderToColumns(ws, currentHeader, smeta, tableName, specColumnsOrNull);
                names = specColumnsOrNull.ToList();
            }
            else
            {
                var keyName = string.IsNullOrWhiteSpace(smeta.KeyColumn) ? "id" : smeta.KeyColumn!;
                (newHeader, names) = EnsureIdFirstAndRebuildHeader(ws, currentHeader, keyName);
                XqlAddIn.Sheet?.EnsureColumns(ws.Name, names);
            }

            // 2) UI + 마커 일괄
            ApplyHeaderUi(ws, newHeader, smeta, withValidation: true);
            XqlSheet.SetHeaderMarker(ws, newHeader);

            return (newHeader, names);
        }

        /// <summary>
        /// 헤더 영역에서 keyName 열을 첫번째로 보정하고, 새 헤더 Range와 컬럼명 목록을 반환.
        /// </summary>
        private static (Excel.Range newHeader, List<string> names) EnsureIdFirstAndRebuildHeader(
            Excel.Worksheet ws, Excel.Range header, string keyName)
        {
            if (ws == null || header == null) throw new ArgumentNullException(nameof(ws));

            using var headerW = SmartCom<Excel.Range>.Wrap(header);
            int row0 = headerW.Value!.Row, col0 = headerW.Value.Column, cols0 = headerW.Value.Columns.Count;

            var names = BuildHeaderNames(headerW.Value);

            // 1) keyName 위치 찾기
            int idIdx = names.FindIndex(n => string.Equals(n, keyName, StringComparison.OrdinalIgnoreCase));

            // 2) 없으면 1열 텍스트만 설정
            if (idIdx < 0)
            {
                using var idCell = SmartCom<Excel.Range>.Wrap((Excel.Range)ws.Cells[row0, col0]);
                try { if (idCell.Value != null) idCell.Value.Value2 = keyName; } catch { }
            }
            // 3) 있으면 헤더 텍스트만 이동(열 본문은 건드리지 않음)
            else if (idIdx != 0)
            {
                // names[ idIdx ] 를 맨 앞에 오도록 회전
                var moved = names[idIdx];
                for (int i = idIdx; i >= 1; --i) names[i] = names[i - 1];
                names[0] = moved;

                // 헤더 1행에 names 다시 기입
                var arr = new object[1, names.Count];
                for (int i = 0; i < names.Count; i++) arr[0, i] = names[i] ?? "";
                try
                {
                    using var s = SmartCom<Excel.Range>.Wrap((Excel.Range)ws.Cells[row0, col0]);
                    using var e = SmartCom<Excel.Range>.Wrap((Excel.Range)ws.Cells[row0, col0 + Math.Max(0, cols0 - 1)]);
                    using var newHdr = SmartCom<Excel.Range>.Wrap(ws.Range[s.Value, e.Value]);
                    newHdr.Value!.Value2 = arr;
                }
                catch { /* ignore */ }
            }

            // 갱신된 헤더 Range 재획득
            using var start = SmartCom<Excel.Range>.Wrap((Excel.Range)ws.Cells[row0, col0]);
            using var end = SmartCom<Excel.Range>.Wrap((Excel.Range)ws.Cells[row0, col0 + Math.Max(0, cols0 - 1)]);
            using var newHeaderW = SmartCom<Excel.Range>.Wrap(ws.Range[start.Value, end.Value]);

            var newNames = BuildHeaderNames(newHeaderW.Value!);
            return (newHeaderW.Detach()!, newNames);
        }

        // XqlSheetView.cs 안에 있는 기존 InternalApplyCore 전체를 이걸로 교체

        private static void InternalApplyCore(IReadOnlyList<RowPatch> patches)
        {
            if (patches == null || patches.Count == 0) return;

            // 여기서는 ExcelBatchScope를 만들지 않는다.
            // 이미 ApplyPlanAndPatches 쪽에서 ExcelBatchScope로 감싸고 들어오는 경로가 있고,
            // 다른 경로에서도 필요하면 바깥에서 감싸는 게 더 안전하다.

            // 1) 테이블별로 그룹
            foreach (var grp in patches.GroupBy(p => p.Table, StringComparer.OrdinalIgnoreCase))
            {
                var tableName = grp.Key;
                if (string.IsNullOrWhiteSpace(tableName)) continue;

                // 2) 워크시트 찾기 + 메타
                using var wsW = SmartCom<Excel.Worksheet>.Wrap(
                    XqlSheet.FindWorksheetByTable(tableName, out var smeta)
                    ?? XqlSheet.FindWorksheet(tableName));

                var ws = wsW?.Value;
                if (ws == null || smeta == null) continue;

                // 3) 헤더 해석 (메타헤더 > ListObject 헤더)
                if (!XqlSheet.TryGetHeaderMarker(ws, out var headerRange, out var headerNames))
                    continue;

                using var headerW = SmartCom<Excel.Range>.Wrap(headerRange);
                var header = headerW?.Value;
                if (header == null || headerNames == null || headerNames.Count == 0)
                    continue;

                var keyName = string.IsNullOrWhiteSpace(smeta.KeyColumn) ? "id" : smeta.KeyColumn!;

                // 3-1) 패치에서 실제로 사용되는 서버 컬럼 집합
                var serverCols = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (var p in grp)
                {
                    if (p.Deleted || p.Cells == null) continue;
                    foreach (var k in p.Cells.Keys)
                    {
                        if (!string.IsNullOrWhiteSpace(k))
                            serverCols.Add(k);
                    }
                }
                serverCols.Add(keyName);

                // 3-2) 필요 시 헤더를 서버 컬럼 기준으로 재구성
                //  - 기존 헤더가 폴백(A,B,C...) 이거나
                //  - 서버 컬럼과 전혀 겹치지 않는 경우에만 재작성
                bool needCreateHeader =
                    headerNames.Count == 0 ||
                    XqlSheet.IsFallbackLetterHeader(header) ||
                    !headerNames.Any(h => serverCols.Contains(h));

                Excel.Range effectiveHeader = header;
                var effectiveNames = headerNames;

                if (needCreateHeader && serverCols.Count > 0)
                {
                    var ordered = new List<string>(serverCols.Count);
                    if (serverCols.Contains(keyName))
                        ordered.Add(keyName);

                    ordered.AddRange(
                        serverCols
                            .Where(c => !string.Equals(c, keyName, StringComparison.OrdinalIgnoreCase))
                            .OrderBy(c => c, StringComparer.OrdinalIgnoreCase)
                    );

                    effectiveHeader = UpdateHeaderToColumns(ws, header, smeta, tableName, ordered);
                    effectiveNames = ordered;
                }

                if (effectiveNames.Count == 0)
                    continue;

                // 메타에도 컬럼 등록(컬럼 DROP 보호 로직 등에서 사용)
                try
                {
                    XqlAddIn.Sheet!.EnsureColumns(ws.Name, serverCols.ToArray());
                }
                catch { }

                // 4) 헤더 이름 -> 절대 열 인덱스 매핑
                var colMap = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < effectiveNames.Count; i++)
                {
                    var name = (effectiveNames[i] ?? string.Empty).Trim();
                    if (name.Length == 0) continue;
                    colMap[name] = effectiveHeader.Column + i;
                }

                // 5) 키 컬럼 절대 인덱스
                int keyIdx1 = XqlSheet.FindKeyColumnIndex(effectiveNames, keyName);
                if (keyIdx1 <= 0) keyIdx1 = 1;
                int keyAbsCol = effectiveHeader.Column + keyIdx1 - 1;

                int headerRow = effectiveHeader.Row;
                int firstDataRow = headerRow + 1;
                int lastDataRow = XqlCommon.GetLastDataRowUnified(ws, effectiveHeader, firstDataRow, effectiveNames.Count);

                // 6) 시트에 이미 있는 (row_key -> 엑셀 행번호) 맵을 한 번만 스캔해서 만든다.
                var rowMap = new Dictionary<string, int>(StringComparer.Ordinal);
                if (lastDataRow >= firstDataRow)
                {
                    Excel.Range? keyRange = null;
                    try
                    {
                        keyRange = ws.Range[
                            ws.Cells[firstDataRow, keyAbsCol],
                            ws.Cells[lastDataRow, keyAbsCol]
                        ];

                        var values = keyRange.Value2 as object[,];
                        if (values != null)
                        {
                            int rowCount = values.GetLength(0);
                            for (int i = 1; i <= rowCount; i++)
                            {
                                var raw = values[i, 1];
                                var rowKey = XqlCommon.Canonicalize(raw);
                                if (string.IsNullOrWhiteSpace(rowKey)) continue;

                                int excelRow = firstDataRow + i - 1;
                                if (!rowMap.ContainsKey(rowKey))
                                    rowMap[rowKey] = excelRow;
                            }
                        }
                        else
                        {
                            // 단일 셀 케이스 폴백
                            var rowKey = XqlCommon.Canonicalize(keyRange.Value2);
                            if (!string.IsNullOrWhiteSpace(rowKey))
                                rowMap[rowKey!] = firstDataRow;
                        }
                    }
                    catch { }
                    finally
                    {
                        if (keyRange != null) XqlCommon.ReleaseCom(keyRange);
                    }
                }

                // 7) 같은 row_key 에 대해 마지막 패치만 적용 (서버에서 시간순으로 오지만 안전하게 last-wins)
                var perRow = new Dictionary<string, RowPatch>(StringComparer.Ordinal);
                foreach (var p in grp)
                {
                    var rowKey = (p.RowKey as string ?? string.Empty).Trim();
                    if (rowKey.Length == 0) continue;
                    perRow[rowKey] = p;
                }

                // 8) 행 단위로 실제 적용
                foreach (var kv in perRow)
                {
                    var rowKey = kv.Key;
                    var patch = kv.Value;

                    // 8-1) 삭제 패치
                    if (patch.Deleted)
                    {
                        if (rowMap.TryGetValue(rowKey, out var rowIdx))
                        {
                            try
                            {
                                var rowRange = ws.Range[
                                    ws.Cells[rowIdx, effectiveHeader.Column],
                                    ws.Cells[rowIdx, effectiveHeader.Column + effectiveNames.Count - 1]
                                ];
                                rowRange.ClearContents();
                                XqlCommon.ReleaseCom(rowRange);
                            }
                            catch { }
                        }
                        continue;
                    }

                    // 8-2) 값이 하나도 없는 패치는 무시 (쓰레기 행 생성 방지)
                    if (patch.Cells == null || patch.Cells.Count == 0)
                        continue;

                    bool hasNonEmptyValue = patch.Cells.Any(c =>
                    {
                        var v = c.Value;
                        if (v == null) return false;
                        if (v is string s && s.Length == 0) return false;
                        return true;
                    });
                    if (!hasNonEmptyValue)
                        continue;

                    // 8-3) 해당 row_key 의 엑셀 행 찾기 / 없으면 테이블 끝에 새 행 추가
                    if (!rowMap.TryGetValue(rowKey, out var targetRow))
                    {
                        targetRow = ++lastDataRow;
                        rowMap[rowKey] = targetRow;

                        // 키 셀 먼저 써준다.
                        try
                        {
                            using var keyCell = SmartCom<Excel.Range>.Acquire(
                                () => (Excel.Range)ws.Cells[targetRow, keyAbsCol]);
                            keyCell.Value!.Value2 = rowKey;
                        }
                        catch { }
                    }

                    // 8-4) 컬럼별 값 적용
                    ApplyCells(ws, effectiveHeader, effectiveNames, colMap, targetRow, keyAbsCol, keyName, patch.Cells);
                }

                // ⚠ 여기에서 더 이상 ApplyHeaderUi 를 호출하지 않는다.
                //   - 스키마/헤더 관련 UI/Validation 은 ApplyPlanAndPatches(plan, patches) 쪽에서
                //     "플랜이 있는 경우"에만 딱 한 번 적용한다.
            }
        }

        private static Excel.Range UpdateHeaderToColumns(
            Excel.Worksheet ws, Excel.Range oldHeader, XqlSheet.Meta smeta, string tableName, IList<string> columns)
        {
            string keyName = string.IsNullOrWhiteSpace(smeta.KeyColumn) ? "id" : smeta.KeyColumn!;
            var cols = new List<string>(columns.Count + 1);
            if (!columns.Any(c => c.Equals(keyName, StringComparison.OrdinalIgnoreCase)))
                cols.Add(keyName);
            cols.AddRange(columns.Where(c => !c.Equals(keyName, StringComparison.OrdinalIgnoreCase)));

            int row0 = oldHeader.Row, col0 = oldHeader.Column;
            int oldCount = oldHeader.Columns.Count;
            int newCount = Math.Max(1, cols.Count);

            // 1) 새 헤더 폭만큼 작성
            using var s = SmartCom<Excel.Range>.Wrap((Excel.Range)ws.Cells[row0, col0]);
            using var e = SmartCom<Excel.Range>.Wrap((Excel.Range)ws.Cells[row0, col0 + newCount - 1]);
            using var newHeader = SmartCom<Excel.Range>.Wrap(ws.Range[s.Value, e.Value]);
            var arr = new object[1, newCount];
            for (int i = 0; i < newCount; i++) arr[0, i] = cols[i] ?? "";
            newHeader.Value!.Value2 = arr;

            // 2) 남는 꼬리(예: 이전 헤더가 더 길었음) 정리
            if (oldCount > newCount)
            {
                for (int j = newCount; j < oldCount; j++)
                {
                    using var cell = SmartCom<Excel.Range>.Wrap((Excel.Range)ws.Cells[row0, col0 + j]);
                    try
                    {
                        if (cell.Value != null)
                        {
                            cell.Value.Value2 = "";
                            try { cell.Value.ClearComments(); } catch { try { cell.Value.Comment?.Delete(); } catch { } }
                        }
                    }
                    catch { }
                    // 해당 열의 데이터 검증 제거
                    try
                    {
                        using var first = SmartCom<Excel.Range>.Wrap((Excel.Range)ws.Cells[row0 + 1, col0 + j]);
                        using var last = SmartCom<Excel.Range>.Wrap((Excel.Range)ws.Cells[ws.Rows.Count, col0 + j]);
                        using var below = SmartCom<Excel.Range>.Wrap(ws.Range[first.Value, last.Value]);
                        try { below.Value?.Validation.Delete(); } catch { }
                    }
                    catch { }
                }
            }

            smeta.KeyColumn = keyName;
            XqlAddIn.Sheet!.EnsureColumns(ws.Name, cols);
            XqlSheet.SetHeaderMarker(ws, newHeader.Value!);
            ApplyHeaderUi(ws, newHeader.Value!, smeta, withValidation: true);

            // 캐시 등록(헤더 변경과 동시에 맵 고정)
            RegisterTableSheet(tableName, ws.Name);

            return newHeader.Detach()!;
        }

        private static int AppendNewRow(Excel.Worksheet ws, int firstDataRow, Excel.ListObject? lo)
        {
            if (lo != null)
            {
                try
                {
                    var lr = lo.ListRows.Add();
                    var body = lo.DataBodyRange;
                    if (body != null)
                    {
                        int row = body.Row + body.Rows.Count - 1;
                        return row;
                    }
                }
                catch { /* 폴백 */ }
            }

            XqlSheet.TryGetUsedBounds(ws, out var fr, out var fc, out var lr2, out var lc2);
            int last = lr2;
            return Math.Max(firstDataRow, last + 1);
        }

        private static void ApplyCells(
            Excel.Worksheet ws,
            Excel.Range header,
            IList<string> headerNames,
            Dictionary<string, int> colMap,
            int rowIndex,
            int keyAbsCol,
            string keyName,
            IReadOnlyDictionary<string, object?> cells)
        {
            if (cells == null || cells.Count == 0) return;

            foreach (var kv in cells)
            {
                var colName = (kv.Key ?? string.Empty).Trim();
                if (colName.Length == 0) continue;

                // 키 컬럼은 서버가 관리하므로 여기서는 건드리지 않는다.
                if (colName.Equals(keyName, StringComparison.OrdinalIgnoreCase))
                    continue;

                if (!colMap.TryGetValue(colName, out var absCol))
                    continue; // 현재 헤더에 없는 컬럼이면 스킵

                try
                {
                    using var c = SmartCom<Excel.Range>.Acquire(
                        () => (Excel.Range)ws.Cells[rowIndex, absCol]);

                    var v = kv.Value;
                    if (v is DateTime dt)
                        c.Value!.Value2 = dt;
                    else
                        c.Value!.Value2 = v ?? null;
                }
                catch { }
            }
        }

        private static void SafeDeleteRow(Excel.Worksheet ws, int row)
        {
            try { ((Excel.Range)ws.Rows[row]).Delete(); }
            catch { }
        }

        private static Excel.Worksheet FindOrCreateSheet(Excel.Workbook wb, string name)
        {
            foreach (Excel.Worksheet s in wb.Worksheets)
            {
                if (string.Equals(s.Name, name, StringComparison.Ordinal))
                    return s;
            }
            var created = (Excel.Worksheet)wb.Worksheets.Add();
            created.Name = name;
            created.Move(After: wb.Worksheets[wb.Worksheets.Count]);
            return created;
        }

        /// <summary>
        /// ❗헤더 외곽선 적용: 보호 시트에서도 안전하게 동작하도록 Unprotect → Edge Border → 재보호
        /// </summary>
        private static void ApplyHeaderOutlineBorder(Excel.Worksheet ws, Excel.Range header)
        {
            if (ws == null || header == null) return;

            using var batch = new ExcelBatchScope();

            (Excel.ListObject? lo, string? styleBak, bool styleChanged) = (null, null, false);
            try
            {
                lo = XqlSheet.FindListObjectContaining(ws, header);
                if (lo?.HeaderRowRange != null)
                {
                    try
                    {
                        styleBak = lo.TableStyle as string ?? "";
                        if (!string.IsNullOrEmpty(styleBak))
                        {
                            lo.TableStyle = "";
                            lo.ShowTableStyleFirstColumn = false;
                            lo.ShowTableStyleLastColumn = false;
                            lo.ShowTableStyleRowStripes = false;
                            lo.ShowTableStyleColumnStripes = false;
                            styleChanged = true;
                        }
                    }
                    catch { /* 무음 */ }
                }
            }
            catch { /* 무음 */ }

            bool reprotect = false;
            try
            {
                if (ws.ProtectContents)
                {
                    bool canFormat = false;
                    try
                    {
                        var p = ws.Protection;
                        canFormat = (p?.AllowFormattingCells == true) || (p?.AllowFormattingColumns == true);
                    }
                    catch { /* ignore */ }

                    if (!canFormat)
                    {
                        try { ws.Unprotect(""); reprotect = true; } catch { /* ignore */ }
                    }
                }
            }
            catch { /* ignore */ }

            try { ws.Application.CutCopyMode = 0; } catch { }

            bool ok = TrySetEdgesOnRange(header);
            if (!ok) ok = TrySetEdgesPerCell(header);

            if (reprotect)
            {
                try { EnsureSheetProtectedUiOnly(ws); } catch { /* ignore */ }
            }
            if (styleChanged && lo != null)
            {
                try
                {
                    lo.TableStyle = styleBak ?? "";
                    lo.ShowTableStyleFirstColumn = false;
                    lo.ShowTableStyleLastColumn = false;
                    lo.ShowTableStyleRowStripes = false;
                    lo.ShowTableStyleColumnStripes = false;
                }
                catch { /* ignore */ }
            }

            static bool TrySetEdgesOnRange(Excel.Range rng)
            {
                try { if ((long)rng.CountLarge == 0) return true; } catch { }

                try
                {
                    var areas = rng.Areas;
                    if (areas != null && areas.Count > 1)
                    {
                        foreach (Excel.Range a in areas)
                        {
                            try { if (!TrySetEdgesSingle(a)) return false; }
                            finally { ReleaseCom(a); }
                        }
                        return true;
                    }
                }
                catch { }

                return TrySetEdgesSingle(rng);

                static bool TrySetEdgesSingle(Excel.Range r)
                {
                    try
                    {
                        var bs = r.Borders;
                        var idxs = new[]
                        {
                            Excel.XlBordersIndex.xlEdgeLeft,
                            Excel.XlBordersIndex.xlEdgeTop,
                            Excel.XlBordersIndex.xlEdgeRight,
                            Excel.XlBordersIndex.xlEdgeBottom
                        };

                        foreach (var idx in idxs)
                        {
                            try
                            {
                                var b = bs[idx];
                                if (!TrySetBorderProps(b)) return false;
                            }
                            catch { return false; }
                        }
                        try { _ = r.Address[true, true, Excel.XlReferenceStyle.xlA1, false]; } catch { }
                        return true;
                    }
                    catch { return false; }
                }

                static bool TrySetBorderProps(Excel.Border b)
                {
                    if (TryOnce(b, firstWeight: false)) return true;
                    if (TryOnce(b, firstWeight: true)) return true;
                    try { b.LineStyle = Excel.XlLineStyle.xlLineStyleNone; } catch { }
                    if (TryOnce(b, firstWeight: false)) return true;
                    return false;

                    static bool TryOnce(Excel.Border xb, bool firstWeight)
                    {
                        try
                        {
                            if (firstWeight)
                            {
                                xb.Weight = Excel.XlBorderWeight.xlThin;
                                xb.LineStyle = Excel.XlLineStyle.xlContinuous;
                            }
                            else
                            {
                                xb.LineStyle = Excel.XlLineStyle.xlContinuous;
                                xb.Weight = Excel.XlBorderWeight.xlThin;
                            }
                            try { xb.ColorIndex = Excel.XlColorIndex.xlColorIndexAutomatic; } catch { }
                            return true;
                        }
                        catch { return false; }
                    }
                }
            }

            static bool TrySetEdgesPerCell(Excel.Range headerRow)
            {
                int cols = 1;
                try { cols = headerRow.Columns.Count; } catch { cols = 1; }

                for (int i = 1; i <= cols; i++)
                {
                    Excel.Range? c = null;
                    try { c = (Excel.Range)headerRow.Cells[1, i]; } catch { continue; }
                    if (c == null) continue;

                    if (!SafeEdge(c, Excel.XlBordersIndex.xlEdgeTop)) return false;
                    if (!SafeEdge(c, Excel.XlBordersIndex.xlEdgeBottom)) return false;
                    if (i == 1 && !SafeEdge(c, Excel.XlBordersIndex.xlEdgeLeft)) return false;
                    if (i == cols && !SafeEdge(c, Excel.XlBordersIndex.xlEdgeRight)) return false;
                }
                return true;

                static bool SafeEdge(Excel.Range c, Excel.XlBordersIndex idx)
                {
                    try
                    {
                        var b = c.Borders[idx];
                        try
                        {
                            b.LineStyle = Excel.XlLineStyle.xlContinuous;
                            b.Weight = Excel.XlBorderWeight.xlThin;
                        }
                        catch
                        {
                            try { b.Weight = Excel.XlBorderWeight.xlThin; b.LineStyle = Excel.XlLineStyle.xlContinuous; }
                            catch { return false; }
                        }
                        try { b.ColorIndex = Excel.XlColorIndex.xlColorIndexAutomatic; } catch { }
                        return true;
                    }
                    catch { return false; }
                }
            }
        }

        private static void ClearHeaderUi(Excel.Worksheet ws, Excel.Range? header, bool removeMarker = false)
        {
            using var hdrW = SmartCom<Excel.Range>.Wrap(header ?? (XqlSheet.TryGetHeaderMarker(ws, out var m) ? m : null));
            if (hdrW.Value == null) return;

            bool needReprotect = false;
            try
            {
                if (ws.ProtectContents)
                {
                    ws.Unprotect(Type.Missing);
                    needReprotect = true;
                }
            }
            catch { }

            foreach (Excel.Range cell in hdrW.Value.Cells)
            {
                try
                {
                    try { cell.ClearComments(); } catch { try { cell.Comment?.Delete(); } catch { } }
                }
                catch { /* ignore */ }
            }

            try
            {
                var bs = hdrW.Value.Borders;
                var idxs = new[]
                {
                    Excel.XlBordersIndex.xlEdgeLeft, Excel.XlBordersIndex.xlEdgeTop,
                    Excel.XlBordersIndex.xlEdgeRight, Excel.XlBordersIndex.xlEdgeBottom,
                    Excel.XlBordersIndex.xlInsideHorizontal, Excel.XlBordersIndex.xlInsideVertical
                };
                foreach (var idx in idxs)
                {
                    try { bs[idx].LineStyle = Excel.XlLineStyle.xlLineStyleNone; } catch { }
                }
            }
            catch { }

            try
            {
                foreach (Excel.Range h in hdrW.Value.Cells)
                {
                    using var first = SmartCom<Excel.Range>.Wrap((Excel.Range)h.Offset[1, 0]);
                    using var last = SmartCom<Excel.Range>.Wrap((Excel.Range)ws.Cells[ws.Rows.Count, h.Column]);
                    using var col = SmartCom<Excel.Range>.Wrap(ws.Range[first.Value, last.Value]);
                    try { col.Value?.Validation.Delete(); } catch { }

                    if (col.Value != null)
                    {
                        foreach (Excel.Range c in col.Value.Cells)
                        {
                            try { TryClearInvalidMark(c); TryClearTouchedMark(c); }
                            catch { }
                        }
                    }
                }
            }
            catch { }

            if (removeMarker) XqlSheet.ClearHeaderMarker(ws);

            if (needReprotect)
            {
                try { EnsureSheetProtectedUiOnly(ws); } catch { }
            }
        }

        private static Excel.Range ColBelowToEnd(Excel.Worksheet ws, Excel.Range h)
        {
            using var first = SmartCom<Excel.Range>.Wrap((Excel.Range)h.Offset[1, 0]);
            using var last = SmartCom<Excel.Range>.Wrap((Excel.Range)ws.Cells[ws.Rows.Count, h.Column]);
            return SmartCom<Excel.Range>.Wrap(ws.Range[first.Value, last.Value]).Detach()!;
        }

        private static void ApplyValidationForKind(Excel.Range rng, XqlSheet.ColumnKind kind)
        {
            if (rng == null) return;

            try
            {
                var areas = rng.Areas;
                if (areas != null && areas.Count > 1)
                {
                    foreach (Excel.Range a in areas)
                    {
                        try { ApplyValidationForKind(a, kind); }
                        finally { ReleaseCom(a); }
                    }
                    return;
                }
            }
            catch { /* ignore */ }

            using var wsW = SmartCom<Excel.Worksheet>.Wrap(rng.Worksheet);
            var ws = wsW.Value;
            bool needReprotect = false;
            try
            {
                if (ws != null && ws.ProtectContents)
                {
                    needReprotect = true;
                    ws.Unprotect(Type.Missing);
                }
            }
            catch { /* ignore */ }

            try
            {
                try
                {
                    if ((long)rng.CountLarge == 0) return;
                }
                catch { /* ignore */ }

                try { rng.Validation?.Delete(); } catch { }

                using var vW = XqlCommon.SmartCom<Excel.Validation>.Wrap(rng.Validation);
                if (vW.Value == null) return;

                bool added = false;

                switch (kind)
                {
                    case XqlSheet.ColumnKind.Int:
                        vW.Value.Add(
                            Excel.XlDVType.xlValidateWholeNumber,
                            Excel.XlDVAlertStyle.xlValidAlertStop,
                            Excel.XlFormatConditionOperator.xlBetween,
                            (double)int.MinValue, (double)int.MaxValue);
                        vW.Value.IgnoreBlank = true;
                        vW.Value.ErrorTitle = "정수만 허용";
                        vW.Value.ErrorMessage = "이 열은 정수만 입력할 수 있습니다.";
                        added = true;
                        break;

                    case XqlSheet.ColumnKind.Real:
                        vW.Value.Add(
                            Excel.XlDVType.xlValidateDecimal,
                            Excel.XlDVAlertStyle.xlValidAlertStop,
                            Excel.XlFormatConditionOperator.xlBetween,
                            -1e307, 1e307);
                        vW.Value.IgnoreBlank = true;
                        vW.Value.ErrorTitle = "실수만 허용";
                        vW.Value.ErrorMessage = "이 열은 실수/숫자만 입력할 수 있습니다.";
                        added = true;
                        break;

                    case XqlSheet.ColumnKind.Bool:
                        string listSep = ",";
                        try
                        {
                            if (XqlAddIn.App!.International[Excel.XlApplicationInternational.xlListSeparator] is string s && s.Length > 0)
                                listSep = s;
                        }
                        catch { }
                        vW.Value.Add(
                            Excel.XlDVType.xlValidateList,
                            Excel.XlDVAlertStyle.xlValidAlertStop,
                            Type.Missing, $"TRUE{listSep}FALSE", Type.Missing);
                        vW.Value.IgnoreBlank = true;
                        vW.Value.ErrorTitle = "BOOL만 허용";
                        vW.Value.ErrorMessage = "이 열은 TRUE 또는 FALSE만 입력할 수 있습니다.";
                        added = true;
                        break;

                    case XqlSheet.ColumnKind.Date:
                        double dmin = new DateTime(1900, 1, 1).ToOADate();
                        double dmax = new DateTime(9999, 12, 31).ToOADate();
                        vW.Value.Add(
                            Excel.XlDVType.xlValidateDate,
                            Excel.XlDVAlertStyle.xlValidAlertStop,
                            Excel.XlFormatConditionOperator.xlBetween,
                            dmin, dmax);
                        vW.Value.IgnoreBlank = true;
                        vW.Value.ErrorTitle = "날짜만 허용";
                        vW.Value.ErrorMessage = "이 열은 날짜 형식만 입력할 수 있습니다.";
                        added = true;
                        break;

                    default:
                        added = false;
                        break;
                }

                if (added)
                {
                    try { vW.Value.ShowError = true; } catch { }
                    try { vW.Value.ShowInput = false; } catch { }
                }
            }
            finally
            {
#if FIXME1 // #FIXME infinity loop
                if (needReprotect && ws != null)
                    try
                    {
                        using var headerW = SmartCom<Excel.Range>.Wrap(GetHeaderOrFallback(ws));
                        var sm = XqlAddIn.Sheet?.GetOrCreateSheet(ws.Name);
                        if (headerW.Value != null && sm != null)
                            ApplyProtectionForHeaderAndIdOnly(ws, headerW.Value, sm);
                        else
                            EnsureSheetProtectedUiOnly(ws);
                    }
                    catch { }
#endif
            }
        }

        internal static Excel.Range? GetHeaderOrFallback(Excel.Worksheet ws)
        {
            if (XqlSheet.TryGetHeaderMarker(ws, out var hdr)) return hdr;
            using var selW = SmartCom<Excel.Range>.Wrap(GetSelection(ws));
            return ResolveHeader(ws, selW.Value, XqlAddIn.Sheet!) ?? (XqlSheet.TryGetHeaderMarker(ws, out var m) ? m : null);
        }

        private static void RebindMarkerIfMoved(Excel.Worksheet ws, Excel.Range candidate)
        {
            if (XqlSheet.TryGetHeaderMarker(ws, out var old))
            {
                if (!XqlSheet.IsSameRange(old!, candidate)) 
                    XqlSheet.SetHeaderMarker(ws, candidate);
            }
            else
            {
                XqlSheet.SetHeaderMarker(ws, candidate);
            }
        }

        // 단일 진입점: 헤더 UI(툴팁/테두리/유효성/보호)
        internal static void ApplyHeaderUi(Excel.Worksheet ws, Excel.Range header, XqlSheet.Meta sm, bool withValidation)
        {
            if (ws == null || header == null || sm == null) return;

            using (new XqlCommon.ExcelBatchScope())
            {
                var tips = BuildHeaderTooltips(sm, header);
                SetHeaderTooltips(header, tips);
                ApplyHeaderOutlineBorder(ws, header);
                if (withValidation)
                    ApplyDataValidationForHeader(ws, header, sm);
            }
        }

        /// <summary>
        /// (단순화) ID 컬럼은 Validation을 만들지 않음. 기존 Validation은 제거하고 잠금만 유지.
        /// </summary>
        internal static void ApplyIdBlockedValidation(Excel.Range rng)
        {
            if (rng == null) return;
            try { rng.Validation?.Delete(); } catch { }
            try
            {
                var ws = rng.Worksheet as Excel.Worksheet;
                if (ws != null && ws.ProtectContents)
                {
                    try { ws.Unprotect(Type.Missing); } catch { }
                }
            }
            catch { }
            try { rng.Locked = true; } catch { }
            try
            {
                var ws = rng.Worksheet as Excel.Worksheet;
                if (ws != null)
                {
                    using var headerW = SmartCom<Excel.Range>.Wrap(GetHeaderOrFallback(ws));
                    var sm = XqlAddIn.Sheet?.GetOrCreateSheet(ws.Name);
                    if (headerW.Value != null && sm != null)
                        ApplyProtectionForHeaderAndIdOnly(ws, headerW.Value, sm);
                    else
                        EnsureSheetProtectedUiOnly(ws);
                }
            }
            catch { }
        }

        private static void EnsureSheetProtectedUiOnly(Excel.Worksheet ws, bool allowSelectLocked = true)
        {
            try { ws.Unprotect(Type.Missing); } catch { }
            try
            {
                ws.Protect(
                    Password: Type.Missing,
                    DrawingObjects: false,
                    Contents: true,
                    Scenarios: false,
                    UserInterfaceOnly: true,
                    AllowFormattingCells: true,
                    AllowFormattingColumns: true,
                    AllowFiltering: true,
                    AllowSorting: true
                );

                ws.EnableSelection = allowSelectLocked
                    ? Excel.XlEnableSelection.xlNoRestrictions
                    : Excel.XlEnableSelection.xlUnlockedCells;
            }
            catch { }
        }

        internal static void ApplyProtectionForHeaderAndIdOnly(Excel.Worksheet ws, Excel.Range header, XqlSheet.Meta sm)
        {
            if (ws == null || header == null || sm == null) return;

            // 1) 일단 보호 해제
            try { ws.Unprotect(Type.Missing); } catch { }

            // 2) 시트 전체를 편집 가능 상태로 초기화
            try
            {
                ws.Cells.Locked = false;
            }
            catch
            {
                // 무시
            }

            int colCount = 0;
            try { colCount = header.Columns.Count; } catch { colCount = 0; }
            if (colCount <= 0)
            {
                EnsureSheetProtectedUiOnly(ws);
                return;
            }

            for (int i = 1; i <= colCount; i++)
            {
                using var h = SmartCom<Excel.Range>.Wrap((Excel.Range)header.Cells[1, i]);
                string? name = null;
                try { name = (h.Value?.Value2 as string)?.Trim(); } catch { }

                bool isIdCol = !string.IsNullOrWhiteSpace(sm.KeyColumn) &&
                               string.Equals(name, sm.KeyColumn, StringComparison.OrdinalIgnoreCase);

                // id 컬럼 헤더만 다시 잠금
                try
                {
                    if (h.Value != null)
                        h.Value.Locked = isIdCol;
                }
                catch { }

                // id 컬럼의 데이터 부분만 다시 잠금
                using var body = SmartCom<Excel.Range>.Wrap(ColBelowToEnd(ws, h.Value!));
                if (body.Value == null) continue;

                try
                {
                    body.Value.Locked = isIdCol;
                }
                catch { }
            }

            // 3) 보호 재적용 + 선택은 Unlocked 셀만 허용
            EnsureSheetProtectedUiOnly(ws);
        }

        // ✅ 서버 스키마 → 메타 반영 헬퍼
        private static void ApplyServerColumnsToMeta(XqlSheet.Meta smeta, IEnumerable<ColumnInfo> infos)
        {
            if (smeta == null || infos == null) return;

            string? pkName = infos.FirstOrDefault(c => c.pk)?.name;
            if (!string.IsNullOrWhiteSpace(pkName))
                smeta.KeyColumn = pkName!;
            if (string.IsNullOrWhiteSpace(smeta.KeyColumn))
                smeta.KeyColumn = "id";

            foreach (var info in infos)
            {
                var n = (info.name ?? "").Trim();
                if (n.Length == 0) continue;

                var t = (info.type ?? "").Trim().ToUpperInvariant();
                var ct = smeta.Columns.TryGetValue(n, out var cur) && cur != null ? cur : new XqlSheet.ColumnType();
                ct.Kind = t switch
                {
                    "INT" or "INTEGER" => XqlSheet.ColumnKind.Int,
                    "REAL" or "FLOAT" or "DOUBLE" or "NUMERIC" => XqlSheet.ColumnKind.Real,
                    "BOOL" or "BOOLEAN" => XqlSheet.ColumnKind.Bool,
                    "DATE" or "DATETIME" or "TIMESTAMP" => XqlSheet.ColumnKind.Date,
                    "JSON" => XqlSheet.ColumnKind.Json,
                    _ => XqlSheet.ColumnKind.Text
                };
                ct.Nullable = !info.notnull;

                smeta.SetColumn(n, ct);
            }
        }

        // ───────────────────────── 캐시/매핑
        internal static bool TryGetCachedSheetForTable(string table, out string sheetName)
            => _tableToSheet.TryGetValue(table, out sheetName!);

        internal static bool TryGetSheetNameByTable(string table, out string sheetName)
            => _tableToSheet.TryGetValue(table, out sheetName!);

        // 헤더 캐시는 제거됨 — 호환성용 no-op
        internal static void InvalidateHeaderCache(string sheetName) { /* no-op */ }

        internal static void RegisterTableSheet(string table, string sheetName)
        {
            if (!string.IsNullOrWhiteSpace(table) && !string.IsNullOrWhiteSpace(sheetName))
                _tableToSheet[table] = sheetName;
        }

        internal static void UnregisterTable(string table)
        {
            if (string.IsNullOrWhiteSpace(table)) return;
            _tableToSheet.TryRemove(table, out _);
        }

        private static void ClearLockCommentIfAny(Excel.Range cell)
        {
            try
            {
                var c = cell.Comment;
                if (c == null) return;

                string text = c.Text() ?? "";
                if (text.StartsWith(LockCommentPrefix, StringComparison.Ordinal))
                {
                    c.Delete();
                }
            }
            catch
            {
                // non-fatal
            }
        }

        /// <summary>
        /// 콜라보 잠금 UI를 위해 시트가 보호 상태인지 확인.
        /// - Locked 플래그는 전혀 건드리지 않고,
        /// - ProtectContents 가 꺼져 있으면 UI 전용 보호를 켠다.
        /// </summary>
        // ─────────────────────────────────────────────────────────────────────
        private static void EnsureSheetProtectedForLocks(Excel.Worksheet ws, IDictionary<string, LockVisual>? visuals = null)
        {
            if (ws == null) return;

            try
            {
                try { ws.Unprotect(Type.Missing); } catch { }

                if (visuals != null)
                {
                    foreach (var kv in visuals)
                    {
                        var vis = kv.Value;
                        if (string.IsNullOrWhiteSpace(vis.Address)) continue;
                        Excel.Range? cell = null;
                        try { cell = ws.Range[vis.Address]; } catch { cell = null; }
                        if (cell == null) continue;
                        try { cell.Locked = !vis.IsMine; } catch { }
                    }
                }

                EnsureSheetProtectedUiOnly(ws, allowSelectLocked: true);
            }
            catch { /* non-fatal */ }
        }

        /// <summary>
        /// 한 시트의 LockInfo 목록을 서명 문자열로 변환.
        /// - ResourceKey / Owner를 대소문자 무시하고 정렬해서 순서 변화에 안정적.
        /// </summary>
        private static string BuildLockSignatureForLocks(IEnumerable<XqlCollab.LockInfo> locksForSheet)
        {
            if (locksForSheet == null) return string.Empty;
            var arr = locksForSheet
                .Where(lk => lk != null && !string.IsNullOrWhiteSpace(lk.ResourceKey))
                .Select(lk => $"{lk.ResourceKey?.Trim().ToUpperInvariant()}|{lk.Owner?.Trim().ToUpperInvariant()}")
                .OrderBy(s => s, StringComparer.Ordinal).ToArray();
            return string.Join(";", arr);
        }

        // ─────────────────────────────────────────────────────────────────────
        // ApplyCollabLocks (시안성 강화: 진한 빗금 사용)
        // ─────────────────────────────────────────────────────────────────────
        internal static void ApplyCollabLocks(
            string sheetName,
            IEnumerable<XqlCollab.LockInfo> locks,
            string myNickname)
        {
            if (string.IsNullOrWhiteSpace(sheetName)) return;

            var snapshot = (locks ?? Enumerable.Empty<XqlCollab.LockInfo>()).ToList();
            string sig = BuildLockSignatureForLocks(snapshot);

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    // 0. 깜빡임 방지
                    if (_lastLockSignaturesBySheet.TryGetValue(sheetName, out var oldSig) &&
                        string.Equals(oldSig, sig, StringComparison.Ordinal))
                    {
                        return;
                    }

                    // 1. 워크시트 준비
                    var wsRaw = XqlSheet.FindWorksheet(sheetName);
                    if (wsRaw == null) return;

                    using var wsW = SmartCom<Excel.Worksheet>.Wrap(wsRaw);
                    var ws = wsW.Value;
                    if (ws == null) return;

                    try { ws.Unprotect(Type.Missing); } catch { }

                    // 2. 이전 락 UI 정리 (Clean up) -> ★ 완벽 원복
                    if (_lastLockVisualsBySheet.TryGetValue(sheetName, out var oldVisuals) && oldVisuals != null)
                    {
                        foreach (var kv in oldVisuals)
                        {
                            var vis = kv.Value;
                            Excel.Range? cell = null;
                            try { cell = ws.Range[vis.Address]; } catch { }
                            if (cell == null) continue;

                            try
                            {
                                // (1) 테두리 제거
                                cell.Borders.LineStyle = Excel.XlLineStyle.xlLineStyleNone;

                                // (2) 배경/패턴 복원
                                try
                                {
                                    var interior = cell.Interior;

                                    // 2-1) 채우기색 복원 (ColorIndex 기준)
                                    if (vis.OriginalColorIndex == (double)Excel.XlColorIndex.xlColorIndexNone)
                                    {
                                        // 원래 "채우기 없음" 이었다면 ColorIndex만 None으로
                                        interior.ColorIndex = Excel.XlColorIndex.xlColorIndexNone;
                                    }
                                    else
                                    {
                                        // 일반 색상
                                        try { interior.ColorIndex = (Excel.XlColorIndex)vis.OriginalColorIndex; } catch { }
                                        try { interior.Color = vis.OriginalColor; } catch { }
                                    }

                                    // 2-2) 패턴 복원
                                    interior.Pattern = vis.OriginalPattern;

                                    if (vis.OriginalPattern == Excel.XlPattern.xlPatternNone)
                                    {
                                        // 패턴 없음일 경우, 패턴 색은 자동으로 돌림
                                        try { interior.PatternColorIndex = Excel.XlColorIndex.xlColorIndexAutomatic; } catch { }
                                    }
                                    else
                                    {
                                        try { interior.PatternColorIndex = (Excel.XlColorIndex)vis.OriginalPatternColorIndex; } catch { }
                                        try { interior.PatternColor = vis.OriginalPatternColor; } catch { }
                                        try { interior.PatternTintAndShade = vis.OriginalPatternTintAndShade; } catch { }
                                    }
                                }
                                catch { }

                                if (vis.OriginalPattern != Excel.XlPattern.xlPatternNone)
                                {
                                    cell.Interior.Pattern = vis.OriginalPattern;
                                    try { cell.Interior.PatternColor = vis.OriginalPatternColor; }
                                    catch { cell.Interior.PatternColorIndex = vis.OriginalPatternColorIndex; }
                                    try { cell.Interior.PatternTintAndShade = vis.OriginalPatternTintAndShade; } catch { }
                                }
                                else
                                {
                                    cell.Interior.Pattern = Excel.XlPattern.xlPatternNone;
                                }

                                // (3) 하이퍼링크 제거 및 폰트 복원
                                if (!vis.HadHyperlink)
                                {
                                    try { cell.Hyperlinks.Delete(); } catch { }
                                    try { cell.Font.Color = vis.OriginalFontColor; } catch { }
                                    try { cell.Font.Underline = vis.OriginalUnderline; } catch { }
                                }

                                // (4) Locked 복원
                                try { cell.Locked = vis.Locked; } catch { }
                            }
                            catch { }
                            finally { XqlCommon.ReleaseCom(cell); }
                        }
                    }

                    // 3. 이번 스냅샷 처리 (백업 및 Union)
                    var newVisuals = new Dictionary<string, LockVisual>(StringComparer.OrdinalIgnoreCase);
                    var rangeByOwner = new Dictionary<string, Excel.Range>(StringComparer.OrdinalIgnoreCase);

                    foreach (var lk in snapshot)
                    {
                        if (lk == null || string.IsNullOrWhiteSpace(lk.ResourceKey)) continue;
                        if (!XqlSheet.TryParse(lk.ResourceKey, out var desc)) continue;
                        if (!string.Equals(desc.Sheet, sheetName, StringComparison.OrdinalIgnoreCase)) continue;
                        if (!XqlSheet.TryResolve(desc, out var rng, out _, out _)) continue;

                        using var rngW = SmartCom<Excel.Range>.Wrap(rng);
                        if (rngW.Value == null) continue;

                        string ownerKey = lk.Owner ?? "";
                        bool isMine = string.Equals(ownerKey, myNickname, StringComparison.OrdinalIgnoreCase);

                        try
                        {
                            foreach (Excel.Range cell in rngW.Value.Cells)
                            {
                                try
                                {
                                    string addr = cell.get_Address(RowAbsolute: false, ColumnAbsolute: false);
                                    if (string.IsNullOrEmpty(addr)) continue;

                                    if (!newVisuals.TryGetValue(addr, out var vis))
                                    {
                                        vis = new LockVisual { Address = addr, Owner = ownerKey, IsMine = isMine };
                                        try { vis.Locked = (bool)cell.Locked; } catch { }

                                        // [★중요★] 배경색 및 패턴 상태 백업
                                        try
                                        {
                                            var interior = cell.Interior;
                                            vis.OriginalColorIndex = Convert.ToDouble(interior.ColorIndex);
                                            vis.OriginalColor = Convert.ToDouble(interior.Color);

                                            vis.OriginalPattern = (Excel.XlPattern)interior.Pattern;
                                            vis.OriginalPatternColorIndex = Convert.ToDouble(interior.PatternColorIndex);
                                            vis.OriginalPatternColor = Convert.ToDouble(interior.PatternColor);
                                            vis.OriginalPatternTintAndShade = interior.PatternTintAndShade;
                                        }
                                        catch { }

                                        // [폰트/링크 백업]
                                        try
                                        {
                                            vis.OriginalFontColor = (double)cell.Font.Color;
                                            vis.OriginalUnderline = (Excel.XlUnderlineStyle)cell.Font.Underline;
                                            if (cell.Hyperlinks.Count > 0) vis.HadHyperlink = true;
                                        }
                                        catch { }

                                        newVisuals[addr] = vis;
                                    }
                                    else
                                    {
                                        if (!vis.IsMine && !string.Equals(vis.Owner, ownerKey, StringComparison.OrdinalIgnoreCase))
                                            vis.Owner = ownerKey;
                                    }
                                }
                                finally { XqlCommon.ReleaseCom(cell); }
                            }
                        }
                        catch { continue; }

                        if (!rangeByOwner.ContainsKey(ownerKey))
                        {
                            rangeByOwner[ownerKey] = rngW.Detach()!;
                        }
                        else
                        {
                            try
                            {
                                var oldRange = rangeByOwner[ownerKey];
                                var newUnion = ws.Application.Union(oldRange, rngW.Value);
                                rangeByOwner[ownerKey] = newUnion;
                                XqlCommon.ReleaseCom(oldRange);
                            }
                            catch { }
                        }
                    }

                    // 4. 시각적 적용
                    foreach (var kv in rangeByOwner)
                    {
                        string owner = kv.Key;
                        bool isMine = string.Equals(owner, myNickname, StringComparison.OrdinalIgnoreCase);
                        if (isMine) ApplyGroupVisuals(kv.Value, owner, true);
                    }
                    foreach (var kv in rangeByOwner)
                    {
                        string owner = kv.Key;
                        bool isMine = string.Equals(owner, myNickname, StringComparison.OrdinalIgnoreCase);
                        if (!isMine) ApplyGroupVisuals(kv.Value, owner, false);
                    }

                    // 5. 정리
                    foreach (var r in rangeByOwner.Values) XqlCommon.ReleaseCom(r);
                    rangeByOwner.Clear();

                    // 6. 보호 및 상태 업데이트
                    EnsureSheetProtectedForLocks(ws, newVisuals);
                    _lastLockVisualsBySheet[sheetName] = newVisuals;
                    _lastLockSignaturesBySheet[sheetName] = sig;
                }
                catch { /* non-fatal */ }
            });

            void ApplyGroupVisuals(Excel.Range unionRange, string owner, bool isMine)
            {
                try
                {
                    var cellSet = new HashSet<(int, int)>();
                    string tip = isMine
                        ? $"내 잠금 (편집 가능) - {owner}"
                        : $"🔒 잠금됨 (편집 불가) - {owner}";

                    foreach (Excel.Range area in unionRange.Areas)
                    {
                        try
                        {
                            area.Locked = !isMine;

                            // 1. 패턴 적용 (★ 핵심 수정: 내 락은 Interior 건드리지 않음)
                            if (isMine)
                            {
                                // [내 락] Zero-Touch Policy
                                // 아무것도 하지 않습니다. 유저 배경색/패턴 100% 유지.
                                // (기존에 xlPatternNone으로 밀던 코드 삭제)
                            }
                            else
                            {
                                // [남 락] Gray16 점 패턴 오버레이 (배경색은 유지됨)
                                area.Interior.Pattern = Excel.XlPattern.xlPatternGray16;
                                area.Interior.PatternColor = ColorTranslator.ToOle(Color.Red);
                                try { area.Interior.PatternTintAndShade = 0; } catch { }
                            }

                            // 2. 툴팁(하이퍼링크) 적용 (★ 데이터 오염 방지)
                            foreach (Excel.Range cell in area.Cells)
                            {
                                try
                                {
                                    object? val = cell.Value2;
                                    string myAddr = cell.Address[false, false];

                                    // [핵심] TextToDisplay=" "를 사용하여 엑셀이 주소를 텍스트로 박는 것 방지
                                    // 공백 한 칸으로 생성 후 원래 값으로 덮어씀
                                    cell.Hyperlinks.Add(
                                        Anchor: cell,
                                        Address: "",
                                        SubAddress: myAddr,
                                        ScreenTip: tip,
                                        TextToDisplay: " "); // 공백 강제

                                    // [복원] 원래 값으로 즉시 덮어쓰기
                                    if (val != null)
                                        cell.Value2 = val;
                                    else
                                        cell.Value2 = ""; // 빈 셀 유지

                                    // 스타일 복원
                                    cell.Font.Underline = Excel.XlUnderlineStyle.xlUnderlineStyleNone;
                                    cell.Font.ColorIndex = Excel.XlColorIndex.xlColorIndexAutomatic;
                                }
                                finally { XqlCommon.ReleaseCom(cell); }
                            }

                            // 3. 좌표 수집 (테두리용)
                            int r1 = area.Row; int c1 = area.Column;
                            int r2 = r1 + area.Rows.Count - 1; int c2 = c1 + area.Columns.Count - 1;
                            for (int r = r1; r <= r2; r++)
                                for (int c = c1; c <= c2; c++)
                                    cellSet.Add((r, c));
                        }
                        catch { }
                        finally { XqlCommon.ReleaseCom(area); }
                    }

                    // (B) 외곽선 그리기 (실선)
                    foreach (Excel.Range area in unionRange.Areas)
                    {
                        try
                        {
                            foreach (Excel.Range cell in area.Cells)
                            {
                                try
                                {
                                    int r = cell.Row; int c = cell.Column;
                                    if (!cellSet.Contains((r - 1, c))) DrawEdge(cell, Excel.XlBordersIndex.xlEdgeTop, isMine);
                                    if (!cellSet.Contains((r + 1, c))) DrawEdge(cell, Excel.XlBordersIndex.xlEdgeBottom, isMine);
                                    if (!cellSet.Contains((r, c - 1))) DrawEdge(cell, Excel.XlBordersIndex.xlEdgeLeft, isMine);
                                    if (!cellSet.Contains((r, c + 1))) DrawEdge(cell, Excel.XlBordersIndex.xlEdgeRight, isMine);
                                }
                                finally { XqlCommon.ReleaseCom(cell); }
                            }
                        }
                        catch { }
                        finally { XqlCommon.ReleaseCom(area); }
                    }
                }
                catch { }
            }

            void DrawEdge(Excel.Range cell, Excel.XlBordersIndex idx, bool isMine)
            {
                try
                {
                    var b = cell.Borders[idx];
                    b.LineStyle = Excel.XlLineStyle.xlContinuous;
                    b.Weight = Excel.XlBorderWeight.xlThin;

                    if (isMine)
                        b.Color = ColorTranslator.ToOle(Color.FromArgb(0, 128, 0)); // 초록
                    else
                        b.Color = ColorTranslator.ToOle(Color.Red); // 빨강
                }
                catch { }
            }
        }

        // ─────────────────────────────────────────────────────────────────────
        // 저장 전 청소
        // ─────────────────────────────────────────────────────────────────────
        internal static void RemoveAllLockVisuals(Excel.Workbook wb)
        {
            if (wb == null) return;

            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                try
                {
                    string sheetName = ws.Name;
                    try { ws.Unprotect(Type.Missing); } catch { }
                    // [FIX] ws.Shapes.Item(...) 접근 시 발생하는 오류를 피하기 위해
                    // ws.Shapes 컬렉션을 확인하여 해당 이름의 도형이 있을 경우에만 Delete를 시도합니다.
                    try
                    {
                        bool found = false;
                        foreach (Excel.Shape shape in ws.Shapes)
                        {
                            if (string.Equals(shape.Name, TooltipShapeName, StringComparison.OrdinalIgnoreCase))
                            {
                                found = true;
                                break;
                            }
                        }
                        if (found)
                        {
                            ws.Shapes.Item(TooltipShapeName).Delete();
                        }
                    }
                    catch { } // 안전장치: 혹시 모를 COM 예외를 무시

                    if (_lastLockVisualsBySheet.TryGetValue(sheetName, out var visuals) && visuals != null)
                    {
                        foreach (var kv in visuals)
                        {
                            var vis = kv.Value;
                            Excel.Range? cell = null;
                            try { cell = ws.Range[vis.Address]; } catch { }
                            if (cell == null) continue;

                            try
                            {
                                cell.Borders.LineStyle = Excel.XlLineStyle.xlLineStyleNone;

                                // ★ 배경색 + 패턴 복원 로직
                                try
                                {
                                    var interior = cell.Interior;

                                    // 1) 채우기색 복원
                                    if (vis.OriginalColorIndex == (double)Excel.XlColorIndex.xlColorIndexNone)
                                    {
                                        interior.ColorIndex = Excel.XlColorIndex.xlColorIndexNone;
                                    }
                                    else
                                    {
                                        try { interior.ColorIndex = (Excel.XlColorIndex)vis.OriginalColorIndex; } catch { }
                                        try { interior.Color = vis.OriginalColor; } catch { }
                                    }

                                    // 2) 패턴 복원
                                    interior.Pattern = vis.OriginalPattern;

                                    if (vis.OriginalPattern == Excel.XlPattern.xlPatternNone)
                                    {
                                        try { interior.PatternColorIndex = Excel.XlColorIndex.xlColorIndexAutomatic; } catch { }
                                    }
                                    else
                                    {
                                        try { interior.PatternColorIndex = (Excel.XlColorIndex)vis.OriginalPatternColorIndex; } catch { }
                                        try { interior.PatternColor = vis.OriginalPatternColor; } catch { }
                                        try { interior.PatternTintAndShade = vis.OriginalPatternTintAndShade; } catch { }
                                    }
                                }
                                catch { }


                                if (vis.OriginalPattern != Excel.XlPattern.xlPatternNone)
                                {
                                    cell.Interior.Pattern = vis.OriginalPattern;
                                    try { cell.Interior.PatternColor = vis.OriginalPatternColor; }
                                    catch { cell.Interior.PatternColorIndex = vis.OriginalPatternColorIndex; }
                                    try { cell.Interior.PatternTintAndShade = vis.OriginalPatternTintAndShade; } catch { }
                                }
                                else
                                {
                                    cell.Interior.Pattern = Excel.XlPattern.xlPatternNone;
                                }

                                if (!vis.HadHyperlink)
                                {
                                    try { cell.Hyperlinks.Delete(); } catch { }
                                    try { cell.Font.Color = vis.OriginalFontColor; } catch { }
                                    try { cell.Font.Underline = vis.OriginalUnderline; } catch { }
                                }

                                try { cell.Locked = vis.Locked; } catch { }
                            }
                            catch { }
                            finally { XqlCommon.ReleaseCom(cell); }
                        }

                        _lastLockVisualsBySheet.Remove(sheetName);
                        _lastLockSignaturesBySheet.Remove(sheetName);
                    }
                }
                catch { }
            }
        }
    }
}
