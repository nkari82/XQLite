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

            // [패턴 백업]
            public Excel.XlPattern OriginalPattern = Excel.XlPattern.xlPatternNone;
            public double OriginalPatternColorIndex = (double)Excel.XlColorIndex.xlColorIndexAutomatic;
            public double OriginalPatternColor = 0;
            public object OriginalPatternTintAndShade = 0.0;

            // [하이퍼링크 & 폰트 백업] (툴팁 적용 시 덮어쓰기 때문)
            public bool HadHyperlink = false;
            public string OriginalScreenTip = "";
            public string OriginalSubAddress = "";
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
            // Remove는 별도 간단 경로
            if (op == HeaderOp.Remove)
            {
                Excel.Range? hdr = null;

                // 마커가 있으면 그것, 없으면 선택/폴백으로 해석
                if (!XqlSheet.TryGetHeaderMarker(ws, out hdr))
                {
                    using var selW = SmartCom<Excel.Range>.Wrap(GetSelection(ws));
                    hdr = ResolveHeader(ws, selW.Value, XqlAddIn.Sheet!) ?? XqlSheet.GetHeaderRange(ws);
                }

                ClearHeaderUi(ws, hdr, removeMarker: true);
                InvalidateHeaderCache(ws.Name);
                return true;
            }

            // Install / Refresh 공통 처리
            var sheetSvc = XqlAddIn.Sheet;
            if (sheetSvc == null)
            {
                try { MessageBox.Show("Sheet service not ready.", Caption); } catch { }
                return false;
            }

            // Install 시 이미 설치된 헤더가 있으면 중단
            if (op == HeaderOp.Install && XqlSheet.TryGetHeaderMarker(ws, out var any))
            {
                using var _any = SmartCom<Excel.Range>.Wrap(any);
                try
                {
                    MessageBox.Show("이미 이 시트에는 헤더가 설치되어 있습니다.\r\n헤더를 제거한 뒤 다시 시도하세요.",
                        Caption, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                catch { }
                return false;
            }

            // Install은 설치 후보(선택 1행 우선), Refresh는 마커/폴백
            Excel.Range? hdrCandidate;
            if (op == HeaderOp.Install)
            {
                if (XqlSheet.TryGetHeaderMarker(ws, out var hdr0)) hdrCandidate = hdr0;
                else
                {
                    var sel0 = GetSelection(ws);
                    if (sel0 != null)
                    {
                        try
                        {
                            int top = sel0.Row;
                            int rows = sel0.Rows.Count;
                            int cols = sel0.Columns.Count;
                            if (top == 1 && rows == 1 && cols >= 1)
                            {
                                using var s = SmartCom<Excel.Range>.Wrap((Excel.Range)ws.Cells[1, sel0.Column]);
                                using var e = SmartCom<Excel.Range>.Wrap((Excel.Range)ws.Cells[1, sel0.Column + cols - 1]);
                                hdrCandidate = SmartCom<Excel.Range>.Wrap(ws.Range[s.Value, e.Value]).Detach();
                            }
                            else hdrCandidate = XqlSheet.GetHeaderRange(ws);
                        }
                        catch { hdrCandidate = XqlSheet.GetHeaderRange(ws); }
                    }
                    else hdrCandidate = XqlSheet.GetHeaderRange(ws);
                }
            }
            else
            {
                hdrCandidate = GetHeaderOrFallback(ws);
            }

            using var hdrW = SmartCom<Excel.Range>.Wrap(hdrCandidate);
            if (hdrW.Value == null)
            {
                try { MessageBox.Show("헤더를 찾을 수 없습니다.", Caption, MessageBoxButtons.OK, MessageBoxIcon.Warning); } catch { }
                return false;
            }

            // 이동했으면 마커 재바인딩(Refresh/재설치 후 일관)
            RebindMarkerIfMoved(ws, hdrW.Value!);

            var sm = sheetSvc.GetOrCreateSheet(ws.Name);
            if (string.IsNullOrWhiteSpace(sm.KeyColumn)) sm.KeyColumn = "id";

            using (new ExcelBatchScope())
            {
                var _ =
                    NormalizeHeaderAndMark(ws, hdrW.Value!, sm, ws.Name, spec.HasValue ? spec.Value.Columns : null);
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

            using var headerW = SmartCom<Excel.Range>.Wrap(GetHeaderOrFallback(wsW.Value));
            if (headerW.Value == null) { try { MessageBox.Show("헤더를 찾을 수 없습니다.", "XQLite"); } catch { } return; }

            try
            {
                RebindMarkerIfMoved(wsW.Value, headerW.Value);

                var sheet = XqlAddIn.Sheet!;
                var sm = sheet.GetOrCreateSheet(wsW.Value.Name);

                var sb = new System.Text.StringBuilder();
                var addr = headerW.Value.Address[true, true, Excel.XlReferenceStyle.xlA1, false];
                sb.AppendLine($"{wsW.Value.Name}!{addr}");
                sb.AppendLine($"Start: Col {XqlCommon.ColumnIndexToLetter(headerW.Value.Column)} ({headerW.Value.Column}), Row {headerW.Value.Row}  |  Data @ {headerW.Value.Row + 1}");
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

                    using var header2 = SmartCom<Excel.Range>.Wrap(XqlSheet.TryGetHeaderMarker(ws2.Value, out var h) ? h : XqlSheet.GetHeaderRange(ws2.Value));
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
                        using var headerW = SmartCom<Excel.Range>.Wrap(lo?.HeaderRowRange ?? XqlSheet.GetHeaderRange(wsW.Value));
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

        private static void InternalApplyCore(IReadOnlyList<RowPatch> patches)
        {
            foreach (var grp in patches.GroupBy(p => p.Table, StringComparer.Ordinal))
            {
                using var wsW = SmartCom<Excel.Worksheet>.Wrap(XqlSheet.FindWorksheetByTable(grp.Key, out var smeta));
                if (wsW.Value == null || smeta == null) continue;

                var lo = XqlSheet.FindListObjectByTable(wsW.Value, grp.Key);
                using var headerW = SmartCom<Excel.Range>.Wrap(lo?.HeaderRowRange ?? XqlSheet.GetHeaderRange(wsW.Value));
                if (headerW.Value == null) continue;

                var headers = XqlSheet.ComputeHeaderNames(headerW.Value);

                var serverCols = new HashSet<string>(StringComparer.Ordinal);
                foreach (var p in grp)
                {
                    if (p.Deleted || p.Cells == null) continue;
                    foreach (var k in p.Cells.Keys)
                        if (!string.IsNullOrWhiteSpace(k))
                            serverCols.Add(k);
                }
                var keyName = string.IsNullOrWhiteSpace(smeta.KeyColumn) ? "id" : smeta.KeyColumn!;
                serverCols.Add(keyName);

                bool needCreateHeader =
                    headers.Count == 0 ||
                    XqlSheet.IsFallbackLetterHeader(headerW.Value) ||
                    !headers.Any(h => serverCols.Contains(h));

                Excel.Range headerFinal = headerW.Value;
                if (needCreateHeader && serverCols.Count > 0)
                {
                    var ordered = new List<string>(serverCols.Count);
                    if (serverCols.Contains(keyName)) ordered.Add(keyName);
                    ordered.AddRange(serverCols.Where(c => !string.Equals(c, keyName, StringComparison.Ordinal))
                                               .OrderBy(c => c, StringComparer.Ordinal));

                    headerFinal = UpdateHeaderToColumns(wsW.Value, headerW.Value, smeta, grp.Key, ordered);
                    headers = ordered;
                }
                if (headers.Count == 0) continue;

                try { XqlAddIn.Sheet!.EnsureColumns(wsW.Value.Name, serverCols.ToArray()); } catch { }

                int keyIdx1 = XqlSheet.FindKeyColumnIndex(headers, smeta.KeyColumn);
                int keyAbsCol = headerFinal.Column + keyIdx1 - 1;
                int firstDataRow = headerFinal.Row + 1;

                foreach (var patch in grp)
                {
                    try
                    {
                        int? row = XqlSheet.FindRowByKey(wsW.Value, firstDataRow, keyAbsCol, patch.RowKey);
                        if (patch.Deleted)
                        {
                            if (row.HasValue) SafeDeleteRow(wsW.Value, row.Value);
                            continue;
                        }
                        if (!row.HasValue) row = AppendNewRow(wsW.Value, firstDataRow, lo);

                        ApplyCells(wsW.Value, row!.Value, headerFinal, headers, smeta, patch.Cells, (string)patch.RowKey);
                    }
                    catch { /* per-row 안전 */ }

                    try { ApplyHeaderUi(wsW.Value, headerFinal, smeta, withValidation: true); } catch { }
                }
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

        private static void ApplyCells(Excel.Worksheet ws, int row, Excel.Range header,
                                       List<string> headers, XqlSheet.Meta meta, Dictionary<string, object?> cells,
                                       string? rowKey)
        {
            // 0) PK(id) 셀 선기입: rowKey 우선, 없으면 cells[key] 사용
            try
            {
                string keyName = string.IsNullOrWhiteSpace(meta.KeyColumn) ? "id" : meta.KeyColumn!;
                int keyIdx1 = XqlSheet.FindKeyColumnIndex(headers, keyName);
                if (keyIdx1 > 0)
                {
                    int keyAbsCol = header.Column + keyIdx1 - 1;
                    using var keyRg = SmartCom<Excel.Range>.Wrap((Excel.Range)ws.Cells[row, keyAbsCol]);
                    if (keyRg.Value != null)
                    {
                        var cur = keyRg.Value.Value2;
                        bool empty = cur == null || (cur is string s && string.IsNullOrWhiteSpace(s));
                        object? v = rowKey;
                        if (v == null && cells != null && cells.TryGetValue(keyName, out var fromCells)) v = fromCells;

                        if (empty && v != null)
                        {
                            // 숫자/날짜 등 형식 대응
                            switch (v)
                            {
                                case bool b: keyRg.Value.Value2 = b; break;
                                case long l: keyRg.Value.Value2 = (double)l; break;
                                case int i: keyRg.Value.Value2 = (double)i; break;
                                case double d: keyRg.Value.Value2 = d; break;
                                case float f: keyRg.Value.Value2 = (double)f; break;
                                case decimal m: keyRg.Value.Value2 = (double)m; break;
                                case DateTime dt: keyRg.Value.Value2 = dt.ToOADate(); break;
                                default: keyRg.Value.Value2 = Convert.ToString(v, CultureInfo.InvariantCulture); break;
                            }
                            XqlSheetView.MarkTouchedCell(keyRg.Value);
                        }
                    }
                }
            }
            catch { /* ignore */ }

            // 1) 기존 로직: 나머지 칼럼 채우기
            for (int c = 0; c < headers.Count; c++)
            {
                var colName = headers[c];
                if (string.IsNullOrWhiteSpace(colName)) continue;

                if (!meta.Columns.ContainsKey(colName))
                {
                    try
                    {
                        meta.SetColumn(colName, new XqlSheet.ColumnType
                        {
                            Kind = XqlSheet.ColumnKind.Text,
                            Nullable = true
                        });
                    }
                    catch { }
                }

                if (!cells!.TryGetValue(colName, out var val)) continue;

                using var rg = SmartCom<Excel.Range>.Wrap((Excel.Range)ws.Cells[row, header.Column + c]);
                if (rg.Value == null) continue;

                try
                {
                    if (val == null) { rg.Value.Value2 = null; XqlSheetView.MarkTouchedCell(rg.Value); continue; }

                    switch (val)
                    {
                        case bool b: rg.Value.Value2 = b; break;
                        case long l: rg.Value.Value2 = (double)l; break;
                        case int i: rg.Value.Value2 = (double)i; break;
                        case double d: rg.Value.Value2 = d; break;
                        case float f: rg.Value.Value2 = (double)f; break;
                        case decimal m: rg.Value.Value2 = (double)m; break;
                        case DateTime dt: rg.Value.Value2 = dt.ToOADate(); break;
                        default:
                            rg.Value.Value2 = Convert.ToString(val, CultureInfo.InvariantCulture);
                            break;
                    }
                    XqlSheetView.MarkTouchedCell(rg.Value);
                }
                catch (Exception ex)
                {
                    XqlLog.Error($"패치 적용 실패: {ex.Message}", ws.Name, rg.Value?.Address[false, false] ?? "");
                }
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
            using var hdrW = SmartCom<Excel.Range>.Wrap(header ?? XqlSheet.GetHeaderRange(ws));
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
            }
        }

        internal static Excel.Range? GetHeaderOrFallback(Excel.Worksheet ws)
        {
            if (XqlSheet.TryGetHeaderMarker(ws, out var hdr)) return hdr;
            using var selW = SmartCom<Excel.Range>.Wrap(GetSelection(ws));
            return ResolveHeader(ws, selW.Value, XqlAddIn.Sheet!) ?? XqlSheet.GetHeaderRange(ws);
        }

        private static void RebindMarkerIfMoved(Excel.Worksheet ws, Excel.Range candidate)
        {
            if (XqlSheet.TryGetHeaderMarker(ws, out var old))
            {
                using var _ = SmartCom<Excel.Range>.Wrap(old);
                if (!XqlSheet.IsSameRange(old, candidate)) XqlSheet.SetHeaderMarker(ws, candidate);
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

        private static void EnsureSheetProtectedUiOnly(Excel.Worksheet ws)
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

                // 🔐 언락된 셀만 선택 가능 → Locked 셀(id 컬럼)은 클릭/선택 불가
                try { ws.EnableSelection = Excel.XlEnableSelection.xlUnlockedCells; } catch { }
            }
            catch
            {
                // 무시
            }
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

        private static void SetLockTooltip(Excel.Range cell, string owner, bool isMine)
        {
            if (cell == null)
                return;

            try
            {
                // 기존 락 코멘트 제거
                ClearLockCommentIfAny(cell);

                Excel.Comment? comment = null;

                // 1) 기존 코멘트가 있으면 재사용
                try
                {
                    comment = cell.Comment;
                }
                catch
                {
                    comment = null;
                }

                // 2) 없으면 새 코멘트 생성
                if (comment == null)
                {
                    try
                    {
                        // 일부 버전에서는 AddComment() 인자 없이 호출이 안 될 수 있어서
                        // 기본 문자열 하나 넣고 생성
                        comment = cell.AddComment(" ");
                    }
                    catch
                    {
                        try
                        {
                            // 위에서 또 터지면 한 번 더 시도
                            comment = cell.AddComment("");
                        }
                        catch
                        {
                            comment = null;
                        }
                    }
                }

                if (comment == null)
                    return;

                try { comment.Visible = false; } catch { }

                string who = string.IsNullOrWhiteSpace(owner) ? "(알 수 없음)" : owner;

                // 내 락 vs 남의 락이 한눈에 보이도록 텍스트를 좀 과격하게
                var title = isMine
                    ? "🔒 내 잠금 (편집 가능)"
                    : "🔒 잠금됨 (다른 사람 잠금)";

                var body = isMine
                    ? $"소유자: {who}\r\n이 셀은 내가 잠금 중입니다.\r\n(다른 사용자가 편집하면 충돌 위험)"
                    : $"소유자: {who}\r\n이 셀은 다른 사용자가 잠금 중입니다.\r\n편집 전 꼭 확인하세요.";

                var text = $"{LockCommentPrefix}{title}\r\n{body}";

                // 3) 텍스트 넣기
                try
                {
                    comment.Text(text);
                }
                catch
                {
                    // 텍스트 설정이 실패하면 이 코멘트는 신뢰 못하므로 지워버림
                    try { comment.Delete(); } catch { }
                    return;
                }

                // 4) AutoSize 직접 건드리지 않음 → 0x800A03EC 회피
                //    대신 가로폭만 너무 넓어지지 않도록 한 번 제한 (실패해도 무시)
                try
                {
                    var shape = comment.Shape;
                    if (shape != null)
                    {
                        try
                        {
                            // 적당한 최대 폭 (픽셀 단위가 아니라 포인트지만 대략적인 값)
                            const float maxWidth = 300.0f;
                            if (shape.Width > maxWidth)
                                shape.Width = maxWidth;
                        }
                        catch
                        {
                            // ignore
                        }
                    }
                }
                catch
                {
                    // ignore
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
        private static void EnsureSheetProtectedForLocks(Excel.Worksheet ws, IDictionary<string, LockVisual>? visuals = null)
        {
            if (ws == null) return;

            try
            {
                // 보호 해제 후 Locked 플래그 조정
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

                        try
                        {
                            // 내 락 → 편집 가능, 남의 락 → 편집 불가
                            cell.Locked = !vis.IsMine;
                        }
                        catch { }
                    }
                }

                // UI 전용 보호 (헤더/ID 보호 로직이 이미 한 번 돌았다고 가정)
                EnsureSheetProtectedUiOnly(ws);
            }
            catch
            {
                // non-fatal
            }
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
                .Select(lk =>
                {
                    var key = (lk.ResourceKey ?? string.Empty).Trim();
                    var owner = (lk.Owner ?? string.Empty).Trim();
                    return $"{key.ToUpperInvariant()}|{owner.ToUpperInvariant()}";
                })
                .OrderBy(s => s, StringComparer.Ordinal)
                .ToArray();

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

                    // 2. 이전 락 UI 정리 (Clean up)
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
                                // 테두리 제거
                                cell.Borders.LineStyle = Excel.XlLineStyle.xlLineStyleNone;

                                // 패턴 복원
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

                                // Locked 복원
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

                                        // 패턴 백업 (RGB 포함)
                                        try
                                        {
                                            vis.OriginalPattern = (Excel.XlPattern)cell.Interior.Pattern;
                                            vis.OriginalPatternColorIndex = (double)cell.Interior.PatternColorIndex;
                                            vis.OriginalPatternColor = (double)cell.Interior.PatternColor;
                                            vis.OriginalPatternTintAndShade = cell.Interior.PatternTintAndShade;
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
                            rangeByOwner[ownerKey] = rngW.Detach();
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
                    //    (1) 패턴 적용 (형광펜 효과)
                    foreach (var kv in rangeByOwner)
                    {
                        string owner = kv.Key;
                        bool isMine = string.Equals(owner, myNickname, StringComparison.OrdinalIgnoreCase);
                        if (isMine) ApplyGroupPattern(kv.Value, isMine);
                    }
                    foreach (var kv in rangeByOwner)
                    {
                        string owner = kv.Key;
                        bool isMine = string.Equals(owner, myNickname, StringComparison.OrdinalIgnoreCase);
                        if (!isMine) ApplyGroupPattern(kv.Value, isMine);
                    }

                    //    (2) 외곽선 그리기 (깔끔함 추가) - Area별 루프
                    //    내 락 먼저 -> 타인 락 나중에 (경계선은 빨간색이 덮어쓰게)
                    foreach (var kv in rangeByOwner)
                    {
                        if (string.Equals(kv.Key, myNickname, StringComparison.OrdinalIgnoreCase))
                            ApplyPerimeterBorder(kv.Value, true);
                    }
                    foreach (var kv in rangeByOwner)
                    {
                        if (!string.Equals(kv.Key, myNickname, StringComparison.OrdinalIgnoreCase))
                            ApplyPerimeterBorder(kv.Value, false);
                    }


                    // 5. 정리
                    foreach (var r in rangeByOwner.Values) XqlCommon.ReleaseCom(r);
                    rangeByOwner.Clear();

                    // 6. 보호 및 저장
                    EnsureSheetProtectedForLocks(ws, newVisuals);
                    _lastLockVisualsBySheet[sheetName] = newVisuals;
                    _lastLockSignaturesBySheet[sheetName] = sig;
                }
                catch { /* non-fatal */ }
            });

            // 로컬 함수: 형광펜 패턴 적용
            void ApplyGroupPattern(Excel.Range unionRange, bool isMine)
            {
                try
                {
                    foreach (Excel.Range area in unionRange.Areas)
                    {
                        try
                        {
                            area.Locked = !isMine;

                            // ★ 핵심: xlPatternGray16 (점묘) + 진한 색상 = 반투명 형광펜 효과
                            // 이 패턴은 글자를 가리지 않으면서도, 흰 배경/유색 배경 모두에서 잘 보임.
                            area.Interior.Pattern = Excel.XlPattern.xlPatternGray16;

                            if (isMine)
                            {
                                // 내 락: 에메랄드 그린 (너무 밝지도 어둡지도 않게)
                                area.Interior.PatternColor = ColorTranslator.ToOle(Color.FromArgb(0, 176, 80));
                            }
                            else
                            {
                                // 남 락: 살몬/오렌지 레드 (눈에 띄지만 텍스트 가독성 유지)
                                area.Interior.PatternColor = ColorTranslator.ToOle(Color.FromArgb(255, 100, 100));
                            }
                            try { area.Interior.PatternTintAndShade = 0; } catch { }
                        }
                        catch { }
                        finally { XqlCommon.ReleaseCom(area); }
                    }
                }
                catch { }
            }

            // 로컬 함수: 외곽선 그리기 (Perimeter Algorithm)
            void ApplyPerimeterBorder(Excel.Range unionRange, bool isMine)
            {
                try
                {
                    var cellSet = new HashSet<(int, int)>();

                    // 좌표 수집
                    foreach (Excel.Range area in unionRange.Areas)
                    {
                        try
                        {
                            int r1 = area.Row; int c1 = area.Column;
                            int r2 = r1 + area.Rows.Count - 1; int c2 = c1 + area.Columns.Count - 1;
                            for (int r = r1; r <= r2; r++)
                                for (int c = c1; c <= c2; c++)
                                    cellSet.Add((r, c));
                        }
                        finally { XqlCommon.ReleaseCom(area); }
                    }

                    // 이웃 검사 후 외곽선 그리기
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
                    // 외곽선은 아주 얇은 실선으로 처리하여 깔끔하게 (형광펜 테두리 느낌)
                    b.LineStyle = Excel.XlLineStyle.xlContinuous;
                    b.Weight = Excel.XlBorderWeight.xlThin;

                    if (isMine)
                        b.Color = ColorTranslator.ToOle(Color.FromArgb(0, 120, 60)); // 진한 초록
                    else
                        b.Color = ColorTranslator.ToOle(Color.Red);
                }
                catch { }
            }
        }

        // ─────────────────────────────────────────────────────────────────────
        // OnSelectionChange: 클릭 시 툴팁 (도형) - 디자인 개선
        // ─────────────────────────────────────────────────────────────────────
        internal static void OnSelectionChange(Excel.Worksheet ws, Excel.Range target)
        {
            if (ws == null || target == null) return;

            string sheetName = ws.Name;

            // 보호 해제 (도형 조작 권한 확보)
            bool protectedState = ws.ProtectContents;
            if (protectedState)
            {
                try { ws.Unprotect(Type.Missing); } catch { return; }
            }

            try
            {
                // 1. 기존 툴팁 제거
                try
                {
                    var existing = ws.Shapes.Item(TooltipShapeName);
                    existing.Delete();
                }
                catch { /* 없으면 무시 */ }

                // 2. 락 정보 확인
                if (!_lastLockVisualsBySheet.TryGetValue(sheetName, out var visuals) || visuals == null)
                    return;

                // 3. 주소 확인
                string addr = "";
                try
                {
                    var active = ws.Application.ActiveCell;
                    if (active != null)
                    {
                        if (active.Worksheet.Name == sheetName)
                            addr = active.get_Address(RowAbsolute: false, ColumnAbsolute: false);
                        XqlCommon.ReleaseCom(active);
                    }
                    if (string.IsNullOrEmpty(addr))
                        addr = (target.Cells[1, 1] as Excel.Range)!.get_Address(RowAbsolute: false, ColumnAbsolute: false);
                }
                catch { return; }

                if (string.IsNullOrEmpty(addr)) return;

                // 4. 도형 생성
                if (visuals.TryGetValue(addr, out var vis))
                {
                    try
                    {
                        string title = vis.IsMine ? "내 잠금 (편집 가능)" : $"🔒 {vis.Owner} 사용 중";
                        string desc = vis.IsMine
                            ? "다른 사용자와의 충돌을 방지합니다."
                            : "현재 편집할 수 없습니다. 잠시만 기다려주세요.";

                        string fullText = $"{title}\n{desc}";

                        double left = (double)target.Left + (double)target.Width + 3;
                        double top = (double)target.Top - 2;

                        // 약간 더 둥글고 부드러운 쉐이프
                        var shape = ws.Shapes.AddShape(
                            Microsoft.Office.Core.MsoAutoShapeType.msoShapeRoundedRectangle,
                            (float)left, (float)top, 140, 45);

                        shape.Name = TooltipShapeName;

                        // 모던한 스타일: 플랫한 흰색 배경 + 진한 테두리 + 그림자
                        shape.Fill.ForeColor.RGB = ColorTranslator.ToOle(Color.White);
                        shape.Fill.Transparency = 0.05f; // 살짝 투명
                        shape.Line.ForeColor.RGB = vis.IsMine
                            ? ColorTranslator.ToOle(Color.FromArgb(0, 120, 60))
                            : ColorTranslator.ToOle(Color.Red);
                        shape.Line.Weight = 1.25f;

                        try { shape.Shadow.Type = Microsoft.Office.Core.MsoShadowType.msoShadow25; } catch { }
                        try { shape.Shadow.Transparency = 0.6f; } catch { }

                        var tf = shape.TextFrame;
                        tf.MarginLeft = 5; tf.MarginRight = 5; tf.MarginTop = 3; tf.MarginBottom = 3;

                        var chars = tf.Characters(Type.Missing, Type.Missing);
                        chars.Text = fullText;
                        chars.Font.Size = 9;
                        chars.Font.Name = "맑은 고딕"; // 가독성 좋은 폰트 권장
                        chars.Font.Color = ColorTranslator.ToOle(Color.FromArgb(60, 60, 60));

                        // 타이틀 강조
                        var titleChars = tf.Characters(1, title.Length);
                        titleChars.Font.Bold = true;
                        titleChars.Font.Size = 10;
                        if (!vis.IsMine) titleChars.Font.Color = ColorTranslator.ToOle(Color.Red);
                        else titleChars.Font.Color = ColorTranslator.ToOle(Color.FromArgb(0, 100, 0));

                        tf.AutoSize = true;
                        shape.ZOrder(Microsoft.Office.Core.MsoZOrderCmd.msoBringToFront);
                    }
                    catch { }
                }
            }
            finally
            {
                if (protectedState) try { EnsureSheetProtectedUiOnly(ws); } catch { }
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
                    try { ws.Shapes.Item(TooltipShapeName).Delete(); } catch { }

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
                                // 테두리 제거
                                cell.Borders.LineStyle = Excel.XlLineStyle.xlLineStyleNone;

                                // 패턴 복원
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
                                // Locked 복원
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
