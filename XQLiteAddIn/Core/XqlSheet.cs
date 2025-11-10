// XqlSheet.cs
using Microsoft.Office.Interop.Excel;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Xml.Linq;
using static XQLite.AddIn.XqlCommon;
using Excel = Microsoft.Office.Interop.Excel;

namespace XQLite.AddIn
{
    /// <summary>
    /// 시트 범용 유틸(찾기/상대키/헤더 Fallback 등) + "메타 레지스트리" 기능을 흡수한 인스턴스 서비스.
    /// UI 로직은 XqlSheetView가 담당한다.
    /// </summary>
    internal sealed class XqlSheet
    {
        // ───────────────────────── Persisted Meta (CustomDocumentProperties)
        private const string PROP_META = "XQLITE_META_V1";      // 전체 시트 메타 JSON
        private const string PROP_STATE = "XQLITE_STATE_V1";    // 레거시 .xql_state를 대체하는 KV JSON
        private const string PROP_SHADOW = "XQLITE_SHADOW_V1";  // 선택적: 필요없지만 레거시 호환용

        // ── Worksheet-level 1:1 식별/매핑
        private const string WS_PROP_TABLE = "XQLITE_SHEET_TABLE_V1"; // 이 시트가 매핑된 canonical 테이블명
        private const string WS_PROP_GUID = "XQLITE_SHEET_GUID_V1";  // 시트 고유 GUID(리네임/이동에도 고정)

        private bool _metaLoadedOnce;

        // ───────────────────────── Models
        internal sealed class Meta
        {
            // NOTE:
            //  - TableName 은 "서버에서 사용하는 정규 테이블명(canonical)" 이다.
            //  - 기본값은 비어있게 두고, "최초 커밋 시점"에만 현재 시트명으로 초기화한다.
            //  - 시트 이름을 변경해도 메타는 자동으로 바꾸지 않으며,
            //    서버 renameTable 이 성공한 경우에만 메타를 갱신한다.
            public string TableName { get; set; } = "";
            public string KeyColumn { get; set; } = "id";
            public Dictionary<string, ColumnType> Columns { get; } = new(StringComparer.Ordinal);
            public void SetColumn(string name, ColumnType t) => Columns[name] = t;
        }

        internal enum ColumnKind { Text, Int, Real, Bool, Date, Json, Any }

        internal sealed class ColumnType
        {
            public ColumnKind Kind { get; set; } = ColumnKind.Text;
            public bool Nullable { get; set; } = true;

            public string ToTooltip()
            {
                var k = Kind switch
                {
                    ColumnKind.Int => "INT",
                    ColumnKind.Real => "REAL",
                    ColumnKind.Bool => "BOOL",
                    ColumnKind.Date => "DATE",
                    ColumnKind.Json => "JSON",
                    _ => "TEXT"
                };
                var nul = Nullable ? "NULL OK" : "NOT NULL";
                return $"{k} • {nul}";
            }
        }

        internal enum ErrCode
        {
            None = 0,
            E_TYPE_MISMATCH,
            E_RANGE,
            E_CHECK_FAIL,
            E_JSON_PARSE,
            E_NULL_NOT_ALLOWED,
            E_UNSUPPORTED,
        }

        internal readonly struct ValidationResult
        {
            public bool IsOk { get; }
            public ErrCode Code { get; }
            public string Message { get; }

            private ValidationResult(bool ok, ErrCode code, string msg)
            {
                IsOk = ok; Code = code; Message = msg;
            }

            public static ValidationResult Ok() => new(true, ErrCode.None, "");
            public static ValidationResult Fail(ErrCode code, string msg) => new(false, code, msg);
        }

        private readonly Dictionary<string, Meta> _sheets = new(StringComparer.Ordinal);

        // (레거시) VeryHidden — 읽기 호환 및 자동 승격용
        private const string StateSheetName = ".xql_state";
        private const string ShadowSheetName = ".xql_shadow";

        // ───────────────────────── Meta registry
        internal bool TryGetSheet(string sheetName, out Meta sm)
        {
            LazyLoadMetaFromActiveWorkbook();
            return _sheets.TryGetValue(sheetName, out sm!);
        }

        internal Meta GetOrCreateSheet(string sheetName, string defaultKeyColumn = "id")
        {
            LazyLoadMetaFromActiveWorkbook();
            if (!_sheets.TryGetValue(sheetName, out var sm))
            {
                // 중요: TableName 을 여기서 시트명으로 채우지 않는다.
                // 최초 커밋 시점에 비어 있으면 현재 시트명으로 초기화한다.
                sm = new Meta { TableName = "", KeyColumn = defaultKeyColumn };
                _sheets[sheetName] = sm;
                // 즉시 저장하지는 않음 — BeforeSave/BeforeClose에서 모아 저장 추천
            }
            return sm;
        }

        /// <summary>메타를 워크북 커스텀 프로퍼티에서 읽어 Local 레지스트리에 로드.</summary>
        internal void LoadMetaFromWorkbook(Excel.Workbook wb)
        {
            try
            {
                // 1) CustomDocumentProperties
                if (TryGetDocProp(wb, PROP_META, out var json) && !string.IsNullOrWhiteSpace(json))
                {
                    var dto = JsonConvert.DeserializeObject<MetaDto>(json) ?? new MetaDto();
                    _sheets.Clear();
                    if (dto.Sheets != null)
                    {
                        foreach (var (sheet, md) in dto.Sheets)
                        {
                            var m = new Meta
                            {
                                TableName = md?.TableName ?? "",
                                KeyColumn = string.IsNullOrWhiteSpace(md?.KeyColumn) ? "id" : md!.KeyColumn!
                            };
                            if (md?.Columns != null)
                            {
                                foreach (var (col, cd) in md.Columns)
                                {
                                    if (string.IsNullOrWhiteSpace(col) || cd == null) continue;
                                    m.SetColumn(col, new ColumnType
                                    {
                                        Kind = cd.Kind,
                                        Nullable = cd.Nullable
                                    });
                                }
                            }
                            _sheets[sheet] = m;
                        }
                    }
                }
                else
                {
                    // 2) 레거시 .xql_state에서 가능한 최소 정보 마이그레이션(옵션)
                    //    여기서는 별도 스키마 없음 — 필요 시 사용자가 수동으로 1회 커밋하면 메타가 채워짐.
                }

                _metaLoadedOnce = true;
            }
            catch (Exception ex)
            {
                XqlLog.Warn($"LoadMetaFromWorkbook failed: {ex.Message}");
            }
        }

        /// <summary>현재 레지스트리를 워크북 커스텀 프로퍼티에 저장.</summary>
        internal void SaveMetaToWorkbook(Excel.Workbook wb)
        {
            try
            {
                var dto = new MetaDto
                {
                    Sheets = _sheets.ToDictionary(
                        kv => kv.Key,
                        kv => new MetaDto.SheetMeta
                        {
                            TableName = kv.Value.TableName ?? "",
                            KeyColumn = string.IsNullOrWhiteSpace(kv.Value.KeyColumn) ? "id" : kv.Value.KeyColumn,
                            Columns = kv.Value.Columns.ToDictionary(
                                c => c.Key,
                                c => new MetaDto.ColMeta { Kind = c.Value.Kind, Nullable = c.Value.Nullable })
                        })
                };
                var json = JsonConvert.SerializeObject(dto);
                SetDocProp(wb, PROP_META, json);
            }
            catch (Exception ex)
            {
                XqlLog.Warn($"SaveMetaToWorkbook failed: {ex.Message}");
            }
        }

        /// <summary>활성 워크북이 있으면 메타 저장(실패 무시). BeforeSave/BeforeClose에서 한 줄로 호출용.</summary>
        internal static void SaveMetaToActiveWorkbookIfAny()
        {
            try
            {
                using var wbW = SmartCom<Excel.Workbook>.Wrap(XqlAddIn.App!.ActiveWorkbook);
                if (wbW?.Value == null) return;
                XqlAddIn.Sheet?.SaveMetaToWorkbook(wbW.Value);
            }
            catch { }
        }

        private void LazyLoadMetaFromActiveWorkbook()
        {
            if (_metaLoadedOnce) return;
            try
            {
                using var wbW = SmartCom<Excel.Workbook>.Wrap(XqlAddIn.App!.ActiveWorkbook);
                if (wbW?.Value != null) LoadMetaFromWorkbook(wbW.Value);
            }
            catch { }
            finally { _metaLoadedOnce = true; }
        }

        // DTO for persistence
        private sealed class MetaDto
        {
            public Dictionary<string, SheetMeta>? Sheets { get; set; }
            public sealed class SheetMeta
            {
                public string? TableName { get; set; }
                public string? KeyColumn { get; set; }
                public Dictionary<string, ColMeta>? Columns { get; set; }
            }
            public sealed class ColMeta
            {
                public ColumnKind Kind { get; set; }
                public bool Nullable { get; set; } = true;
            }
        }

        // ───────────────────────── CustomProperties helpers (late-binding, reflection)
        //
        internal static bool TryGetWsProp(Excel.Worksheet ws, string name, out string value)
        {
            value = "";
            if (ws == null || string.IsNullOrWhiteSpace(name)) return false;
            object props = null!;
            try
            {
                props = ws.CustomProperties;                 // Excel.CustomProperties
                if (props == null) return false;
                var t = props.GetType();
                int count = (int)t.InvokeMember("Count", BindingFlags.GetProperty, null, props, null);
                for (int i = 1; i <= count; i++)
                {
                    object p = null!;
                    try
                    {
                        p = t.InvokeMember("Item", BindingFlags.GetProperty, null, props, new object[] { i });
                        if (p == null) continue;
                        var pt = p.GetType();
                        var nm = (string)pt.InvokeMember("Name", BindingFlags.GetProperty, null, p, null);
                        if (!string.Equals(nm, name, StringComparison.Ordinal)) continue;
                        var v = pt.InvokeMember("Value", BindingFlags.GetProperty, null, p, null);
                        value = v?.ToString() ?? "";
                        return true;
                    }
                    finally { if (p != null && Marshal.IsComObject(p)) Marshal.ReleaseComObject(p); }
                }
            }
            catch { }
            finally { if (props != null && Marshal.IsComObject(props)) Marshal.ReleaseComObject(props); }
            return false;
        }

        internal static void SetWsProp(Excel.Worksheet ws, string name, string value)
        {
            if (ws == null || string.IsNullOrWhiteSpace(name)) return;
            object props = null!;
            try
            {
                props = ws.CustomProperties; // Add(string Name, string Value)
                if (props == null) return;

                var t = props.GetType();
                int count = (int)t.InvokeMember("Count", BindingFlags.GetProperty, null, props, null);

                // update if exists
                for (int i = 1; i <= count; i++)
                {
                    object p = null!;
                    try
                    {
                        p = t.InvokeMember("Item", BindingFlags.GetProperty, null, props, new object[] { i });
                        if (p == null) continue;
                        var pt = p.GetType();
                        var nm = (string)pt.InvokeMember("Name", BindingFlags.GetProperty, null, p, null);
                        if (!string.Equals(nm, name, StringComparison.Ordinal)) continue;
                        pt.InvokeMember("Value", BindingFlags.SetProperty, null, p, new object[] { value ?? "" });
                        return;
                    }
                    finally { if (p != null && Marshal.IsComObject(p)) Marshal.ReleaseComObject(p); }
                }

                // else add
                t.InvokeMember("Add", BindingFlags.InvokeMethod, null, props, new object[] { name, value ?? "" });
            }
            catch { }
            finally { if (props != null && Marshal.IsComObject(props)) Marshal.ReleaseComObject(props); }
        }

        private static bool TryGetDocProp(Excel.Workbook wb, string name, out string value)
        {
            value = "";
            if (wb == null || string.IsNullOrWhiteSpace(name)) return false;

            object props = null!;
            try
            {
                props = wb.CustomDocumentProperties;
                if (props == null) return false;

                var t = props.GetType();
                var count = (int)t.InvokeMember("Count", BindingFlags.GetProperty, null, props, null);

                for (int i = 1; i <= count; i++)
                {
                    object p = null!;
                    try
                    {
                        p = t.InvokeMember("Item", BindingFlags.GetProperty, null, props, new object[] { i });
                        if (p == null) continue;

                        var pt = p.GetType();
                        var nm = (string)pt.InvokeMember("Name", BindingFlags.GetProperty, null, p, null);
                        if (!string.Equals(nm, name, StringComparison.Ordinal)) continue;

                        var v = pt.InvokeMember("Value", BindingFlags.GetProperty, null, p, null);
                        value = v?.ToString() ?? "";
                        return true;
                    }
                    finally
                    {
                        if (p != null && Marshal.IsComObject(p)) Marshal.ReleaseComObject(p);
                    }
                }
            }
            catch { /* swallow */ }
            finally
            {
                if (props != null && Marshal.IsComObject(props)) Marshal.ReleaseComObject(props);
            }
            return false;
        }

        private static void SetDocProp(Excel.Workbook wb, string name, string value)
        {
            if (wb == null || string.IsNullOrWhiteSpace(name)) return;

            object props = null!;
            try
            {
                props = wb.CustomDocumentProperties;
                if (props == null) return;

                var t = props.GetType();
                var count = (int)t.InvokeMember("Count", BindingFlags.GetProperty, null, props, null);

                // 1) update if exists
                for (int i = 1; i <= count; i++)
                {
                    object p = null!;
                    try
                    {
                        p = t.InvokeMember("Item", BindingFlags.GetProperty, null, props, new object[] { i });
                        if (p == null) continue;
                        var pt = p.GetType();

                        var nm = (string)pt.InvokeMember("Name", BindingFlags.GetProperty, null, p, null);
                        if (!string.Equals(nm, name, StringComparison.Ordinal)) continue;

                        pt.InvokeMember("Value", BindingFlags.SetProperty, null, p, new object[] { value ?? "" });
                        return;
                    }
                    finally
                    {
                        if (p != null && Marshal.IsComObject(p)) Marshal.ReleaseComObject(p);
                    }
                }

                // 2) else add  (4 == msoPropertyTypeString)
                t.InvokeMember("Add", BindingFlags.InvokeMethod, null, props,
                    new object[] { name, false, 4, value ?? "" });
            }
            catch { /* swallow */ }
            finally
            {
                if (props != null && Marshal.IsComObject(props)) Marshal.ReleaseComObject(props);
            }
        }

        // ───────────────────────── Meta ops
        /// <summary>
        /// 테이블명으로 등록된 시트명을 역으로 찾는다. (메타 레지스트리 기준)
        /// </summary>
        internal bool TryGetSheetNameByTable(string tableName, out string sheetName)
        {
            LazyLoadMetaFromActiveWorkbook();
            foreach (var kv in _sheets)
            {
                var t = (kv.Value?.TableName ?? "").Trim();
                if (!string.IsNullOrEmpty(t) &&
                    string.Equals(t, tableName, StringComparison.OrdinalIgnoreCase))
                {
                    sheetName = kv.Key;
                    return true;
                }
            }
            sheetName = "";
            return false;
        }

        /// <summary>
        /// 시트 이름으로 메타를 제거한다. (시트 삭제 핸들러 외 수동 정리용)
        /// </summary>
        internal bool UnregisterSheet(string sheetName)
            => !string.IsNullOrWhiteSpace(sheetName) && _sheets.Remove(sheetName);

        /// <summary>
        /// 테이블 이름으로 메타를 제거한다. (테이블 드롭/변경 시 수동 정리용)
        /// </summary>
        internal bool UnregisterTable(string tableName)
        {
            if (string.IsNullOrWhiteSpace(tableName)) return false;
            string? hit = null;
            foreach (var kv in _sheets)
            {
                var t = (kv.Value?.TableName ?? "").Trim();
                if (!string.IsNullOrEmpty(t) &&
                    string.Equals(t, tableName, StringComparison.OrdinalIgnoreCase))
                {
                    hit = kv.Key; break;
                }
            }
            return hit != null && _sheets.Remove(hit);
        }

        internal bool TryRenameSheetKey(string oldName, string newName)
        {
            LazyLoadMetaFromActiveWorkbook();
            if (string.IsNullOrWhiteSpace(oldName) || string.IsNullOrWhiteSpace(newName)) return false;
            if (string.Equals(oldName, newName, StringComparison.Ordinal)) return true;
            if (!_sheets.TryGetValue(oldName, out var meta)) return false;

            _sheets.Remove(oldName);
            _sheets[newName] = meta;

            // 중요: 서버 renameTable 성공 여부가 확정되기 전에는 메타 TableName 을 바꾸지 않는다.
            // meta.TableName = newName;  // (금지)

            return true;
        }

        /// <summary>컬럼 목록을 받아 없으면 기본 타입으로 생성.</summary>
        internal IReadOnlyList<string> EnsureColumns(string sheetName, IEnumerable<string> columnNames,
            ColumnKind defaultKind = ColumnKind.Text, bool defaultNullable = true)
        {
            var sm = GetOrCreateSheet(sheetName);
            var added = new List<string>();
            foreach (var raw in columnNames)
            {
                var name = (raw ?? "").Trim();
                if (string.IsNullOrEmpty(name)) continue;

                if (!sm.Columns.TryGetValue(name, out _))
                {
                    var ct = new ColumnType { Kind = defaultKind, Nullable = defaultNullable };
                    sm.SetColumn(name, ct);
                    added.Add(name);
                }
            }
            return added;
        }

        // ───────────────────────── UsedRange 안전 접근 유틸
        internal static bool TryGetUsedBounds(Excel.Worksheet ws,
            out int firstRow, out int firstCol, out int lastRow, out int lastCol)
        {
            firstRow = 1; firstCol = 1; lastRow = 1; lastCol = 1;
            if (ws == null) return false;

            try
            {
                // 빠른 유효성 검사
                try { _ = ws.Name; }
                catch (InvalidComObjectException) { return false; }
                catch (COMException) { return false; }

                // 1) UsedRange
                using (var used = SmartCom<Range>.Wrap(ws.UsedRange))
                {
                    if (used.Value != null)
                    {
                        try { _ = used.Value.Address[true, true, Excel.XlReferenceStyle.xlA1, false]; } catch { }
                        firstRow = Math.Max(1, used.Value.Row);
                        firstCol = Math.Max(1, used.Value.Column);
                        lastRow = Math.Max(firstRow, firstRow + used.Value.Rows.Count - 1);
                        lastCol = Math.Max(firstCol, firstCol + used.Value.Columns.Count - 1);
                        if (firstRow <= lastRow && firstCol <= lastCol) return true;
                    }
                }

                // 2) SpecialCells(xlCellTypeLastCell)
                using (var lastCell = SmartCom<Range>.Wrap(ws.Cells.SpecialCells(Excel.XlCellType.xlCellTypeLastCell) as Excel.Range))
                {
                    if (lastCell.Value != null)
                    {
                        lastRow = Math.Max(1, lastCell.Value.Row);
                        lastCol = Math.Max(1, lastCell.Value.Column);
                        firstRow = 1; firstCol = 1;
                        return true;
                    }
                }

                // 3) Find("*", xlPrevious)
                using (var after = SmartCom<Range>.Wrap(ws.Cells[1, 1] as Excel.Range))
                using (var finder = SmartCom<Range>.Wrap(ws.Cells.Find(What: "*",
                        After: after.Value,
                        LookIn: Excel.XlFindLookIn.xlValues,
                        LookAt: Excel.XlLookAt.xlPart,
                        SearchOrder: Excel.XlSearchOrder.xlByRows,
                        SearchDirection: Excel.XlSearchDirection.xlPrevious,
                        MatchCase: false)))
                {
                    if (finder.Value != null)
                    {
                        lastRow = Math.Max(1, finder.Value.Row);
                        lastCol = Math.Max(1, finder.Value.Column);
                        firstRow = 1; firstCol = 1;
                        return true;
                    }
                }

                firstRow = firstCol = lastRow = lastCol = 1;
                return false;
            }
            catch { return false; }
        }

        // ───────────────────────── Header (1행)
        internal static (Excel.Range header, List<string> names) GetHeaderAndNames(Excel.Worksheet ws)
        {
            TryGetUsedBounds(ws, out var fr, out var fc, out var lr, out var lc);
            int firstCol = Math.Max(1, fc);
            int lastCol = Math.Max(firstCol, lc);

            using var s = SmartCom<Range>.Wrap(ws.Cells[1, firstCol] as Excel.Range);
            using var e = SmartCom<Range>.Wrap(ws.Cells[1, lastCol] as Excel.Range);
            using var header = SmartCom<Range>.Wrap(ws.Range[s.Value, e.Value]);
            var detached = header.Detach()!;
            var names = ComputeHeaderNames(detached);
            return (detached, names);
        }

        internal static Excel.Range GetHeaderRange(Excel.Worksheet sh)
        {
            TryGetUsedBounds(sh, out _, out _, out _, out var lc);
            int hr = 1;
            int last = 1;
            int lastCol = Math.Max(1, lc);

            for (int c = lastCol; c >= 1; --c)
            {
                using var cell = SmartCom<Range>.Wrap(sh.Cells[hr, c] as Excel.Range);
                string txt = (Convert.ToString(cell.Value?.Value2, CultureInfo.InvariantCulture) ?? "").Trim();
                if (!string.IsNullOrEmpty(txt)) { last = c; break; }
            }

            using var s = SmartCom<Range>.Wrap(sh.Cells[hr, 1] as Excel.Range);
            using var e = SmartCom<Range>.Wrap(sh.Cells[hr, last] as Excel.Range);
            return SmartCom<Range>.Wrap(sh.Range[s.Value, e.Value]).Detach()!;
        }

        internal static List<string> ComputeHeaderNames(Excel.Range header)
        {
            var names = new List<string>(Math.Max(1, header?.Columns.Count ?? 0));
            if (header == null) return names;

            var v = header.Value2 as object[,];
            if (v != null)
            {
                int cols = header.Columns.Count;
                for (int c = 1; c <= cols; c++)
                {
                    var raw = (Convert.ToString(v[1, c], CultureInfo.InvariantCulture) ?? string.Empty).Trim();
                    if (string.IsNullOrEmpty(raw))
                    {
                        using var hc = SmartCom<Range>.Wrap(header.Cells[1, c] as Excel.Range);
                        raw = XqlCommon.ColumnIndexToLetter((hc.Value as Range)!.Column);
                    }
                    names.Add(raw);
                }
                return names;
            }

            for (int i = 1; i <= header.Columns.Count; i++)
            {
                using var hc = SmartCom<Range>.Wrap(header.Cells[1, i] as Excel.Range);
                var raw = (Convert.ToString((hc.Value as Range)!.Value2, CultureInfo.InvariantCulture) ?? string.Empty).Trim();
                names.Add(string.IsNullOrEmpty(raw) ? XqlCommon.ColumnIndexToLetter(hc.Value.Column) : raw!);
            }
            return names;
        }

        internal static bool IsFallbackLetterHeader(Excel.Range header)
        {
            if (header == null || header.Columns.Count == 0) return true;
            for (int i = 1; i <= header.Columns.Count; i++)
            {
                using var hc = SmartCom<Range>.Wrap(header.Cells[1, i] as Excel.Range);
                var name = (Convert.ToString((hc.Value as Range)!.Value2, CultureInfo.InvariantCulture) ?? "").Trim();
                var expect = XqlCommon.ColumnIndexToLetter(header.Column + i - 1);
                if (!string.Equals(name, expect, StringComparison.Ordinal))
                    return false;
            }
            return true;
        }

        // ───────────────────────── Finders (name/sheet/listobject)
        internal static Excel.Worksheet? FindWorksheet(string sheetName)
        {
            if (string.IsNullOrWhiteSpace(sheetName)) return null;

            using (var awb = SmartCom<Excel.Workbook>.Wrap(XqlAddIn.App!.ActiveWorkbook))
            {
                if (awb.Value != null)
                {
                    foreach (Excel.Worksheet ws in awb.Value.Worksheets)
                    {
                        try { if (string.Equals(ws.Name, sheetName, StringComparison.Ordinal)) return ws; }
                        catch { }
                    }
                }
            }

            using (var books = SmartCom<Excel.Workbooks>.Wrap(XqlAddIn.App!.Workbooks))
            {
                int n = books.Value?.Count ?? 0;
                for (int i = 1; i <= n; i++)
                {
                    Excel.Workbook? wb = null;
                    try
                    {
                        wb = books.Value![i];
                        foreach (Excel.Worksheet ws in wb.Worksheets)
                        {
                            try { if (string.Equals(ws.Name, sheetName, StringComparison.Ordinal)) return ws; }
                            catch { }
                        }
                    }
                    catch { }
                }
            }
            return null;
        }

        internal static Excel.ListObject? FindListObject(Excel.Worksheet ws, string listObjectName)
        {
            if (ws is null || string.IsNullOrWhiteSpace(listObjectName)) return null;

            foreach (Excel.ListObject? lo in ws.ListObjects)
            {
                if (lo is null) continue;
                try
                {
                    if (string.Equals(lo.Name, listObjectName, StringComparison.Ordinal))
                        return lo;
                }
                catch { }
            }
            return null;
        }

        internal static Excel.ListObject? FindListObjectContaining(Excel.Worksheet ws, Excel.Range? rng)
        {
            if (ws is null || rng is null) return null;

            foreach (Excel.ListObject lo in ws.ListObjects)
            {
                using var header = SmartCom<Range>.Wrap(lo.HeaderRowRange);
                using var body = SmartCom<Range>.Wrap(lo.DataBodyRange);

                bool hit = false;
                if (header.Value != null)
                {
                    using var inter1 = SmartCom<Range>.Wrap(XqlCommon.Intersect(ws, rng, header.Value));
                    hit |= inter1.Value != null;
                }
                if (!hit && body.Value != null)
                {
                    using var inter2 = SmartCom<Range>.Wrap(XqlCommon.Intersect(ws, rng, body.Value));
                    hit |= inter2.Value != null;
                }
                if (hit) return lo;
            }
            return null;
        }

        internal static Excel.ListObject? FindListObjectByTable(Excel.Worksheet ws, string tableNameOrQualified)
        {
            if (ws is null || string.IsNullOrWhiteSpace(tableNameOrQualified)) return null;

            string? sheetHint = null;
            string loName = tableNameOrQualified;
            var dot = tableNameOrQualified.IndexOf('.');
            if (dot >= 0)
            {
                sheetHint = tableNameOrQualified.Substring(0, dot);
                loName = tableNameOrQualified.Substring(dot + 1);
            }

            var found = FindListObject(ws, loName) ?? FindListObjectByHeaderCaption(ws, loName);
            if (found != null) return found;

            if (!string.IsNullOrEmpty(sheetHint) && ws.Application is Excel.Application app)
            {
                var ws2 = FindWorksheet(sheetHint!);
                if (ws2 != null)
                {
                    var f2 = FindListObject(ws2, loName) ?? FindListObjectByHeaderCaption(ws2, loName);
                    if (f2 != null) return f2;
                }
            }

            foreach (Excel.ListObject? lo in ws.ListObjects)
            {
                if (lo is null) continue;
                var qualified = $"{ws.Name}.{lo.Name}";
                if (string.Equals(qualified, tableNameOrQualified, StringComparison.Ordinal))
                {
                    return lo;
                }
            }

            using var books = SmartCom<Excel.Workbooks>.Wrap(XqlAddIn.App!.Workbooks);
            int n = books.Value?.Count ?? 0;
            for (int i = 1; i <= n; i++)
            {
                Excel.Workbook? wb = null;
                try
                {
                    wb = books.Value![i];
                    foreach (Excel.Worksheet w in wb.Worksheets)
                    {
                        foreach (Excel.ListObject lo2 in w.ListObjects)
                        {
                            try
                            {
                                if (string.Equals(lo2.Name, loName, StringComparison.Ordinal) ||
                                    string.Equals($"{w.Name}.{lo2.Name}", tableNameOrQualified, StringComparison.Ordinal))
                                    return lo2;
                            }
                            catch { }
                        }
                    }
                }
                catch { }
            }

            return null;
        }

        private static Excel.ListObject? FindListObjectByHeaderCaption(Excel.Worksheet ws, string caption)
        {
            foreach (Excel.ListObject? lo in ws.ListObjects)
            {
                if (lo is null) continue;
                using var header = SmartCom<Range>.Wrap(lo.HeaderRowRange);
                if (header.Value == null) continue;

                var v = header.Value.Value2 as object[,];
                if (v == null) continue;

                string first = (Convert.ToString(v[1, 1], CultureInfo.InvariantCulture) ?? string.Empty).Trim();
                if (string.Equals(first, caption, StringComparison.Ordinal))
                {
                    return lo;
                }

                int cols = header.Value.Columns.Count;
                var joined = string.Empty;
                for (int i = 1; i <= cols; i++)
                    joined += (i == 1 ? "" : "|") + ((Convert.ToString(v[1, i], CultureInfo.InvariantCulture) ?? string.Empty).Trim());
                if (string.Equals(joined, caption, StringComparison.Ordinal))
                {
                    return lo;
                }
            }
            return null;
        }

        internal static int FindKeyColumnIndex(List<string> headers, string keyName)
        {
            if (!string.IsNullOrWhiteSpace(keyName))
            {
                var idx = headers.FindIndex(h => string.Equals(h, keyName, StringComparison.Ordinal));
                if (idx >= 0) return idx + 1;
            }
            var id = headers.FindIndex(h => string.Equals(h, "id", StringComparison.OrdinalIgnoreCase));
            if (id >= 0) return id + 1;
            var key = headers.FindIndex(h => string.Equals(h, "key", StringComparison.OrdinalIgnoreCase));
            if (key >= 0) return key + 1;
            return 1;
        }

        // ───────────────────────── Relative Keys
        internal static string ColumnKey(string sheet, string table, int hRow, int hCol, int colOffset, string? hdrName = null)
            => hdrName is { Length: > 0 }
               ? $"col:{sheet}:{table}:H{hRow}C{hCol}:dx={colOffset}:hdr={Escape(hdrName)}"
               : $"col:{sheet}:{table}:H{hRow}C{hCol}:dx={colOffset}";

        internal static string CellKey(string sheet, string table, int hRow, int hCol, int rowOffset, int colOffset)
            => $"cell:{sheet}:{table}:H{hRow}C{hCol}:dr={rowOffset}:dc={colOffset}";

        internal readonly record struct RelDesc(string Kind, string Sheet, string Table, int AnchorRow, int AnchorCol, int RowOffset, int ColOffset, string? HeaderNameHint);

        internal static bool TryParse(string key, out RelDesc d)
        {
            d = default;
            try
            {
                var parts = key.Split(':');
                if (parts.Length < 4) return false;
                var kind = parts[0];
                var sheet = parts[1];
                var table = parts[2];

                int hRow = 0, hCol = 0, dr = 0, dc = 0;
                string? hdr = null;

                foreach (var seg in parts.Skip(3))
                {
                    if (seg.StartsWith("H", StringComparison.Ordinal) && seg.Contains('C'))
                    {
                        var hc = seg.Substring(1).Split('C');
                        if (hc.Length == 2)
                        {
                            _ = int.TryParse(hc[0], NumberStyles.Integer, CultureInfo.InvariantCulture, out hRow);
                            _ = int.TryParse(hc[1], NumberStyles.Integer, CultureInfo.InvariantCulture, out hCol);
                        }
                    }
                    else if (seg.StartsWith("dx=", StringComparison.Ordinal))
                    {
                        dc = ParseIntOrDefault(seg, 3);
                    }
                    else if (seg.StartsWith("dr=", StringComparison.Ordinal))
                    {
                        dr = ParseIntOrDefault(seg, 3);
                    }
                    else if (seg.StartsWith("dc=", StringComparison.Ordinal))
                    {
                        dc = ParseIntOrDefault(seg, 3);
                    }
                    else if (seg.StartsWith("hdr=", StringComparison.Ordinal))
                    {
                        hdr = Unescape(seg.Substring(4));
                    }
                }

                d = new RelDesc(kind, sheet, table, hRow, hCol, dr, dc, hdr);
                return true;
            }
            catch { return false; }
        }

        internal static bool TryResolve(
            RelDesc d,
            out Excel.Range? target,
            out int? targetHeaderCol,
            out Excel.ListObject? lo)
        {
            target = null; targetHeaderCol = null; lo = null;

            try
            {
                using var _ws = SmartCom<Excel.Worksheet>.Wrap(FindWorksheet(d.Sheet));
                if (_ws.Value == null) return false;

                using var _lo = SmartCom<Excel.ListObject>.Wrap(
                    FindListObject(_ws.Value, d.Table) ?? FindListObjectByTable(_ws.Value, d.Table));

                int anchorRow, anchorCol;

                if (_lo.Value != null && _lo.Value.HeaderRowRange != null)
                {
                    using var _hdr = SmartCom<Excel.Range>.Wrap(_lo.Value.HeaderRowRange);
                    anchorRow = _hdr.Value!.Row;
                    anchorCol = _hdr.Value!.Column;
                    lo = _lo.Detach();
                }
                else
                {
                    Excel.Range? hdr = null;
                    if (TryGetHeaderMarker(_ws.Value, out var m)) hdr = m;
                    hdr ??= GetHeaderRange(_ws.Value);

                    using var _hdr = SmartCom<Excel.Range>.Wrap(hdr);
                    if (_hdr.Value == null) return false;

                    anchorRow = _hdr.Value.Row;
                    anchorCol = _hdr.Value.Column;
                }

                if (string.Equals(d.Kind, "col", StringComparison.OrdinalIgnoreCase))
                {
                    int col = anchorCol + d.ColOffset;
                    targetHeaderCol = col;

                    using var _cell = SmartCom<Excel.Range>.Acquire(() =>
                        (Excel.Range)_ws.Value!.Cells[anchorRow, col]);

                    target = _cell.Detach();
                    return target != null;
                }
                else if (string.Equals(d.Kind, "cell", StringComparison.OrdinalIgnoreCase))
                {
                    int row = (anchorRow + 1) + d.RowOffset;   // 데이터 첫 행 = header+1
                    int col = anchorCol + d.ColOffset;

                    using var _cell = SmartCom<Excel.Range>.Acquire(() =>
                        (Excel.Range)_ws.Value!.Cells[row, col]);

                    target = _cell.Detach();
                    return target != null;
                }

                return false;
            }
            catch
            {
                return false;
            }
        }

        // ───────────────────────── 기타 유틸
        public static int? FindRowByKey(Excel.Worksheet ws, int firstDataRow, int keyAbsCol, object rowKey)
        {
            try
            {
                using var c1 = SmartCom<Range>.Wrap(ws.Cells[firstDataRow, keyAbsCol]);
                using var c2 = SmartCom<Range>.Wrap(ws.Cells[ws.Rows.Count, keyAbsCol]);
                using var col = SmartCom<Range>.Wrap(ws.Range[c1.Value, c2.Value]);

                using var hit = SmartCom<Range>.Wrap((col.Value as Range)!.Find(
                    What: rowKey,
                    LookIn: Excel.XlFindLookIn.xlValues,
                    LookAt: Excel.XlLookAt.xlWhole,
                    SearchOrder: Excel.XlSearchOrder.xlByRows,
                    SearchDirection: Excel.XlSearchDirection.xlNext,
                    MatchCase: false));

                return hit.Value?.Row;
            }
            catch { return null; }
        }

        internal ValidationResult ValidateCell(string sheet, string col, object? value)
        {
            if (!_sheets.TryGetValue(sheet, out var sm))
                return ValidationResult.Ok();

            if (!sm.Columns.TryGetValue(col, out var ct))
                return ValidationResult.Ok();

            if (!ct.Nullable && XqlCommon.IsNullish(value))
                return ValidationResult.Fail(ErrCode.E_NULL_NOT_ALLOWED, "Null/empty is not allowed.");

            switch (ct.Kind)
            {
                case ColumnKind.Int:
                    {
                        if (XqlCommon.IsNullish(value))
                            return ValidationResult.Ok();
                        if (!XqlCommon.TryToInt64(value!, out _))
                            return ValidationResult.Fail(ErrCode.E_TYPE_MISMATCH, "Expect INT.");
                        break;
                    }
                case ColumnKind.Real:
                    {
                        if (XqlCommon.IsNullish(value)) return ValidationResult.Ok();
                        if (!XqlCommon.TryToDouble(value!, out _))
                            return ValidationResult.Fail(ErrCode.E_TYPE_MISMATCH, "Expect REAL.");
                        break;
                    }
                case ColumnKind.Bool:
                    {
                        if (XqlCommon.IsNullish(value)) return ValidationResult.Ok();
                        if (!XqlCommon.TryToBool(value!, out _))
                            return ValidationResult.Fail(ErrCode.E_TYPE_MISMATCH, "Expect BOOL.");
                        break;
                    }
                case ColumnKind.Text:
                    {
                        if (XqlCommon.IsNullish(value))
                            return ValidationResult.Ok();
                        break;
                    }
                case ColumnKind.Json:
                    {
                        if (XqlCommon.IsNullish(value)) return ValidationResult.Ok();
                        var s = XqlCommon.NormalizeToString(value!);
                        try { _ = JToken.Parse(s); }
                        catch (Exception ex)
                        {
                            return ValidationResult.Fail(ErrCode.E_JSON_PARSE, $"JSON parse error: {ex.Message}");
                        }
                        break;
                    }
                case ColumnKind.Date:
                    {
                        if (XqlCommon.IsNullish(value)) return ValidationResult.Ok();
                        if (!XqlCommon.TryToDate(value!, out _))
                            return ValidationResult.Fail(ErrCode.E_TYPE_MISMATCH, "Expect DATE.");
                        break;
                    }
                default:
                    return ValidationResult.Fail(ErrCode.E_UNSUPPORTED, $"Unsupported type: {ct.Kind}");
            }

            return ValidationResult.Ok();
        }

        internal static string HeaderNameOf(string sheetName) => $"_XQL_HDR_{sheetName}";

        // === 안전한 RefersTo 해석기 (RefersToRange 접근 회피) ===
        private static bool TryResolveRefersTo(Excel.Workbook wb, string refersTo, out Excel.Range? range)
        {
            range = null;
            try
            {
                if (string.IsNullOrWhiteSpace(refersTo)) return false;

                // "=...'시트'!$A$1:$Z$1" 형태 정규화
                var s = refersTo.Trim();
                if (s.StartsWith("=")) s = s.Substring(1);

                // 외부통합문서/3D참조/함수 등은 배제
                if (s.Contains('[') || s.Contains(']')) return false;
                if (s.Contains(":") && s.Contains("!"))
                {
                    // "Sheet1:Sheet3!A1" 같은 3D는 시트명 안의 ':'와 구분 어려우니 배제
                    var excl = s.Split('!')[0];
                    if (excl.Contains(':')) return false;
                }
                if (s.Contains('(')) return false; // 함수식

                string sheetName;
                string addr;

                var bang = s.LastIndexOf('!');
                if (bang < 0)
                {
                    // 시트 미지정(워크북 범위 이름 등) → 현재 활성 시트 기준
                    sheetName = (wb.ActiveSheet as Excel.Worksheet)?.Name ?? "";
                    addr = s;
                }
                else
                {
                    sheetName = s.Substring(0, bang).Trim();
                    addr = s.Substring(bang + 1).Trim();
                    if (sheetName.StartsWith("'") && sheetName.EndsWith("'"))
                        sheetName = sheetName.Substring(1, sheetName.Length - 2).Replace("''", "'");
                }

                if (string.IsNullOrWhiteSpace(sheetName) || string.IsNullOrWhiteSpace(addr)) return false;

                Excel.Worksheet? ws = null;
                try { ws = (Excel.Worksheet)wb.Worksheets[sheetName]; }
                catch { return false; }

                using var r1 = SmartCom<Range>.Wrap(ws.Range[addr]);
                if (r1.Value == null) return false;

                range = r1.Detach();
                return true;
            }
            catch { return false; }
        }

        internal static bool TryGetHeaderMarker(Excel.Worksheet ws, out Excel.Range headerRange)
        {
            headerRange = null!;
            try
            {
                var key = HeaderNameOf(ws.Name);

                using var wb = SmartCom<Workbook>.Wrap((Excel.Workbook)ws.Parent);
                using var wbn = SmartCom<Names>.Wrap(wb.Value!.Names);
                using var wsn = SmartCom<Names>.Wrap(ws.Names);

                using var nmWB = SmartCom<Name>.Wrap(TryFindName(wbn.Value!, key));
                using var nmWS = SmartCom<Name>.Wrap(nmWB.Value == null ? TryFindName(wsn.Value!, key) : null);

                string? refers = null;
                if (nmWB.Value != null) { try { refers = (string?)nmWB.Value.RefersTo; } catch { refers = null; } }
                else if (nmWS.Value != null) { try { refers = (string?)nmWS.Value.RefersTo; } catch { refers = null; } }

                if (string.IsNullOrWhiteSpace(refers)) return false;

                if (!TryResolveRefersTo(wb.Value!, refers!, out var rg) || rg == null) return false;

                headerRange = SmartCom<Range>.Wrap(rg).Detach()!;
                return true;
            }
            catch { return false; }
        }

        internal static void SetHeaderMarker(Excel.Worksheet ws, Excel.Range header)
        {
            var key = HeaderNameOf(ws.Name);

            using var wb = SmartCom<Workbook>.Wrap((Excel.Workbook)ws.Parent);
            using var wbn = SmartCom<Names>.Wrap(wb.Value!.Names);
            using var wsn = SmartCom<Names>.Wrap(ws.Names);

            TryDeleteName(wsn.Value!, key);
            TryDeleteName(wbn.Value!, key);

            var sheetName = ws.Name.Replace("'", "''");
            var addr = header.Address[true, true, Excel.XlReferenceStyle.xlA1, false];
            var refersTo = $"='{sheetName}'!{addr}";

            using var nm = SmartCom<Name>.Wrap(wbn.Value!.Add(Name: key, RefersTo: refersTo));
            try { nm.Value!.Visible = false; } catch { }
        }

        internal static void ClearHeaderMarker(Excel.Worksheet ws)
        {
            try
            {
                var key = HeaderNameOf(ws.Name);
                using var wb = SmartCom<Workbook>.Wrap((Excel.Workbook)ws.Parent);
                using var wbn = SmartCom<Names>.Wrap(wb.Value!.Names);
                using var wsn = SmartCom<Names>.Wrap(ws.Names);

                TryDeleteName(wsn.Value!, key);
                TryDeleteName(wbn.Value!, key);
            }
            catch { /* ignore */ }
        }

        // === 이름 키로 직접 접근(시트 리네임/삭제용)
        private static bool TryGetHeaderMarkerByKey(Excel.Workbook wb, string headerKey, out Excel.Range headerRange)
        {
            headerRange = null!;
            try
            {
                using var wbn = SmartCom<Names>.Wrap(wb.Names);
                using var nmWB = SmartCom<Name>.Wrap(TryFindName(wbn.Value!, headerKey));
                if (nmWB.Value == null) return false;

                string refers = null!;
                try { refers = (string)nmWB.Value.RefersTo; } catch { return false; }

                if (!TryResolveRefersTo(wb, refers, out var rg) || rg == null) return false;

                headerRange = SmartCom<Range>.Wrap(rg).Detach()!;
                return true;
            }
            catch { return false; }
        }

        private static void ClearHeaderMarkerByKey(Excel.Workbook wb, string headerKey)
        {
            try
            {
                using var wbn = SmartCom<Names>.Wrap(wb.Names);
                TryDeleteName(wbn.Value!, headerKey);
            }
            catch { }
        }

        internal static bool IsSameRange(Excel.Range a, Excel.Range b)
            => a.Worksheet.Name == b.Worksheet.Name && a.Row == b.Row && a.Column == b.Column
               && a.Rows.Count == b.Rows.Count && a.Columns.Count == b.Columns.Count;

        private static string Escape(string s) => s.Replace("\\", "\\\\").Replace(":", "\\:");
        private static string Unescape(string s) => s.Replace("\\:", ":").Replace("\\\\", "\\");

        private static int ParseIntOrDefault(string s, int startIndex, int def = 0)
        {
            if (string.IsNullOrEmpty(s) || startIndex >= s.Length) return def;
            if (int.TryParse(s.Substring(startIndex), NumberStyles.Integer, CultureInfo.InvariantCulture, out var v)) return v;
            return def;
        }

        private static Excel.Name? TryFindName(Excel.Names names, string key)
        {
            foreach (Excel.Name n in names)
            {
                try
                {
                    var nm = n.Name ?? string.Empty;
                    var nml = n.NameLocal ?? string.Empty;
                    if (nm.Equals(key, StringComparison.OrdinalIgnoreCase) ||
                        nml.Equals(key, StringComparison.OrdinalIgnoreCase))
                    {
                        return n; // 반환용
                    }
                }
                catch { /* skip */ }
            }
            return null;
        }

        private static void TryDeleteName(Excel.Names names, string key)
        {
            var nm = TryFindName(names, key);
            try { nm?.Delete(); } catch { /* ignore */ }
        }

        // ───────────────────────── 키 열 검색
        internal static int FindKeyColumnAbsolute(Excel.Range header, string keyName)
        {
            if (!string.IsNullOrWhiteSpace(keyName))
            {
                int hit = FindBy(header, keyName);
                if (hit > 0) return hit;
            }
            int id = FindBy(header, "id");
            if (id > 0) return id;
            int key = FindBy(header, "key");
            if (key > 0) return key;
            return header.Column;

            static int FindBy(Excel.Range hdr, string name)
            {
                for (int i = 1; i <= hdr.Columns.Count; i++)
                {
                    using var c = SmartCom<Range>.Wrap(hdr.Cells[1, i]);
                    var n = (Convert.ToString(c.Value!.Value2, CultureInfo.InvariantCulture) ?? "").Trim();
                    if (!string.IsNullOrEmpty(n) &&
                        string.Equals(n, name, StringComparison.OrdinalIgnoreCase))
                        return hdr.Column + i - 1; // 절대 열번호
                }
                return 0;
            }
        }

        // ───────────────────────── 상태 시트/섀도 시트 (레거시 호환 + 점진적 마이그레이션) ─────────────────────────

        // 레거시 .xql_state 시트를 만들되, 새로 쓰기/읽기는 커스텀 프로퍼티 우선.
        internal static Excel.Worksheet EnsureStateSheet(Excel.Workbook wb)
        {
            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                if (ws.Name == StateSheetName) return ws;
            }
            var sh = (Excel.Worksheet)wb.Worksheets.Add();
            sh.Name = StateSheetName;
            sh.Visible = Excel.XlSheetVisibility.xlSheetVeryHidden;
            using var hdr = SmartCom<Range>.Wrap(sh.Range["A1", "B1"]);
            hdr.Value!.Value2 = new object[,] { { "key", "value" } };
            return sh;
        }

        internal static Dictionary<string, string> StateReadAll(Excel.Workbook wb)
        {
            // 1) 커스텀 프로퍼티 우선
            if (TryGetDocProp(wb, PROP_STATE, out var json) && !string.IsNullOrWhiteSpace(json))
            {
                try
                {
                    var map = JsonConvert.DeserializeObject<Dictionary<string, string>>(json);
                    if (map != null) return new Dictionary<string, string>(map, StringComparer.Ordinal);
                }
                catch { }
            }

            // 2) 레거시 시트에서 읽어서 즉시 커스텀 프로퍼티로 승격 저장
            var map2 = new Dictionary<string, string>(StringComparer.Ordinal);
            var sh = EnsureStateSheet(wb);

            TryGetUsedBounds(sh, out var fr, out var fc, out var lr, out var lc);
            int last = lr;

            for (int r = 2; r <= last; r++)
            {
                using var kCell = SmartCom<Range>.Wrap(sh.Cells[r, 1] as Excel.Range);
                using var vCell = SmartCom<Range>.Wrap(sh.Cells[r, 2] as Excel.Range);
                var k = Convert.ToString(kCell.Value?.Value2, CultureInfo.InvariantCulture) ?? "";
                var v = Convert.ToString(vCell.Value?.Value2, CultureInfo.InvariantCulture) ?? "";
                if (!string.IsNullOrWhiteSpace(k))
                    map2[k] = v;
            }

            try { SetDocProp(wb, PROP_STATE, JsonConvert.SerializeObject(map2)); } catch { }
            return map2;
        }

        internal static void StateSetMany(Excel.Workbook wb, IReadOnlyDictionary<string, string> kv)
        {
            if (kv == null || kv.Count == 0) return;

            // 커스텀 프로퍼티 우선: 전체 병합 저장
            try
            {
                var exist = StateReadAll(wb);
                foreach (var p in kv) exist[p.Key] = p.Value ?? "";
                SetDocProp(wb, PROP_STATE, JsonConvert.SerializeObject(exist));
                return;
            }
            catch { }

            // (폴백) 레거시 시트
            var sh = EnsureStateSheet(wb);
            var exist2 = StateReadAll(wb);

            TryGetUsedBounds(sh, out var fr, out var fc, out var lr, out var lc);
            int lastRow = lr <= 1 ? 1 : lr;
            int appendAt = Math.Max(2, lastRow + 1);

            var batch = new List<(int row, string key, string val)>();

            foreach (var p in kv)
            {
                if (exist2.ContainsKey(p.Key))
                {
                    int hitRow = -1;
                    try
                    {
                        using var a2 = SmartCom<Range>.Wrap(sh.Cells[sh.Rows.Count, 1] as Excel.Range);
                        using var rg = SmartCom<Range>.Wrap(sh.Range["A2", a2.Value]);
                        using var hit = SmartCom<Range>.Wrap(rg.Value!.Find(What: p.Key,
                                                                 LookIn: Excel.XlFindLookIn.xlValues,
                                                                 LookAt: Excel.XlLookAt.xlWhole,
                                                                 SearchDirection: Excel.XlSearchDirection.xlNext));
                        if (hit.Value != null) hitRow = hit.Value.Row;
                    }
                    catch { }
                    batch.Add((hitRow > 0 ? hitRow : appendAt++, p.Key, p.Value ?? ""));
                }
                else
                {
                    batch.Add((appendAt++, p.Key, p.Value ?? ""));
                }
            }

            foreach (var b in batch)
            {
                using var c1 = SmartCom<Range>.Wrap(sh.Cells[b.row, 1] as Excel.Range);
                using var c2 = SmartCom<Range>.Wrap(sh.Cells[b.row, 2] as Excel.Range);
                if (c1.Value != null) c1.Value.Value2 = b.key;
                if (c2.Value != null) c2.Value.Value2 = b.val;
            }
        }

        // 섀도우: 기본 no-op. 레거시 분석/디버그가 필요할 때만 사용.
        private sealed class ShadowMemItem
        {
            public string table = "";
            public string rowKey = "";
            public string colUid = "";
            public string fp = "";
            public string updated = "";
        }
        private static readonly Queue<ShadowMemItem> _shadowMem = new();

        private static Excel.Worksheet EnsureShadowSheet(Excel.Workbook wb)
        {
            foreach (Excel.Worksheet ws in wb.Worksheets)
            {
                if (ws.Name == ShadowSheetName) return ws;
            }
            var sh = (Excel.Worksheet)wb.Worksheets.Add();
            sh.Name = ShadowSheetName;
            sh.Visible = Excel.XlSheetVisibility.xlSheetVeryHidden;
            using var hdr = SmartCom<Range>.Wrap(sh.Range["A1", "E1"]);
            hdr.Value!.Value2 = new object[,] { { "table", "row_key", "col_uid", "fp", "updated_utc" } };
            return sh;
        }

        internal static void ShadowAppendFingerprints(Excel.Workbook wb, IReadOnlyList<(string table, string rowKey, string colUid, string fp)> items)
        {
            // 기본은 메모리 큐만 유지(최근 256개) — 서버 row_version 스냅샷으로 충분.
            if (items == null || items.Count == 0) return;

            var now = DateTime.UtcNow.ToString("o");
            foreach (var x in items)
            {
                _shadowMem.Enqueue(new ShadowMemItem { table = x.table, rowKey = x.rowKey, colUid = x.colUid, fp = x.fp, updated = now });
                while (_shadowMem.Count > 256) _shadowMem.Dequeue();
            }

            // 필요 시, 커스텀 프로퍼티에 요약본 저장(선택)
            try
            {
                var arr = _shadowMem.ToArray();
                SetDocProp(wb, PROP_SHADOW, JsonConvert.SerializeObject(arr));
            }
            catch { }

            // (레거시 디버그용) 시트에 실제로 기록하고 싶다면 아래 주석 해제
            /*
            var sh = EnsureShadowSheet(wb);
            TryGetUsedBounds(sh, out var fr, out var fc, out var lr, out var lc);
            int lastRow = lr <= 1 ? 1 : lr;

            int start = Math.Max(2, lastRow + 1);
            var data = new object[items.Count, 5];
            for (int i = 0; i < items.Count; i++)
            {
                data[i, 0] = items[i].table;
                data[i, 1] = items[i].rowKey;
                data[i, 2] = items[i].colUid;
                data[i, 3] = items[i].fp;
                data[i, 4] = now;
            }
            using var r1 = SmartCom<Range>.Wrap(sh.Cells[start, 1] as Range);
            using var r2 = SmartCom<Range>.Wrap(sh.Cells[start + items.Count - 1, 5] as Range);
            using var rg = SmartCom<Range>.Wrap(sh.Range[r1.Value, r2.Value]);
            rg.Value!.Value2 = data;
            */
        }

        internal static Dictionary<string, string> BuildColUidMap(Excel.Worksheet ws, Excel.Range header)
        {
            var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 1; i <= header.Columns.Count; i++)
            {
                using var hc = SmartCom<Range>.Wrap(header.Cells[1, i] as Excel.Range);
                var name = Convert.ToString((hc.Value as Range)!.Value2, CultureInfo.InvariantCulture) ?? "";
                if (!string.IsNullOrWhiteSpace(name))
                    map[name] = name;
            }
            return map;
        }

        // ───────────────────────── 여기부터: 시트 리네임/삭제 처리 ─────────────────────────
        internal bool HandleSheetRenamed(Excel.Worksheet ws, string oldName, string newName, Func<string, string, bool>? tryRenameTable)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(oldName) || string.IsNullOrWhiteSpace(newName)) return false;
                if (oldName.StartsWith(".", StringComparison.Ordinal) || newName.StartsWith(".", StringComparison.Ordinal))
                    return true;

                var wb = (Excel.Workbook)ws.Parent;

                // 기존 canonical 이름 — Worksheet.CustomProperties 최우선
                string oldTable = oldName;
                try
                {
                    using var wsW = SmartCom<Excel.Worksheet>.Wrap(ws);
                    if (TryGetWsProp(wsW.Value!, WS_PROP_TABLE, out var t) && !string.IsNullOrWhiteSpace(t))
                        oldTable = t;
                }
                catch { }

                // 메타 보조(기존 로직 유지)
                if (_sheets.TryGetValue(oldName, out var meta))
                    oldTable = string.IsNullOrWhiteSpace(meta.TableName) ? oldName : meta.TableName;

                bool renamedOnServer = false;
                try
                {
                    if (tryRenameTable != null)
                        renamedOnServer = tryRenameTable(oldTable, newName);
                }
                catch { /* ignore */ }

                // 헤더 마커 이름 갱신(가능하면)
                var oldKey = HeaderNameOf(oldName);
                var newKey = HeaderNameOf(newName);
                if (TryGetHeaderMarkerByKey(wb, oldKey, out var oldHeaderRange))
                {
                    try
                    {
                        using var wbn = SmartCom<Names>.Wrap(wb.Names);
                        var sheetName = ws.Name.Replace("'", "''");
                        var addr = oldHeaderRange.Address[true, true, Excel.XlReferenceStyle.xlA1, false];
                        var refersTo = $"='{sheetName}'!{addr}";
                        using var _ = SmartCom<Name>.Wrap(wbn.Value!.Add(Name: newKey, RefersTo: refersTo));
                        ClearHeaderMarkerByKey(wb, oldKey);
                        try { var nm = TryFindName(wbn.Value!, newKey); if (nm != null) nm.Visible = false; } catch { }
                    }
                    catch { /* fallback: 재계산하여 새 마커 */ }
                }
                else
                {
                    try
                    {
                        var hdr = GetHeaderRange(ws);
                        SetHeaderMarker(ws, hdr);
                    }
                    catch { }
                }

                // 메타 키(딕셔너리 키)는 새 시트명으로 이동
                if (_sheets.TryGetValue(oldName, out var metaOld))
                {
                    _sheets.Remove(oldName);
                    _sheets[newName] = metaOld;

                    // 서버 rename 성공시에만 canonical 테이블명 갱신
                    if (renamedOnServer)
                        metaOld.TableName = newName;
                }
                else
                {
                    // 새로 등록되는 시트. TableName 은 비워두고, 커밋 시 초기화된다.
                    var m = GetOrCreateSheet(newName);
                    if (renamedOnServer && string.IsNullOrWhiteSpace(m.TableName))
                        m.TableName = newName;
                }

                if (renamedOnServer)
                {
                    try { SetWsProp(ws, WS_PROP_TABLE, newName); } catch { }
                    // 메타 canonical도 이미 갱신하는 구간 그대로 유지
                }

                return true;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>테이블명으로 워크시트를 찾는다. (캐시 사용하지 않고 매번 통합문서 스캔)</summary>
        internal static Excel.Worksheet? FindWorksheetByTable(string table, out XqlSheet.Meta? smeta)
        {
            smeta = null;

            // 1) ActiveWorkbook 우선
            using (var wbW = SmartCom<Excel.Workbook>.Wrap(XqlAddIn.App!.ActiveWorkbook))
            {
                var hit = ScanWorkbookForTable(wbW.Value, table, out smeta);
                if (hit != null) return hit;
            }

            // 2) 전체 Workbooks 안전 순회
            using (var booksW = SmartCom<Excel.Workbooks>.Wrap(XqlAddIn.App!.Workbooks))
            {
                int n = booksW.Value?.Count ?? 0;
                for (int i = 1; i <= n; i++)
                {
                    Excel.Workbook? wb = null;
                    try
                    {
                        wb = booksW.Value![i];
                        var hit = ScanWorkbookForTable(wb, table, out smeta);
                        if (hit != null) return hit;
                    }
                    catch { /* 다음 워크북 계속 */ }
                }
            }
            return null;

            static Excel.Worksheet? ScanWorkbookForTable(Excel.Workbook? wb, string table, out XqlSheet.Meta? meta)
            {
                meta = null; if (wb == null) return null;
                try
                {
                    foreach (Excel.Worksheet w in wb.Worksheets)
                    {
                        try
                        {
                            if (XqlAddIn.Sheet!.TryGetSheet(w.Name, out var m))
                            {
                                var t = string.IsNullOrWhiteSpace(m.TableName) ? w.Name : m.TableName!;
                                if (string.Equals(t, table, StringComparison.OrdinalIgnoreCase)) { meta = m; return w; }
                            }
                            else if (string.Equals(w.Name, table, StringComparison.OrdinalIgnoreCase))
                            { meta = XqlAddIn.Sheet!.GetOrCreateSheet(w.Name); return w; }
                        }
                        catch { /* skip damaged sheet */ }
                    }
                }
                catch { }
                return null;
            }
        }

        internal static bool NeedsBootstrap(Excel.Worksheet ws)
        {
            try
            {
                if (TryGetHeaderMarker(ws, out var hdr)) { using var _ = SmartCom<Range>.Wrap(hdr); return false; }

                if (!TryGetUsedBounds(ws, out var fr, out var fc, out var lr, out var lc)) return false;
                if (fr == lr && fc == lc) return true; // 사실상 비어있음(1셀)

                using var header = SmartCom<Range>.Wrap(GetHeaderRange(ws));
                return IsFallbackLetterHeader((header.Value as Range)!);
            }
            catch { return false; }
        }

        internal bool HandleSheetDeleted(Excel.Workbook wb, string sheetName, Func<string, bool>? tryDropTable)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(sheetName)) return false;
                if (sheetName.StartsWith(".", StringComparison.Ordinal)) return true;

                string table = sheetName;
                if (_sheets.TryGetValue(sheetName, out var meta))
                {
                    table = string.IsNullOrWhiteSpace(meta.TableName) ? sheetName : meta.TableName;
                }

                try
                {
                    if (tryDropTable != null)
                        _ = tryDropTable(table);
                }
                catch { /* ignore */ }

                ClearHeaderMarkerByKey(wb, HeaderNameOf(sheetName));
                _sheets.Remove(sheetName);

                return true;
            }
            catch
            {
                return false;
            }
        }

        internal static bool TryResolveTableName(Excel.Worksheet ws, out string? table)
        {
            table = null;
            try
            {
                if (ws == null) return false;

                // 1) Worksheet.CustomProperties > 2) 메타 > 3) 시트명
                if (TryGetWsProp(ws, WS_PROP_TABLE, out var t) && !string.IsNullOrWhiteSpace(t))
                {
                    table = t;
                    return true;
                }

                var sm = XqlAddIn.Sheet?.GetOrCreateSheet(ws.Name);
                var name = sm != null && !string.IsNullOrWhiteSpace(sm.TableName) ? sm.TableName : ws.Name;
                table = name;
                return !string.IsNullOrWhiteSpace(table);
            }
            catch { return false; }
        }
    }
}
