// XqlSheet.cs
using ExcelDna.Integration;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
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
        // ───────────────────────── Persisted State / Meta
        internal const string PROP_STATE = "XQLITE_STATE_V1";           // 전역 KV(JSON) — 워크북 CustomDocumentProperties
        internal const string WS_PROP_META = "XQLITE_WS_META_V1";         // 시트 메타(JSON) — 워크시트 CustomProperties
        internal const string WS_PROP_TABLE = "XQLITE_SHEET_TABLE_V1";    // canonical table name (소유: XqlSheet)
        internal const string WS_PROP_GUID = "XQLITE_SHEET_GUID_V1";     // worksheet GUID    (소유: XqlSheet)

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

            // 🔹 서버 스키마 기준 "원래 컬럼 이름"
            //    - 처음 생성/동기화 시 헤더 이름을 여기에도 저장
            //    - 이후 헤더 텍스트가 바뀌어도 이 값으로 rename 매핑 가능
            public string? Name { get; set; }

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

        /// <summary>모든 워크시트의 WS_PROP_META(JSON)를 읽어 Local 레지스트리에 로드.</summary>
        internal void LoadMetaFromWorkbook(Excel.Workbook wb)
        {
            try
            {
                _sheets.Clear();
                foreach (Excel.Worksheet ws in wb.Worksheets)
                {
                    try
                    {
                        if (!TryGetWsProp(ws, WS_PROP_META, out var js) || string.IsNullOrWhiteSpace(js))
                            continue;

                        var md = JsonConvert.DeserializeObject<MetaDto.SheetMeta>(js) ?? new MetaDto.SheetMeta();
                        var m = new Meta
                        {
                            TableName = md.TableName ?? "",
                            KeyColumn = string.IsNullOrWhiteSpace(md.KeyColumn) ? "id" : md.KeyColumn!
                        };

                        if (md.Columns != null)
                        {
                            foreach (var kv in md.Columns)
                            {
                                if (string.IsNullOrWhiteSpace(kv.Key) || kv.Value == null) continue;
                                m.SetColumn(kv.Key, new ColumnType { Kind = kv.Value.Kind, Nullable = kv.Value.Nullable });
                            }
                        }
                        _sheets[ws.Name] = m;
                    }
                    catch { /* skip damaged sheet */ }
                }

                _metaLoadedOnce = true;
            }
            catch (Exception ex)
            {
                XqlLog.Warn($"LoadMetaFromWorkbook failed: {ex.Message}");
            }
        }

        /// <summary>현재 레지스트리를 각 워크시트 CustomProperties(WS_PROP_META)에 저장.</summary>
        internal void SaveMetaToWorkbook(Excel.Workbook wb)
        {
            try
            {
                foreach (var (sheetName, meta) in _sheets)
                {
                    try
                    {
                        foreach (Excel.Worksheet ws in wb.Worksheets)
                        {
                            if (ws.Name.Equals(sheetName, StringComparison.Ordinal))
                            {
                                var dto = new MetaDto.SheetMeta
                                {
                                    TableName = meta.TableName ?? "",
                                    KeyColumn = string.IsNullOrWhiteSpace(meta.KeyColumn) ? "id" : meta.KeyColumn,
                                    Columns = meta.Columns.ToDictionary(
                                        c => c.Key,
                                        c => new MetaDto.ColMeta { Kind = c.Value.Kind, Nullable = c.Value.Nullable })
                                };
                                SetWsProp(ws, WS_PROP_META, JsonConvert.SerializeObject(dto));
                                break;
                            }
                        }
                    }
                    catch { /* sheet might be missing */ }
                }
            }
            catch (Exception ex)
            {
                XqlLog.Warn($"SaveMetaToWorkbook failed: {ex.Message}");
            }
        }

        /// <summary>활성 워크북이 있으면 메타 저장(실패 무시). BeforeSave/BeforeClose에서 한 줄로 호출용.</summary>
        internal static void SaveMetaToActiveWorkbookIfAny()
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try
                {
                    using var wbW = SmartCom<Excel.Workbook>.Wrap(XqlAddIn.App!.ActiveWorkbook);
                    if (wbW?.Value == null) return;
                    XqlAddIn.Sheet?.SaveMetaToWorkbook(wbW.Value);
                }
                catch { }
            });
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

        // DTO for persistence (per sheet)
        private sealed class MetaDto
        {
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
        internal static bool TryGetWsProp(Excel.Worksheet ws, string name, out string value)
        {
            value = "";
            if (ws == null || string.IsNullOrWhiteSpace(name)) return false;
            object props = null!;
            try
            {
                props = ws.CustomProperties; // Excel.CustomProperties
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
        /// <summary>테이블명으로 등록된 시트명을 역으로 찾는다. (메타 레지스트리 기준)</summary>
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

        /// <summary>시트 이름으로 메타를 제거한다. (시트 삭제 핸들러 외 수동 정리용)</summary>
        internal bool UnregisterSheet(string sheetName)
            => !string.IsNullOrWhiteSpace(sheetName) && _sheets.Remove(sheetName);

        /// <summary>테이블 이름으로 메타를 제거한다. (테이블 드롭/변경 시 수동 정리용)</summary>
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
                using (var used = SmartCom<Excel.Range>.Wrap(ws.UsedRange))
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
                using (var lastCell = SmartCom<Excel.Range>.Wrap(ws.Cells.SpecialCells(Excel.XlCellType.xlCellTypeLastCell) as Excel.Range))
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
                using (var after = SmartCom<Excel.Range>.Wrap(ws.Cells[1, 1] as Excel.Range))
                using (var finder = SmartCom<Excel.Range>.Wrap(ws.Cells.Find(What: "*",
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
            if (ws == null) throw new ArgumentNullException(nameof(ws));

            // #TODO TryGetHeaderMarker 와 GetHeaderRange를 합쳐야 될거 같은데?
            // 1) 마커가 있으면 무조건 그 Range를 사용
            Excel.Range headerRange;
            if (TryGetHeaderMarker(ws, out var markedHeader) && markedHeader != null)
            {
                headerRange = markedHeader;
            }
            else
            {
                // 2) 없을 때만 UsedRange 기반 추론
                headerRange = GetHeaderRange(ws);
            }

            using var headerWrapped = SmartCom<Excel.Range>.Wrap(headerRange);
            var detached = headerWrapped.Detach()!;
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
                using var cell = SmartCom<Excel.Range>.Wrap(sh.Cells[hr, c] as Excel.Range);
                string txt = (Convert.ToString(cell.Value?.Value2, CultureInfo.InvariantCulture) ?? "").Trim();
                if (!string.IsNullOrEmpty(txt)) { last = c; break; }
            }

            using var s = SmartCom<Excel.Range>.Wrap(sh.Cells[hr, 1] as Excel.Range);
            using var e = SmartCom<Excel.Range>.Wrap(sh.Cells[hr, last] as Excel.Range);
            return SmartCom<Excel.Range>.Wrap(sh.Range[s.Value, e.Value]).Detach()!;
        }

        internal static List<string> ComputeHeaderNames(Excel.Range header)
        {
            var names = new List<string>(Math.Max(1, header?.Columns.Count ?? 0));
            if (header == null) return names;

            var v2 = header.Value2;
            if (v2 is object[,] v)
            {
                int rows = header.Rows.Count;
                int cols = header.Columns.Count;

                // 단일열일 때도 2D 인덱스로 접근 보장
                for (int c = 1; c <= cols; c++)
                {
                    var raw = (Convert.ToString(v[Math.Min(1, rows), c], CultureInfo.InvariantCulture) ?? string.Empty).Trim();
                    if (string.IsNullOrEmpty(raw))
                    {
                        using var hc = SmartCom<Excel.Range>.Wrap(header.Cells[1, c] as Excel.Range);
                        raw = XqlCommon.ColumnIndexToLetter(hc.Value!.Column);
                    }
                    names.Add(raw);
                }
                return names;
            }

            // 단일 셀 혹은 1차원
            for (int i = 1; i <= header.Columns.Count; i++)
            {
                using var hc = SmartCom<Excel.Range>.Wrap(header.Cells[1, i] as Excel.Range);
                var raw = (Convert.ToString(hc.Value!.Value2, CultureInfo.InvariantCulture) ?? string.Empty).Trim();
                names.Add(string.IsNullOrEmpty(raw) ? XqlCommon.ColumnIndexToLetter(hc.Value.Column) : raw!);
            }
            return names;
        }

        internal static bool IsFallbackLetterHeader(Excel.Range header)
        {
            if (header == null || header.Columns.Count == 0) return true;
            for (int i = 1; i <= header.Columns.Count; i++)
            {
                using var hc = SmartCom<Excel.Range>.Wrap(header.Cells[1, i] as Excel.Range);
                var name = (Convert.ToString(hc.Value!.Value2, CultureInfo.InvariantCulture) ?? "").Trim();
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
                    using var wb = SmartCom<Excel.Workbook>.Wrap(books.Value![i]);
                    if (wb.Value == null) continue;
                    foreach (Excel.Worksheet ws in wb.Value.Worksheets)
                    {
                        try { if (string.Equals(ws.Name, sheetName, StringComparison.Ordinal)) return ws; }
                        catch { }
                    }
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
                using var header = SmartCom<Excel.Range>.Wrap(lo.HeaderRowRange);
                using var body = SmartCom<Excel.Range>.Wrap(lo.DataBodyRange);

                bool hit = false;
                if (header.Value != null)
                {
                    using var inter1 = SmartCom<Excel.Range>.Wrap(XqlCommon.Intersect(ws, rng, header.Value));
                    hit |= inter1.Value != null;
                }
                if (!hit && body.Value != null)
                {
                    using var inter2 = SmartCom<Excel.Range>.Wrap(XqlCommon.Intersect(ws, rng, body.Value));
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

            if (!string.IsNullOrEmpty(sheetHint))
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
                using var header = SmartCom<Excel.Range>.Wrap(lo.HeaderRowRange);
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

        internal static bool TryResolve(RelDesc d, out Excel.Range? target, out int? targetHeaderCol, out Excel.ListObject? lo)
        {
            target = null; targetHeaderCol = null; lo = null;

            try
            {
                using var _ws = SmartCom<Excel.Worksheet>.Wrap(FindWorksheet(d.Sheet));
                if (_ws.Value == null) return false;

                // 1) ListObject 우선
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
                    // 2) 이름관리자(헤더마커) → 3) 1행 Fallback
                    Excel.Range? hdr = null;
                    if (!TryGetHeaderMarker(_ws.Value, out hdr) || hdr == null)
                        hdr = GetHeaderRange(_ws.Value);

                    using var _hdr = SmartCom<Excel.Range>.Wrap(hdr);
                    if (_hdr.Value == null) return false;
                    anchorRow = _hdr.Value.Row;
                    anchorCol = _hdr.Value.Column;
                }

                if (string.Equals(d.Kind, "col", StringComparison.OrdinalIgnoreCase))
                {
                    int col = anchorCol + d.ColOffset;
                    targetHeaderCol = col;
                    using var _cell = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)_ws.Value!.Cells[anchorRow, col]);
                    target = _cell.Detach();
                    return target != null;
                }
                else if (string.Equals(d.Kind, "cell", StringComparison.OrdinalIgnoreCase))
                {
                    int row = (anchorRow + 1) + d.RowOffset; // 데이터 첫행
                    int col = anchorCol + d.ColOffset;
                    using var _cell = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)_ws.Value!.Cells[row, col]);
                    target = _cell.Detach();
                    return target != null;
                }

                return false;
            }
            catch { return false; }
        }


        // ───────────────────────── 기타 유틸
        public static int? FindRowByKey(Excel.Worksheet ws, int firstDataRow, int keyAbsCol, object rowKey)
        {
            try
            {
                using var c1 = SmartCom<Excel.Range>.Wrap(ws.Cells[firstDataRow, keyAbsCol]);
                using var c2 = SmartCom<Excel.Range>.Wrap(ws.Cells[ws.Rows.Count, keyAbsCol]);
                using var col = SmartCom<Excel.Range>.Wrap(ws.Range[c1.Value, c2.Value]);

                using var hit = SmartCom<Excel.Range>.Wrap((col.Value as Excel.Range)!.Find(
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

        internal static string HeaderNameOf(string sheetName)
        {
            if (string.IsNullOrWhiteSpace(sheetName))
                sheetName = "Sheet";

            var sb = new System.Text.StringBuilder("_XQL_HDR_");

            foreach (var ch in sheetName)
            {
                if (char.IsLetterOrDigit(ch) || ch == '_' || ch == '.')
                {
                    sb.Append(ch);
                }
                else if (char.IsWhiteSpace(ch))
                {
                    sb.Append('_');
                }
                else
                {
                    // 괄호, 하이픈, 기타 특수문자 등은 전부 언더바로 치환
                    sb.Append('_');
                }
            }

            // Name 은 숫자로 시작하면 안되므로, 보호용 접두사 한 번 더
            var key = sb.ToString();
            if (!char.IsLetter(key[0]) && key[0] != '_')
                key = "_H_" + key;

            return key;
        }

        // === 안전한 RefersTo 해석기 (RefersToRange 접근 회피) ===
        private static bool TryResolveRefersTo(Excel.Workbook wb, string refersTo, out Excel.Range? range)
        {
            range = null;
            try
            {
                if (string.IsNullOrWhiteSpace(refersTo)) return false;
                var s = refersTo.Trim();
                if (s.StartsWith("=")) s = s.Substring(1);

                // 함수/외부통합문서/3D참조 배제
                if (s.IndexOf('(') >= 0) return false;
                if (s.IndexOf('[') >= 0 || s.IndexOf(']') >= 0) return false;
                var bang = s.LastIndexOf('!');
                if (bang < 0)
                {
                    var defSheet = (wb.ActiveSheet as Excel.Worksheet)?.Name ?? "";
                    if (string.IsNullOrWhiteSpace(defSheet)) return false;
                    using var ws = SmartCom<Excel.Worksheet>.Wrap((Excel.Worksheet)wb.Worksheets[defSheet]);
                    using var r = SmartCom<Excel.Range>.Wrap(ws.Value!.Range[s]);
                    if (r.Value == null) return false;
                    range = r.Detach();
                    return true;
                }

                var sheetName = s.Substring(0, bang).Trim();
                var addr = s.Substring(bang + 1).Trim();

                if (sheetName.StartsWith("'") && sheetName.EndsWith("'"))
                    sheetName = sheetName.Substring(1, sheetName.Length - 2).Replace("''", "'");

                Excel.Worksheet? ws2 = null;
                try { ws2 = (Excel.Worksheet)wb.Worksheets[sheetName]; }
                catch { return false; }

                using var rg = SmartCom<Excel.Range>.Wrap(ws2.Range[addr]);
                if (rg.Value == null) return false;
                range = rg.Detach();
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

                using var wb = SmartCom<Excel.Workbook>.Wrap((Excel.Workbook)ws.Parent);
                using var wbn = SmartCom<Excel.Names>.Wrap(wb.Value!.Names);
                using var wsn = SmartCom<Excel.Names>.Wrap(ws.Names);

                using var nmWB = SmartCom<Excel.Name>.Wrap(TryFindName(wbn.Value!, key));
                using var nmWS = SmartCom<Excel.Name>.Wrap(nmWB.Value == null ? TryFindName(wsn.Value!, key) : null);

                string? refers = null;
                if (nmWB.Value != null) { try { refers = (string?)nmWB.Value.RefersTo; } catch { refers = null; } }
                else if (nmWS.Value != null) { try { refers = (string?)nmWS.Value.RefersTo; } catch { refers = null; } }

                if (string.IsNullOrWhiteSpace(refers)) return false;

                if (!TryResolveRefersTo(wb.Value!, refers!, out var rg) || rg == null) return false;

                headerRange = SmartCom<Excel.Range>.Wrap(rg).Detach()!;
                return true;
            }
            catch { return false; }
        }

        internal static void SetHeaderMarker(Excel.Worksheet ws, Excel.Range header)
        {
            var key = HeaderNameOf(ws.Name);

            using var wb = SmartCom<Excel.Workbook>.Wrap((Excel.Workbook)ws.Parent);
            using var wbn = SmartCom<Excel.Names>.Wrap(wb.Value!.Names);
            using var wsn = SmartCom<Excel.Names>.Wrap(ws.Names);

            TryDeleteName(wsn.Value!, key);
            TryDeleteName(wbn.Value!, key);

            var sheetName = ws.Name.Replace("'", "''");
            var addr = header.Address[true, true, Excel.XlReferenceStyle.xlA1, false];
            var refersTo = $"='{sheetName}'!{addr}";

            using var nm = SmartCom<Excel.Name>.Wrap(wbn.Value!.Add(Name: key, RefersTo: refersTo));
            try { nm.Value!.Visible = false; } catch { }
        }

        internal static void ClearHeaderMarker(Excel.Worksheet ws)
        {
            try
            {
                var key = HeaderNameOf(ws.Name);
                using var wb = SmartCom<Excel.Workbook>.Wrap((Excel.Workbook)ws.Parent);
                using var wbn = SmartCom<Excel.Names>.Wrap(wb.Value!.Names);
                using var wsn = SmartCom<Excel.Names>.Wrap(ws.Names);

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
                using var wbn = SmartCom<Excel.Names>.Wrap(wb.Names);
                using var nmWB = SmartCom<Excel.Name>.Wrap(TryFindName(wbn.Value!, headerKey));
                if (nmWB.Value == null) return false;

                string refers = null!;
                try { refers = (string)nmWB.Value.RefersTo; } catch { return false; }

                if (!TryResolveRefersTo(wb, refers, out var rg) || rg == null) return false;

                headerRange = SmartCom<Excel.Range>.Wrap(rg).Detach()!;
                return true;
            }
            catch { return false; }
        }

        private static void ClearHeaderMarkerByKey(Excel.Workbook wb, string headerKey)
        {
            try
            {
                using var wbn = SmartCom<Excel.Names>.Wrap(wb.Names);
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
                    using var c = SmartCom<Excel.Range>.Wrap(hdr.Cells[1, i]);
                    var n = (Convert.ToString(c.Value!.Value2, CultureInfo.InvariantCulture) ?? "").Trim();
                    if (!string.IsNullOrEmpty(n) &&
                        string.Equals(n, name, StringComparison.OrdinalIgnoreCase))
                        return hdr.Column + i - 1; // 절대 열번호
                }
                return 0;
            }
        }

        // ───────────────────────── 전역 상태 (Workbook CustomDocumentProperties)
        internal static Dictionary<string, string> StateReadAll(Excel.Workbook wb)
        {
            if (TryGetDocProp(wb, PROP_STATE, out var json) && !string.IsNullOrWhiteSpace(json))
            {
                try
                {
                    var map = Newtonsoft.Json.JsonConvert.DeserializeObject<Dictionary<string, string>>(json);
                    if (map != null) return new Dictionary<string, string>(map, StringComparer.Ordinal);
                }
                catch { }
            }
            return new Dictionary<string, string>(StringComparer.Ordinal);
        }

        internal static void StateSetMany(Excel.Workbook wb, IReadOnlyDictionary<string, string> kv)
        {
            if (kv == null || kv.Count == 0) return;

            var exist = StateReadAll(wb);
            foreach (var p in kv) exist[p.Key] = p.Value ?? "";
            try
            {
                SetDocProp(wb, PROP_STATE, Newtonsoft.Json.JsonConvert.SerializeObject(exist));
            }
            catch { /* ignore */ }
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
                if (TryGetHeaderMarker(ws, out var hdr)) { using var _ = SmartCom<Excel.Range>.Wrap(hdr); return false; }

                if (!TryGetUsedBounds(ws, out var fr, out var fc, out var lr, out var lc)) return false;
                if (fr == lr && fc == lc) return true; // 사실상 비어있음(1셀)

                using var header = SmartCom<Excel.Range>.Wrap(GetHeaderRange(ws));
                return IsFallbackLetterHeader((header.Value as Excel.Range)!);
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

                // 1) Worksheet.CustomProperties(WS_PROP_TABLE) > 2) 메타 > 3) 시트명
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

        // ───────────────────────── Canonical rename consolidation (핵심 수정)
        /// <summary>
        /// 서버에서 테이블 rename(oldTable → newTable)이 성공했을 때,
        /// 로컬 메타 레지스트리를 "단일 엔트리"로 정리한다.
        /// - sheetName: 현재 Excel 시트 이름(= 새 이름)
        /// - oldTable : 서버 rename 이전 canonical
        /// - newTable : 서버 rename 이후 canonical(= 보통 sheetName)
        /// </summary>
        internal void OnServerRenameSuccess(string sheetName, string oldTable, string newTable)
        {
            try
            {
                LazyLoadMetaFromActiveWorkbook();
                if (string.IsNullOrWhiteSpace(sheetName) || string.IsNullOrWhiteSpace(oldTable) || string.IsNullOrWhiteSpace(newTable)) return;

                var meta = GetOrCreateSheet(sheetName);
                meta.TableName = newTable;

                // 1) 동일 canonical을 가리키는 다른 시트키 제거
                static string CanonicalOf(KeyValuePair<string, Meta> kv)
                    => string.IsNullOrWhiteSpace(kv.Value.TableName) ? kv.Key : kv.Value.TableName;
                var toRemove = new List<string>();
                foreach (var kv in _sheets)
                {
                    if (string.Equals(kv.Key, sheetName, StringComparison.Ordinal)) continue;
                    var can = CanonicalOf(kv);
                    if (string.Equals(can, oldTable, StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(can, newTable, StringComparison.OrdinalIgnoreCase))
                        toRemove.Add(kv.Key);
                }
                foreach (var k in toRemove) _sheets.Remove(k);

                // 2) 워크시트 커스텀 속성 갱신 + 이전 잔재 청소
                using var ws = SmartCom<Excel.Worksheet>.Wrap(FindWorksheet(sheetName));
                if (ws?.Value != null)
                {
                    try { SetWsProp(ws.Value, WS_PROP_TABLE, newTable); } catch { }
                    try
                    {
                        var dto = new MetaDto.SheetMeta
                        {
                            TableName = newTable,
                            KeyColumn = string.IsNullOrWhiteSpace(meta.KeyColumn) ? "id" : meta.KeyColumn,
                            Columns = meta.Columns.ToDictionary(
                                c => c.Key,
                                c => new MetaDto.ColMeta { Kind = c.Value.Kind, Nullable = c.Value.Nullable })
                        };
                        SetWsProp(ws.Value, WS_PROP_META, JsonConvert.SerializeObject(dto));
                    }
                    catch { }
                }

                // 3) 이름관리자 헤더마커도 최신 시트명으로 재설정(안전)
                if (ws?.Value != null && TryGetHeaderMarker(ws.Value, out var hdr))
                {
                    try { SetHeaderMarker(ws.Value, hdr); } catch { }
                }
            }
            catch (Exception ex)
            {
                XqlLog.Warn($"OnServerRenameSuccess failed: {ex.Message}");
            }
        }
    }
}
