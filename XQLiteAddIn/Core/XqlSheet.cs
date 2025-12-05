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
        internal const string WS_PROP_HEADER_A1 = "XQLITE_HEADER_A1_V1";      // 헤더 A1 주소("$A$3:$Q$3")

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

        // ======================================================================
        // Workbook ←→ Local registry sync
        // ======================================================================
        internal void LoadMetaFromWorkbook(Excel.Workbook wb)
        {
            try
            {
                _sheets.Clear();

                foreach (Excel.Worksheet ws in wb.Worksheets)
                {
                    try
                    {
                        if (!TryGetWsProp(ws, WS_PROP_META, out var js) ||
                            string.IsNullOrWhiteSpace(js))
                            continue;

                        var dto = JsonConvert.DeserializeObject<MetaDto.SheetMeta>(js) ?? new();
                        var m = new Meta
                        {
                            TableName = dto.TableName ?? "",
                            KeyColumn = string.IsNullOrWhiteSpace(dto.KeyColumn) ? "id" : dto.KeyColumn
                        };

                        if (dto.Columns != null)
                        {
                            foreach (var kv in dto.Columns)
                            {
                                m.Columns[kv.Key] = new ColumnType
                                {
                                    Kind = kv.Value.Kind,
                                    Nullable = kv.Value.Nullable
                                };
                            }
                        }

                        _sheets[ws.Name] = m;
                    }
                    catch { }
                }

                _metaLoadedOnce = true;
            }
            catch (Exception ex)
            {
                XqlLog.Warn($"LoadMetaFromWorkbook failed: {ex.Message}");
            }
        }

        internal void SaveMetaToWorkbook(Excel.Workbook wb)
        {
            try
            {
                foreach (var (sheetName, meta) in _sheets)
                {
                    foreach (Excel.Worksheet ws in wb.Worksheets)
                    {
                        if (!ws.Name.Equals(sheetName, StringComparison.Ordinal))
                            continue;

                        var dto = new MetaDto.SheetMeta
                        {
                            TableName = meta.TableName,
                            KeyColumn = meta.KeyColumn,
                            Columns = meta.Columns.ToDictionary(
                                c => c.Key,
                                c => new MetaDto.ColMeta { Kind = c.Value.Kind, Nullable = c.Value.Nullable })
                        };

                        SetWsProp(ws, WS_PROP_META, JsonConvert.SerializeObject(dto));
                        break;
                    }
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

        internal static List<string> ComputeHeaderNames(Excel.Range header)
        {
            int cols = 0;
            try { cols = header.Columns.Count; } catch { return new List<string>(); }
            var names = new List<string>(cols);

            // 속도를 위해 Value2로 한 번에 읽기 시도
            object[,]? values = null;
            try { values = header.Value2 as object[,]; } catch { }

            for (int i = 1; i <= cols; i++)
            {
                string raw = "";

                // 1차: 배열에서 읽기
                if (values != null)
                {
                    try { raw = Convert.ToString(values[1, i], CultureInfo.InvariantCulture) ?? ""; } catch { }
                }

                // 2차: 비어있으면 셀 직접 접근 (병합 셀 등)
                if (string.IsNullOrWhiteSpace(raw))
                {
                    using var cell = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)header.Cells[1, i]);
                    try
                    {
                        if (cell.Value?.MergeCells is bool m && m)
                        {
                            using var ma = SmartCom<Excel.Range>.Wrap(cell.Value.MergeArea);
                            using var first = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)ma.Value!.Cells[1, 1]);
                            raw = Convert.ToString(first.Value?.Value2, CultureInfo.InvariantCulture) ?? "";
                        }
                        else
                        {
                            raw = Convert.ToString(cell.Value?.Value2, CultureInfo.InvariantCulture) ?? "";
                        }
                    }
                    catch { }
                }

                // 빈 문자열은 그대로 둠 (Fallback 금지)
                names.Add(raw.Trim());
            }
            return names;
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
            target = null;
            targetHeaderCol = null;
            lo = null;

            try
            {
                using var _ws = SmartCom<Excel.Worksheet>.Wrap(FindWorksheet(d.Sheet));
                if (_ws.Value == null) return false;

                var ws = _ws.Value;

                // 1) ListObject 우선 (테이블이 실제 Excel 표로 연결되어 있는 경우)
                using var _lo = SmartCom<Excel.ListObject>.Wrap(
                    FindListObject(ws, d.Table) ?? FindListObjectByTable(ws, d.Table));

                Excel.Range? headerRange = null;
                XqlHeaderLayout? layout = null;

                if (_lo.Value != null && _lo.Value.HeaderRowRange != null)
                {
                    using var _hdr = SmartCom<Excel.Range>.Wrap(_lo.Value.HeaderRowRange);
                    headerRange = _hdr.Value;
                    // 현재 표 헤더 레이아웃으로 재해석 (멀티 세그먼트 포함)
                    XqlHeaderLayoutScanner.TryFromHeaderRange(ws, headerRange!, out layout);
                    lo = _lo.Detach();
                }
                else
                {
                    // 2) 메타 헤더 마커 기반
                    if (!TryGetHeaderMarker(ws, out var hdr) || hdr == null)
                        return false; // 헤더 없으면 해석 불가

                    using var _hdr = SmartCom<Excel.Range>.Wrap(hdr);
                    headerRange = _hdr.Value;
                    XqlHeaderLayoutScanner.TryFromHeaderRange(ws, headerRange!, out layout);
                }

                if (headerRange == null)
                    return false;

                // anchorRow/anchorCol 은 키 생성 시점의 값이므로,
                // 현재 레이아웃을 기준으로 다시 anchor 를 잡는다.
                int anchorRow;
                int anchorCol;

                if (layout != null)
                {
                    anchorRow = layout.HeaderRow;
                    anchorCol = layout.FirstHeaderCol;
                }
                else
                {
                    anchorRow = headerRange.Row;
                    anchorCol = headerRange.Column;
                }

                // ───────────────────── kind == "col"
                if (string.Equals(d.Kind, "col", StringComparison.OrdinalIgnoreCase))
                {
                    int excelCol;
                    if (layout != null)
                    {
                        // d.ColOffset 는 논리 컬럼 인덱스
                        if (!layout.TryMapLogicalToExcel(d.ColOffset, out excelCol))
                            return false;
                    }
                    else
                    {
                        excelCol = anchorCol + d.ColOffset;
                    }

                    using var cell = SmartCom<Excel.Range>.Wrap(ws.Cells[anchorRow, excelCol] as Excel.Range);
                    target = cell.Detach();
                    targetHeaderCol = excelCol;
                    return target != null;
                }

                // ───────────────────── kind == "cell"
                if (string.Equals(d.Kind, "cell", StringComparison.OrdinalIgnoreCase))
                {
                    int excelRow;
                    int excelCol;

                    if (layout != null)
                    {
                        // rowOffset: 헤더 바로 아래가 0 이므로 +1
                        excelRow = layout.HeaderRow + 1 + d.RowOffset;
                        if (!layout.TryMapLogicalToExcel(d.ColOffset, out excelCol))
                            return false;
                    }
                    else
                    {
                        excelRow = anchorRow + 1 + d.RowOffset;
                        excelCol = anchorCol + d.ColOffset;
                    }

                    using var cell = SmartCom<Excel.Range>.Wrap(ws.Cells[excelRow, excelCol] as Excel.Range);
                    target = cell.Detach();
                    targetHeaderCol = excelCol;
                    return target != null;
                }

                return false;
            }
            catch
            {
                return false;
            }
        }
        internal static string HeaderNameOf(string sheetName) => $"_XQL_HDR_{sheetName}";

        /// <summary>
        /// WS_PROP_HEADER_A1 값을 읽어 Range 를 생성.
        /// </summary>
        internal static bool TryGetHeaderMarker(Excel.Worksheet ws, out Excel.Range? header, out List<string> names)
        {
            header = null;
            names = new();

            if (!TryGetWsProp(ws, WS_PROP_HEADER_A1, out string addr)) return false;
            if (string.IsNullOrWhiteSpace(addr)) return false;

            try
            {
                using var r = SmartCom<Excel.Range>.Wrap(ws.Range[addr]);
                if (r.Value == null) return false;

                header = r.Detach();
                names = ComputeHeaderNames(header!);
                return true;
            }
            catch
            {
                return false;
            }
        }

        internal static bool TryGetHeaderMarker(Excel.Worksheet ws, out Excel.Range? header)
            => TryGetHeaderMarker(ws, out header, out _);

        // ────────────────────────────────────────────────────────────────────────
        // 헤더 마커 생성 (Worksheet-level Name + sheet-less RefersTo)
        // ────────────────────────────────────────────────────────────────────────
        /// <summary>
        /// 헤더 Range 주소("$A$3:$Q$3")를 WS_PROP_HEADER_A1 에 저장한다.
        /// </summary>
        internal static void SetHeaderMarker(Excel.Worksheet ws, Excel.Range header)
        {
            if (ws == null || header == null) return;

            string addr = header.Address[
                RowAbsolute: true,
                ColumnAbsolute: true,
                ReferenceStyle: Excel.XlReferenceStyle.xlA1,
                External: false];

            SetWsProp(ws, WS_PROP_HEADER_A1, addr);
        }

        internal static void ClearHeaderMarker(Excel.Worksheet ws)
            => SetWsProp(ws, WS_PROP_HEADER_A1, "");

        private static void ClearHeaderMarkerByKey(Excel.Worksheet ws, string headerKey)
        {
            try
            {
                using var wsn = SmartCom<Excel.Names>.Wrap(ws.Names);
                TryDeleteName(wsn.Value!, headerKey);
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
            if (header == null) return 0;

            // 1) 명시된 keyName 우선
            if (!string.IsNullOrWhiteSpace(keyName))
            {
                int hit = FindBy(header, keyName);
                if (hit > 0) return hit;
            }

            // 2) id, key 순으로 폴백
            int id = FindBy(header, "id");
            if (id > 0) return id;

            int key = FindBy(header, "key");
            if (key > 0) return key;

            // 3) 그래도 못 찾으면 헤더의 첫 번째 셀 Column 사용
            try
            {
                using var first = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)header.Cells[1, 1]);
                if (first?.Value != null)
                    return first.Value.Column;
            }
            catch
            {
                // ignore
            }

            // 최종 폴백: Range.Column
            return header.Column;

            static int FindBy(Excel.Range hdr, string name)
            {
                for (int i = 1; i <= hdr.Columns.Count; i++)
                {
                    try
                    {
                        using var c = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)hdr.Cells[1, i]);
                        if (c?.Value == null) continue;

                        var n = (Convert.ToString(c.Value.Value2, CultureInfo.InvariantCulture) ?? "").Trim();
                        if (!string.IsNullOrEmpty(n) &&
                            string.Equals(n, name, StringComparison.OrdinalIgnoreCase))
                        {
                            // ✅ 실제 셀의 Column 반환 (멀티 세그먼트 안전)
                            return c.Value.Column;
                        }
                    }
                    catch
                    {
                        // ignore this cell and continue
                    }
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
                // 마커가 있으면 이미 관리 중인 시트이므로 Bootstrap(초기화) 불필요
                if (TryGetHeaderMarker(ws, out _)) return false;

                // 마커가 없으면, 이 시트는 XQLite 관리 대상이 아님.
                // 사용자가 '헤더 설치'를 하기 전까지는 아무것도 하지 않음.
                return false;
            }
            catch { return false; }
        }

        // XqlSheet.cs 내에 기존 메서드 전체 교체
        internal static bool IsFallbackLetterHeader(Excel.Range header)
        {
            if (header == null) return true;

            int cols;
            try { cols = header.Columns.Count; }
            catch { return true; }

            if (cols <= 0) return true;

            for (int i = 1; i <= cols; i++)
            {
                using var hW = SmartCom<Excel.Range>.Wrap((Excel.Range)header.Cells[1, i]);
                var h = hW.Value;
                if (h == null) continue;

                string? text = null;
                try { text = Convert.ToString(h.Value2)?.Trim(); }
                catch { text = null; }

                int colIndex;
                try { colIndex = h.Column; }
                catch { continue; }

                var expected = XqlCommon.ColumnIndexToLetter(colIndex);
                if (!string.Equals(text, expected, StringComparison.OrdinalIgnoreCase))
                {
                    // 하나라도 "A,B,C..." 패턴이 아니면 폴백 헤더가 아니다.
                    return false;
                }
            }

            // 모든 셀이 자신의 컬럼 레터와 동일하면 폴백 헤더로 간주
            return true;
        }


        internal bool HandleSheetDeleted(Excel.Worksheet ws, string sheetName, Func<string, bool>? tryDropTable)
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

                ClearHeaderMarkerByKey(ws, HeaderNameOf(sheetName));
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
                    try { SetHeaderMarker(ws.Value, hdr!); } catch { }
                }
            }
            catch (Exception ex)
            {
                XqlLog.Warn($"OnServerRenameSuccess failed: {ex.Message}");
            }
        }
    }
}
