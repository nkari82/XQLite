// XqlCommon.cs (cleaned & production-hardened)
using ExcelDna.Integration;
using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Runtime.ConstrainedExecution;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Excel = Microsoft.Office.Interop.Excel;

namespace XQLite.AddIn
{
    internal static class XqlCommon
    {
        static XqlCommon()
        {
        }

        /// <summary>
        /// Excel UI 스레드에서 동기 delegate를 실행하여 결과를 Task로 돌려줍니다.
        /// - UI 스레드인 경우 즉시 실행(빠른 경로)
        /// - 비-UI 스레드 → QueueAsMacro로 hop
        /// - work 내부에서 획득한 COM은 반드시 ReleaseCom로 정리하세요.
        /// </summary>
        internal static Task<T> OnExcelThreadAsync<T>(
            Func<T> work,
            int? timeoutMs = null,
            CancellationToken ct = default)
        {
            if (work == null) throw new ArgumentNullException(nameof(work));

            var tcs = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);

            // timeout / cancel 설정
            CancellationTokenSource? linkedCts = null;
            var token = ct;
            if (timeoutMs is int ms && ms > 0)
            {
                linkedCts = CancellationTokenSource.CreateLinkedTokenSource(ct);
                linkedCts.CancelAfter(ms);
                token = linkedCts.Token;
            }

            var reg = token.CanBeCanceled ? token.Register(() => tcs.TrySetCanceled(token)) : default;

            // 완료/실패 후 등록 해제/CTS 정리
            tcs.Task.ContinueWith(_ =>
            {
                try { reg.Dispose(); } catch { }
                try { linkedCts?.Dispose(); } catch { }
            }, TaskScheduler.Default);

            try
            {
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    if (token.IsCancellationRequested || tcs.Task.IsCompleted) return;

                    try
                    {
                        var r = work();
                        tcs.TrySetResult(r);
                    }
                    catch (Exception ex)
                    {
                        tcs.TrySetException(ex);
                    }
                });
            }
            catch (Exception qex)
            {
                tcs.TrySetException(qex);
            }

            return tcs.Task;
        }

        /// <summary>
        /// UI → BG → UI 세 단계 파이프라인을 안전하게 수행합니다.
        /// - captureOnUi : Excel UI 스레드에서 스냅샷(TSnap) 캡처 (COM RCW 보관 금지)
        /// - workOnBg    : 백그라운드(절대 COM 접근 금지)에서 스냅샷 기반 연산
        /// - applyOnUi   : 결과를 UI에 반영 (Excel 개체 접근 가능)
        /// 각 단계 사이에 CancellationToken을 체크합니다.
        /// </summary>
        internal static async Task BridgeAsync<TSnap, TResult>(
            Func<TSnap> captureOnUi,
            Func<TSnap, CancellationToken, Task<TResult>> workOnBg,
            Action<TResult> applyOnUi,
            CancellationToken ct = default)
        {
            if (captureOnUi is null) throw new ArgumentNullException(nameof(captureOnUi));
            if (workOnBg is null) throw new ArgumentNullException(nameof(workOnBg));
            if (applyOnUi is null) throw new ArgumentNullException(nameof(applyOnUi));

            ct.ThrowIfCancellationRequested();

            TSnap snap;
            try
            {
                snap = await OnExcelThreadAsync(captureOnUi).ConfigureAwait(false);
            }
            catch (OperationCanceledException) { throw; }
            catch (Exception ex)
            {
                try { XqlLog.Warn("BridgeAsync.captureOnUi failed: " + ex.Message); } catch { }
                throw;
            }

            ct.ThrowIfCancellationRequested();

            TResult result;
            try
            {
                result = await workOnBg(snap, ct).ConfigureAwait(false);
            }
            catch (OperationCanceledException) { throw; }
            catch (Exception ex)
            {
                try { XqlLog.Warn("BridgeAsync.workOnBg failed: " + ex.Message); } catch { }
                throw;
            }

            ct.ThrowIfCancellationRequested();

            try
            {
                await OnExcelThreadAsync(() =>
                {
                    applyOnUi(result);
                    return 0;
                }).ConfigureAwait(false);
            }
            catch (OperationCanceledException) { throw; }
            catch (Exception ex)
            {
                try { XqlLog.Warn("BridgeAsync.applyOnUi failed: " + ex.Message); } catch { }
                throw;
            }
        }

        internal static int FindColumnAbsolute(Excel.Range rg, string name)
        {
            if (rg == null) return 0;

            if (!string.IsNullOrWhiteSpace(name))
            {

                for (int i = 1; i <= rg.Columns.Count; i++)
                {
                    try
                    {
                        using var c = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)rg.Cells[1, i]);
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

            }

            // 최종 폴백: Range.Column
            return rg.Column;
        }

        internal static int GetLastDataRowUnified(
            Excel.Worksheet ws,
            Excel.Range header,
            int firstDataRow,
            int logicalColumnCount)
        {
            if (ws == null || header == null) return 0;

            int lastUsedRow = 0;
            try
            {
                using var usedW = SmartCom<Excel.Range>.Wrap(ws.UsedRange);
                var used = usedW.Value;
                if (used != null)
                    lastUsedRow = used.Row + used.Rows.Count - 1;
            }
            catch
            {
                lastUsedRow = 0;
            }

            if (lastUsedRow <= 0) return 0;

            int lastCandidateRow = Math.Max(firstDataRow, lastUsedRow);

            int hdrCols;
            try { hdrCols = header.Columns.Count; }
            catch { hdrCols = 0; }

            if (hdrCols <= 0) return 0;

            int lastDataRow = 0;

            for (int i = 1; i <= hdrCols; i++)
            {
                Excel.Range? hcell = null;
                Excel.Range? colRange = null;
                try
                {
                    hcell = (Excel.Range)header.Cells[1, i];
                    int absCol = hcell.Column;

                    colRange = ws.Range[
                        ws.Cells[firstDataRow, absCol],
                        ws.Cells[lastCandidateRow, absCol]
                    ];

                    var lastNonEmpty = colRange.Find(
                        What: "*",
                        After: Type.Missing,
                        LookIn: Excel.XlFindLookIn.xlFormulas,
                        LookAt: Excel.XlLookAt.xlPart,
                        SearchOrder: Excel.XlSearchOrder.xlByRows,
                        SearchDirection: Excel.XlSearchDirection.xlPrevious,
                        MatchCase: false,
                        SearchFormat: Type.Missing);

                    if (lastNonEmpty != null)
                        lastDataRow = Math.Max(lastDataRow, lastNonEmpty.Row);
                }
                catch
                {
                    // ignore
                }
                finally
                {
                    if (colRange != null) ReleaseCom(colRange);
                    if (hcell != null) ReleaseCom(hcell);
                }
            }

            return lastDataRow;
        }

        // =====================================================================
        // Time / Math
        // =====================================================================

        internal static long NowMs() => (Stopwatch.GetTimestamp() * 1000L) / Stopwatch.Frequency;

        internal static T Clamp<T>(T value, T min, T max) where T : IComparable<T>
        {
            if (min.CompareTo(max) > 0) (min, max) = (max, min);
            if (value.CompareTo(min) < 0) return min;
            if (value.CompareTo(max) > 0) return max;
            return value;
        }

        internal static void InterlockedMax(ref long target, long value)
        {
            while (true)
            {
                long cur = Volatile.Read(ref target);
                if (value <= cur) return;
                if (Interlocked.CompareExchange(ref target, value, cur) == cur) return;
            }
        }

        // =====================================================================
        // String / CSV / Hash
        // =====================================================================

        /// <summary>SHA-1 64비트 축약 지문(16 hex)</summary>
        internal static string Fingerprint(object? v)
        {
            var s = Canonicalize(v) ?? string.Empty;
            using var sha1 = SHA1.Create();
            var bytes = sha1.ComputeHash(Encoding.UTF8.GetBytes(s));
            ulong u = ((ulong)bytes[0] << 56) | ((ulong)bytes[1] << 48) | ((ulong)bytes[2] << 40) | ((ulong)bytes[3] << 32)
                    | ((ulong)bytes[4] << 24) | ((ulong)bytes[5] << 16) | ((ulong)bytes[6] << 8) | bytes[7];
            return u.ToString("x16");
        }

        /// <summary>Excel Column Index -> "A..Z, AA.."</summary>
        internal static string ColumnIndexToLetter(int col)
        {
            if (col <= 0) return "A";
            string s = string.Empty;
            while (col > 0)
            {
                int m = (col - 1) % 26;
                s = (char)('A' + m) + s;
                col = (col - 1) / 26;
            }
            return s;
        }

        internal static string CsvEscape(string? s)
        {
            s ??= "";
            bool needQuote = s.Contains(',') || s.Contains('"') || s.Contains('\n') || s.Contains('\r');
            return needQuote ? "\"" + s.Replace("\"", "\"\"") + "\"" : s;
        }

        internal static string? ValueToString(object? v)
        {
            if (v == null || v is DBNull) return null;

            switch (v)
            {
                case string s:
                    return s; // (원본 그대로; 필요시 여기서 Normalize(FormC) 추가 가능)

                case bool b:
                    return b ? "true" : "false";

                case DateTimeOffset dto:
                    // ISO 8601 with offset (서버 텍스트 컬럼과 일관)
                    return dto.ToString("yyyy-MM-ddTHH:mm:ss.fffK", CultureInfo.InvariantCulture);

                case DateTime dt:
                    // Kind 보존해 ISO 문자열
                    return dt.ToString("yyyy-MM-ddTHH:mm:ss.fffK", CultureInfo.InvariantCulture);

                case double or float or decimal or long or int or short or byte or sbyte or uint or ulong:
                    return Convert.ToString(v, CultureInfo.InvariantCulture);

                default:
                    return Convert.ToString(v, CultureInfo.InvariantCulture);
            }
        }

        internal static string? Canonicalize(object? v)
        {
            if (v == null || v is DBNull) return null;

            if (v is DateTimeOffset dto)
                return dto.ToString("yyyy-MM-ddTHH:mm:ss.fffK", CultureInfo.InvariantCulture);

            if (v is DateTime dt)
                return dt.ToString("yyyy-MM-ddTHH:mm:ss.fffK", CultureInfo.InvariantCulture);

            return ValueToString(v);
        }

        internal static bool EqualKey(object? a, object? b)
        {
            if (a is null && b is null) return true;
            if (a is null || b is null) return false;

            var sa = (Convert.ToString(a, CultureInfo.InvariantCulture) ?? "").Trim().Normalize(NormalizationForm.FormC);
            var sb = (Convert.ToString(b, CultureInfo.InvariantCulture) ?? "").Trim().Normalize(NormalizationForm.FormC);
            return string.Equals(sa, sb, StringComparison.Ordinal);
        }


        internal static bool IsNullish(object? v)
        {
            if (v is null || v is DBNull) return true;
            if (v is string s) return string.IsNullOrWhiteSpace(s);
            return false;
        }

        // =====================================================================
        // Conversions
        // =====================================================================

        internal static bool TryToInt64(object v, out long value)
        {
            try
            {
                switch (v)
                {
                    case sbyte sb: value = sb; return true;
                    case byte b: value = b; return true;
                    case short s: value = s; return true;
                    case ushort us: value = us; return true;
                    case int i: value = i; return true;
                    case uint ui: value = ui; return true;
                    case long l: value = l; return true;
                    case ulong ul: if (ul <= long.MaxValue) { value = (long)ul; return true; } break;
                    case float f: value = (long)f; return true;
                    case double d: if (Math.Abs(d % 1.0) < 1e-9) { value = (long)d; return true; } break;
                    case decimal m: if (m == decimal.Truncate(m)) { value = (long)m; return true; } break;
                    case string str:
                        if (long.TryParse(str.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out var li))
                        { value = li; return true; }
                        break;
                }
            }
            catch { }
            value = 0; return false;
        }

        internal static bool TryToDouble(object v, out double value)
        {
            try
            {
                switch (v)
                {
                    case sbyte sb: value = sb; return true;
                    case byte b: value = b; return true;
                    case short s: value = s; return true;
                    case ushort us: value = us; return true;
                    case int i: value = i; return true;
                    case uint ui: value = ui; return true;
                    case long l: value = l; return true;
                    case ulong ul: value = ul; return true;
                    case float f: value = f; return true;
                    case double d: value = d; return true;
                    case decimal m: value = (double)m; return true;
                    case string str:
                        if (double.TryParse(str.Trim(), NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out var dd))
                        { value = dd; return true; }
                        break;
                }
            }
            catch { }
            value = 0; return false;
        }

        internal static bool TryToBool(object v, out bool value)
        {
            try
            {
                switch (v)
                {
                    case bool b: value = b; return true;
                    case sbyte sb: value = sb != 0; return true;
                    case byte by: value = by != 0; return true;
                    case short s: value = s != 0; return true;
                    case ushort us: value = us != 0; return true;
                    case int i: value = i != 0; return true;
                    case uint ui: value = ui != 0; return true;
                    case long l: value = l != 0; return true;
                    case ulong ul: value = ul != 0; return true;
                    case string str:
                        var t = str.Trim().ToLowerInvariant();
                        if (t is "1" or "true" or "t" or "y" or "yes") { value = true; return true; }
                        if (t is "0" or "false" or "f" or "n" or "no") { value = false; return true; }
                        break;
                }
            }
            catch { }
            value = false; return false;
        }

        internal static bool TryToDate(object v, out DateTime value)
        {
            try
            {
                switch (v)
                {
                    case DateTime dt:
                        value = dt; return true;

                    case DateTimeOffset dto:
                        value = dto.LocalDateTime; return true;

                    case double oa:
                        value = DateTime.FromOADate(oa); return true;

                    case string s:
                        var t = s.Trim();

                        // ISO 8601을 먼저 시도 (오탐 최소화)
                        if (DateTimeOffset.TryParse(t, CultureInfo.InvariantCulture,
                                DateTimeStyles.AssumeLocal | DateTimeStyles.AllowWhiteSpaces, out var dto2))
                        { value = dto2.LocalDateTime; return true; }

                        if (DateTime.TryParse(t, CultureInfo.InvariantCulture,
                                DateTimeStyles.AssumeLocal | DateTimeStyles.AllowWhiteSpaces, out var d))
                        { value = d; return true; }
                        break;
                }
            }
            catch { }
            value = default; return false;
        }


        /// <summary>문자열로 변환하며 NFC 정규화.</summary>
        internal static string NormalizeToString(object v)
        {
            var s = v is string ss ? ss : (Convert.ToString(v, CultureInfo.InvariantCulture) ?? string.Empty);
            return s.Normalize(NormalizationForm.FormC);
        }

        // =====================================================================
        // Excel helpers
        // =====================================================================

        /// <summary>Excel 셀의 값/서식 조합으로 DateTime 가능성 판정</summary>
        internal static bool IsExcelDateTimeLikely(Excel.Range c)
        {
            try
            {
                if (c == null) return false;
                var v = c.Value2;

                if (v is double d)
                {
                    // DateTime.OADate 허용범위
                    if (d >= -657434 && d <= 2958465) return true;
                }

                string? nf = null, nfl = null;
                try { nf = Convert.ToString(c.NumberFormat, CultureInfo.InvariantCulture); } catch { }
                try { nfl = Convert.ToString(c.NumberFormatLocal, CultureInfo.InvariantCulture); } catch { }
                string s = ((nf ?? "") + ";" + (nfl ?? "")).ToLowerInvariant();

                if (s.Contains("yy") || s.Contains("yyyy") || s.Contains("m/") || s.Contains("mm")
                    || s.Contains("dd") || s.Contains("d ") || s.Contains("h:") || s.Contains("hh")
                    || s.Contains("ampm") || s.Contains("오전") || s.Contains("오후"))
                    return true;

                return false;
            }
            catch { return false; }
        }


        /// <summary>
        /// Excel 대량 조작 배치 스코프:
        ///  - ScreenUpdating OFF
        ///  - DisplayAlerts OFF
        ///  - Calculation Manual
        ///  - ✅ EnableEvents는 절대 건드리지 않음
        /// </summary>
        internal sealed class ExcelBatchScope : IDisposable
        {
            // 중첩 안전
            private static int _depth = 0;

            private readonly bool _touched;          // 이번 스코프에서 실제로 토글했는지
            private readonly bool _prevEnableEvents;
            private readonly bool _prevScreenUpdating;
            private readonly Excel.XlCalculation _prevCalc;

            public ExcelBatchScope(bool disableEvents = true, bool disableScreenUpdating = true, bool manualCalc = true)
            {
                _touched = (_depth == 0); // 최외곽 스코프에서만 실제 토글
                _depth++;

                if (_touched)
                {
                    // 기존 상태 백업
                    try { _prevEnableEvents = XqlAddIn.App!.EnableEvents; } catch { _prevEnableEvents = true; }
                    try { _prevScreenUpdating = XqlAddIn.App!.ScreenUpdating; } catch { _prevScreenUpdating = true; }
                    try { _prevCalc = XqlAddIn.App!.Calculation; } catch { _prevCalc = Excel.XlCalculation.xlCalculationAutomatic; }

                    // 억제
                    try { if (disableEvents) XqlAddIn.App!.EnableEvents = false; } catch { }
                    try { if (disableScreenUpdating) XqlAddIn.App!.ScreenUpdating = false; } catch { }
                    try { if (manualCalc) XqlAddIn.App!.Calculation = Excel.XlCalculation.xlCalculationManual; } catch { }
                }
                else
                {
                    // 필수 필드 초기화
                    _prevEnableEvents = true;
                    _prevScreenUpdating = true;
                    _prevCalc = Excel.XlCalculation.xlCalculationAutomatic;
                }
            }

            public void Dispose()
            {
                // 최종 스코프에서만 복구
                if (_depth > 0) _depth--;
                if (!_touched) return;

                try { XqlAddIn.App!.EnableEvents = _prevEnableEvents; } catch { try { XqlAddIn.App!.EnableEvents = true; } catch { } }
                try { XqlAddIn.App!.ScreenUpdating = _prevScreenUpdating; } catch { try { XqlAddIn.App!.ScreenUpdating = true; } catch { } }
                try { XqlAddIn.App!.Calculation = _prevCalc; } catch { try { XqlAddIn.App!.Calculation = Excel.XlCalculation.xlCalculationAutomatic; } catch { } }
            }
        }
        // =====================================================================
        // COM utils
        // =====================================================================

        internal static void ReleaseCom(params object?[] objs)
        {
            foreach (var o in objs)
            {
                try
                {
                    if (o == null) continue;
                    if (!Marshal.IsComObject(o)) continue;

                    try { Marshal.ReleaseComObject(o); }
                    catch (InvalidComObjectException) { }
                }
                catch (COMException) { }
                catch { }
            }
        }

        /// <summary>
        /// COM 객체를 스코프 기반으로 안전하게 관리하기 위한 래퍼.
        /// - Dispose 시 ReleaseComObject 1회만 호출 (FinalRelease 금지)
        /// - Detach()로 소유권 이전 가능
        /// - await 경계 넘기지 말 것
        /// </summary>
        public sealed class SmartCom<T> : IDisposable where T : class
        {
            private T? _obj;
            private bool _disposed;

            public SmartCom(T? obj) { _obj = obj; }

            public T? Value => _disposed ? null : _obj;

            public static implicit operator T?(SmartCom<T> w) => w?._obj;

            public T? Detach()
            {
                var o = Interlocked.Exchange(ref _obj, null);
                return o;
            }

            public void Use(Action<T> action)
            {
                if (_disposed) throw new ObjectDisposedException(nameof(SmartCom<T>));
                var o = _obj;
                if (o == null) { Dispose(); return; }
                try { action(o); }
                finally { Dispose(); }
            }

            public R? Map<R>(Func<T, R?> func)
            {
                if (_disposed) throw new ObjectDisposedException(nameof(SmartCom<T>));
                var o = _obj;
                if (o == null) { Dispose(); return default; }
                try { return func(o); }
                finally { Dispose(); }
            }

            public void Dispose()
            {
                if (_disposed) return;
                _disposed = true;

                var o = Interlocked.Exchange(ref _obj, null);
                if (o == null) return;

                try
                {
                    if (Marshal.IsComObject(o))
                        Marshal.ReleaseComObject(o);
                }
                catch (InvalidComObjectException) { }
                catch (COMException) { }
                catch { }
            }

            public static SmartCom<T> Wrap(T? obj) => new(obj);
            public static SmartCom<T> Wrap(object? obj) => new(obj as T);
            public static SmartCom<T> Acquire(Func<T?> acquire) => new(acquire());
        }

        /// <summary>
        /// 여러 COM 객체를 한 스코프에서 관리 (역순 해제)
        /// </summary>
        public sealed class SmartComBatch : IDisposable
        {
            private readonly List<object?> _objs = new(32);
            private bool _disposed;

            public SmartCom<T> Get<T>(Func<T?> acquire) where T : class
            {
                var o = acquire();
                if (o != null) _objs.Add(o);
                return SmartCom<T>.Wrap(o);
            }

            public void Add(object? o)
            {
                if (o != null) _objs.Add(o);
            }

            public bool Detach(object? o)
            {
                if (o == null) return false;
                return _objs.Remove(o);
            }

            public void Dispose()
            {
                if (_disposed) return;
                _disposed = true;

                for (int i = _objs.Count - 1; i >= 0; --i)
                {
                    var o = _objs[i];
                    try
                    {
                        if (o != null && Marshal.IsComObject(o))
                            Marshal.ReleaseComObject(o);
                    }
                    catch (InvalidComObjectException) { }
                    catch (COMException) { }
                    catch { }
                }
                _objs.Clear();
            }
        }

        // =====================================================================
        // File / Zip
        // =====================================================================

        internal static string CreateTempDir(string prefix)
        {
            var root = Path.Combine(Path.GetTempPath(), prefix + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(root);
            return root;
        }

        internal static void TryDeleteDir(string dir)
        {
            try
            {
                if (Directory.Exists(dir))
                    Directory.Delete(dir, true);
            }
            catch { }
        }

        internal static void SafeZipDirectory(string dir, string outZip)
        {
            try
            {
                if (File.Exists(outZip))
                    File.Delete(outZip);

                ZipFile.CreateFromDirectory(dir, outZip, CompressionLevel.Fastest, includeBaseDirectory: false);
            }
            catch { }
        }

        /// <summary>
        /// FullName 일치 워크북을 우선 찾고, 없으면 ActiveWorkbook을 반환.
        /// 실패 시 null. SmartCom으로 감싸지지 않은 RCW를 반환하니 호출측에서 SmartCom으로 감싸서 쓰세요.
        /// </summary>
        internal static Excel.Workbook? FindWorkbookByFullNameOrActive(string? fullName)
        {
            Excel.Workbook? wbHit = null;
            try
            {
                using var booksW = SmartCom<Excel.Workbooks>.Wrap(XqlAddIn.App!.Workbooks);
                int count = booksW.Value?.Count ?? 0;

                // FullName으로 스캔
                if (!string.IsNullOrWhiteSpace(fullName) && count > 0)
                {
                    for (int i = 1; i <= count; i++)
                    {
                        Excel.Workbook? cur = null;
                        try
                        {
                            cur = booksW.Value![i];
                            if (string.Equals(cur.FullName, fullName, StringComparison.OrdinalIgnoreCase))
                            {
                                wbHit = cur; cur = null; break;
                            }
                        }
                        finally { /* cur는 RCW라 해제는 SmartCom가 아님 → GC 위임 */ }
                    }
                }

                // 못 찾았으면 ActiveWorkbook
                wbHit ??= XqlAddIn.App!.ActiveWorkbook;
            }
            catch { /* ignore */ }
            return wbHit;
        }

        /// <summary>
        /// 워크북을 찾아 함수 f를 실행(예: 상태 K/V 읽기·쓰기). 실패 시 0 반환.
        /// 내부에서 Excel 스레드 마샬링은 하지 않습니다(필요하면 바깥에서 OnExcelThreadAsync로 감싸세요).
        /// </summary>
        internal static int WithWorkbook(string? fullName, Func<Excel.Workbook, int> f)
        {
            Excel.Workbook? wb = null;
            try
            {
                wb = FindWorkbookByFullNameOrActive(fullName);
                if (wb == null) return 0;
                return f(wb);
            }
            catch { return 0; }
        }

        // header: 헤더 1행 Range, firstDataRow = header.Row + 1, headerColCount = header.Columns.Count
        internal static int TryGetLastDataRow(Excel.Worksheet ws, Excel.Range header, int firstDataRow, int headerColCount)
        {
            if (ws == null || header == null) return firstDataRow;
            int last = firstDataRow - 1;

            try
            {
                var lo = XqlSheet.FindListObjectContaining(ws, header);
                var body = lo?.DataBodyRange;
                if (body != null && body.Rows.Count > 0)
                    return body.Row + body.Rows.Count - 1;
            }
            catch { /* ignore */ }

            for (int c = 0; c < Math.Max(1, headerColCount); c++)
            {
                try
                {
                    int absCol = header.Column + c;
                    using var lastCell = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)ws.Cells[ws.Rows.Count, absCol]);
                    using var hit = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)lastCell.Value!.End[Excel.XlDirection.xlUp]);
                    if (hit?.Value != null)
                    {
                        int candidate = hit.Value.Row;
                        if (candidate >= firstDataRow && candidate > last) last = candidate;
                    }
                }
                catch { /* per-col ignore */ }
            }

            if (last < firstDataRow)
            {
                try
                {
                    using var used = SmartCom<Excel.Range>.Wrap(ws.UsedRange);
                    try { _ = used?.Value?.Address[true, true, Excel.XlReferenceStyle.xlA1, false]; } catch { }
                    int usedLast = (used?.Value?.Row ?? 1) + (used?.Value?.Rows.Count ?? 1) - 1;
                    last = Math.Max(last, usedLast);
                }
                catch { }
            }
            return Math.Max(last, firstDataRow);
        }


        internal static Excel.Range? Intersect(Excel.Range a, Excel.Range b)
        {
            try { return XqlAddIn.App!.Intersect(a, b) as Excel.Range; } catch { return null; }
        }

        internal static Excel.Range? Intersect(Excel.Worksheet ws, Excel.Range a, Excel.Range b)
        {
            try { return ws.Application.Intersect(a, b); } catch { return null; }
        }

        // =====================================================================
        // Collections
        // =====================================================================

        internal static IEnumerable<List<T>> Chunk<T>(IReadOnlyList<T> list, int size)
        {
            if (size <= 0) size = 1000;
            for (int i = 0; i < list.Count; i += size)
                yield return list.Skip(i).Take(Math.Min(size, list.Count - i)).ToList();
        }

        // =====================================================================
        // Mso Image Helper (with simple cache)
        // =====================================================================

        public static class MsoImageHelper
        {
            private static readonly ConcurrentDictionary<(string id, int size), stdole.IPictureDisp?> _cache =
                new();

            /// <summary>Office 버전/PIA 차이를 피하기 위해 리플렉션으로 GetImageMso 호출.</summary>
            public static stdole.IPictureDisp? Get(string idMso, int size = 32)
            {
                if (string.IsNullOrWhiteSpace(idMso)) return null;
                var key = (idMso, size);
                if (_cache.TryGetValue(key, out var cached)) return cached;

                try
                {
                    var appType = ExcelDnaUtil.Application.GetType();

                    // Application.CommandBars
                    object commandBars = appType.InvokeMember(
                        "CommandBars",
                        BindingFlags.GetProperty,
                        binder: null, target: ExcelDnaUtil.Application, args: null);

                    // CommandBars.GetImageMso(string idMso, int width, int height) : IPictureDisp
                    object? ret = commandBars.GetType().InvokeMember(
                        "GetImageMso",
                        BindingFlags.InvokeMethod,
                        binder: null, target: commandBars,
                        args: new object[] { idMso, size, size });

                    var pic = ret as stdole.IPictureDisp;
                    _cache[key] = pic;
                    return pic;
                }
                catch
                {
                    _cache[key] = null;
                    return null;
                }
            }
        }
    }
}
