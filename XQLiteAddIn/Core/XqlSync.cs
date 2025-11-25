// XqlSync.cs  (통합 펜딩큐 + .xql_state 영속화 + 스냅샷 안정화 + 자동부트스트랩 + per-table 버전 영속)
// - PendingField/PendingOp 통합: PendingKind { SetCell, RenameTable, DropTable } 단일 큐
// - 모든 펜딩(.SetCell/.RenameTable/.DropTable)을 .xql_state에 JSON으로 저장/복구  ← "p"(project) 포함
// - FlushAllPendingsNowAsync(processTableOpsFirst)로 우선순위 제어(테이블 연산 우선 가능)
// - 셀변경은 마지막-값-우선(last-write-wins)로 dedupe, 성공시에만 LRU 갱신
// - 스냅샷 적용시 헤더명→열 인덱스 매핑으로 정확 기입, PK(id) 클라이언트 편집 무시
// - Pull/구독 이벤트의 자동 Pull도 PullSince(…)=부트스트랩 경로 공유
// - 새 시트 자동 헤더 설치 금지(서버 스키마 없고 allowCreate=false면 UI 미변경)
// - per-table MaxRowVersion을 .xql_state에 JSON으로 저장/복구(재시작 후 유지)
// - 🔥 버전 게이팅: per-table max_row_version이 증가하지 않으면 UI에 일절 접근하지 않음
using Newtonsoft.Json.Linq;
using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Excel = Microsoft.Office.Interop.Excel;
using static XQLite.AddIn.XqlCommon;
using System.Diagnostics;

namespace XQLite.AddIn
{
    internal sealed class XqlSync : IDisposable
    {
        // ========= Public (필드/속성/이벤트/생명주기/API) =========

        public bool HasPendingEdits => !_pendingQueue.IsEmpty;
        public int PendingCount => _pendingQueue.Count;

        public bool IsPulling => Volatile.Read(ref _pulling) == 1;

        /// <summary>Pull 시작/종료 알림(true=start, false=end)</summary>
        public event Action<bool>? PullStateChanged;

        public long MaxRowVersion => Interlocked.Read(ref _maxRowVersionGlobal);

        private long _lastGapPullSince = 0;

        private readonly Dictionary<string, string?> _lastCommittedCellValue = new(StringComparer.Ordinal);

        private const int PENDING_JSON_MAX_BYTES = 2 * 1024 * 1024;

        // Stop/Dispose 이후에는 모든 타이머/구독 콜백이 바로 빠져나가도록 하는 게이트
        private bool IsActive => _started && !_disposed && !_cts.IsCancellationRequested;

        // 생성자
        public XqlSync(IXqlBackend backend, XqlSheet sheet, int pushIntervalMs = 2000, int pullIntervalMs = 10000)
        {
            _sheet = sheet ?? throw new ArgumentNullException(nameof(sheet));
            _backend = backend ?? throw new ArgumentNullException(nameof(backend));

            _pushIntervalMs = Math.Max(250, pushIntervalMs);
            _pullIntervalMs = Math.Max(1000, pullIntervalMs);

            _pushTimer = new Timer(OnPushTimer, null, Timeout.Infinite, Timeout.Infinite);
            _pullTimer = new Timer(OnPullTimer, null, Timeout.Infinite, Timeout.Infinite);
        }

        /// <summary>
        /// Sync 성공 시 호출되어 주기적 Push/Pull 타이머를 가동함.
        /// </summary>
        public void Start()
        {
            if (_disposed || _started) return;
            lock (_gate)
            {
                if (_started) return;
                _started = true;

                _cts = new CancellationTokenSource();

                _pushTimer?.Change(_pushIntervalMs, _pushIntervalMs);
                _pullTimer?.Change(_pullIntervalMs, _pullIntervalMs);

                // 서버 구독 시작 (실시간 이벤트 수신 대기)
                _backend.StartSubscription(OnServerEvent, MaxRowVersion);
            }
        }

        public void Stop()
        {
            if (!_started) return;
            lock (_gate)
            {
                _started = false;
                try { _cts.Cancel(); } catch { }

                // 타이머 정지
                try { _pushTimer?.Change(Timeout.Infinite, Timeout.Infinite); } catch { }
                try { _pullTimer?.Change(Timeout.Infinite, Timeout.Infinite); } catch { }

                try { _backend.StopSubscription(); } catch { }
            }
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            try { Stop(); } catch { }
            try { _pushTimer?.Dispose(); } catch { }
            try { _pullTimer?.Dispose(); } catch { }
            try { _cts.Dispose(); } catch { }
        }

        // ========= 통합 펜딩 API =========

        public enum PendingKind { SetCell, RenameTable, DropTable }

        private sealed class PendingItem
        {
            public PendingKind Kind;
            // 공통
            public string Table = "";
            public string? Project;  // project-aware(영속만, 호출은 헤더 기반)
            public DateTime Utc = DateTime.UtcNow;
            public int Retry; // 실패 재큐 횟수(진단용)
            // SetCell
            public string? RowKey;
            public string? Column;
            public object? Value;
            // RenameTable
            public string? NewTable;
            // (옵션) 신규행 클라이언트 키(행 삽입 시 내부에서만 사용)
            public string? ClientRowKey;
            public override string ToString()
            {
                var pj = string.IsNullOrWhiteSpace(Project) ? "" : $"@{Project}:";
                return Kind switch
                {
                    PendingKind.SetCell => $"{pj}set:{Table}[{RowKey}].{Column}={Canonicalize(Value)}",
                    PendingKind.RenameTable => $"{pj}rename:{Table}->{NewTable}",
                    PendingKind.DropTable => $"{pj}drop:{Table}",
                    _ => "pending"
                };
            }
        }

        // ----- 테이블 별칭(리네임 성공 이후 old→new 맵) -----
        private readonly ConcurrentDictionary<string, string> _tableAlias = new(StringComparer.Ordinal);

        private string ApplyAlias(string table)
        {
            if (string.IsNullOrWhiteSpace(table)) return table;
            string cur = table;
            int guard = 0;
            while (_tableAlias.TryGetValue(cur, out var next) &&
                   !string.IsNullOrWhiteSpace(next) &&
                   !string.Equals(next, cur, StringComparison.Ordinal))
            {
                cur = next;
                if (++guard > 8) break; // 사이클 가드
            }
            return cur;
        }

        private PendingItem Aliasify(PendingItem p)
        {
            if (p == null) return p!;
            p.Table = ApplyAlias(p.Table);
            if (p.Kind == PendingKind.RenameTable && !string.IsNullOrWhiteSpace(p.NewTable))
                p.NewTable = ApplyAlias(p.NewTable!); // 연쇄 리네임 정규화
            return p;
        }

        /// <summary>사용자 편집 enqueue(동일 값 연속 전송 방지). id는 클라이언트 편집 무시.</summary>
        public void EnqueueIfChanged(string table, string rowKey, string column, object? value)
        {
            table = ApplyAlias(table);
            if (string.IsNullOrWhiteSpace(table) || table.StartsWith(".", StringComparison.Ordinal)) return;
            if (!string.IsNullOrEmpty(column) && column.Equals("id", StringComparison.OrdinalIgnoreCase)) return;

            var k = CompoundKey(table, rowKey, column);
            var norm = XqlCommon.Canonicalize(value);
            if (IsSameAsLast(k, norm)) return;

            // 마지막 값 기준 dedupe: 최신값으로 덮어쓰기
            _lastPendingSetCell.AddOrUpdate(k, norm, (_, __) => norm);

            var item = new PendingItem
            {
                Kind = PendingKind.SetCell,
                Table = table,
                RowKey = rowKey,
                Column = column,
                Value = value,
                Utc = DateTime.UtcNow
            };
            _pendingQueue.Enqueue(item);
            PersistPendings(); // 즉시 영속
        }

        // ----- 프로젝트 인지형 오버로드(영속용; 호출은 헤더기반) -----
        public void EnqueuePendingRename(string project, string oldTable, string newTable)
        {
            oldTable = ApplyAlias(oldTable);
            newTable = ApplyAlias(newTable);
            if (string.IsNullOrWhiteSpace(oldTable) || string.IsNullOrWhiteSpace(newTable)) return;
            if (string.Equals(oldTable, newTable, StringComparison.Ordinal)) return;

            _pendingQueue.Enqueue(new PendingItem
            {
                Kind = PendingKind.RenameTable,
                Table = oldTable,
                NewTable = newTable,
                Project = string.IsNullOrWhiteSpace(project) ? (_state.Project ?? XqlConfig.Project ?? "default") : project.Trim(),
                Utc = DateTime.UtcNow
            });
            PersistPendings();
        }

        public void EnqueuePendingDrop(string project, string table)
        {
            table = ApplyAlias(table);
            if (string.IsNullOrWhiteSpace(table)) return;

            _pendingQueue.Enqueue(new PendingItem
            {
                Kind = PendingKind.DropTable,
                Table = table,
                Project = string.IsNullOrWhiteSpace(project) ? (_state.Project ?? XqlConfig.Project ?? "default") : project.Trim(),
                Utc = DateTime.UtcNow
            });
            PersistPendings();
        }

        /// <summary>모든 펜딩을 즉시 처리. 테이블 연산(Rename/Drop)을 우선 처리할지 선택.</summary>
        public async Task FlushAllPendingsNowAsync(bool processTableOpsFirst = true)
        {
            if (_disposed) return;
            if (!_pushSem.Wait(0)) return;
            try { await FlushPendingsCore(processTableOpsFirst).ConfigureAwait(false); }
            finally { _pushSem.Release(); }
        }

        /// <summary>이전 API 호환용 (SetCell 전용 플러시). 내부적으로 통합 플러시를 호출.</summary>
        public void FlushUpsertsNow() => _ = FlushAllPendingsNowAsync(processTableOpsFirst: false);

        // ========= Pull (기존 로직 유지) =========

        /// <summary>Pull(증분/부트스트랩 공유 경로). 새 시트면 헤더/데이터 손대지 않음.</summary>
        public async Task PullSince(long? sinceOverride = null)
        {
            if (!IsActive) return;
            if (XqlCommon.NowMs() < _pullBackoffUntilMs) return;
            if (Interlocked.Exchange(ref _pulling, 1) == 1) return;

            PullStateChanged?.Invoke(true);
            if (!await _pullSem.WaitAsync(0).ConfigureAwait(false))
            {
                Interlocked.Exchange(ref _pulling, 0);
                PullStateChanged?.Invoke(false);
                return;
            }

            Stopwatch st = new Stopwatch();
            try
            {
                st.Start();
                var since = sinceOverride ?? (_forceFullPull ? 0 : MaxRowVersion);

                // ① 증분
                if (since > 0)
                {
                    PullResult? pr = null;
                    try { pr = await _backend.PullRows(since, _cts.Token).ConfigureAwait(false); }
                    catch (OperationCanceledException) { return; }

                    if (!HasAnyTableAdvanced(pr?.MaxByTable) && (pr?.Patches?.Count ?? 0) == 0)
                    {
                        // (부트스트랩 보조)
                        try
                        {
                            var ui2 = await OnExcelThreadAsync(() =>
                            {
                                using var wsW2 = SmartCom<Excel.Worksheet>.Wrap(XqlAddIn.App!.ActiveSheet);
                                if (wsW2?.Value == null)
                                    return (needs: false, sheetName: "", table: "", key: "");

                                var sm2 = _sheet.GetOrCreateSheet(wsW2.Value.Name);
                                var table2 = string.IsNullOrWhiteSpace(sm2.TableName) ? wsW2.Value.Name : sm2.TableName!;
                                table2 = ApplyAlias(table2);
                                var key2 = string.IsNullOrWhiteSpace(sm2.KeyColumn) ? "id" : sm2.KeyColumn!;
                                bool needs2 = XqlSheet.NeedsBootstrap(wsW2.Value);
                                return (needs: needs2, sheetName: wsW2.Value.Name, table: table2, key: key2);
                            }).ConfigureAwait(false);

                            if (ui2.needs)
                            {
                                var hdrInfo2 = await EnsureHeaderFromServerAsync(ui2.sheetName, ui2.table, ui2.key, allowCreate: false)
                                                            .ConfigureAwait(false);
                                if (hdrInfo2 != null)
                                {
                                    var (header2, serverTable2) = hdrInfo2.Value;
                                    var snap2 = await _backend.FetchRowsSnapshot(serverTable2, _cts.Token).ConfigureAwait(false);
                                    await ApplySnapshotToSheetAsync(ui2.sheetName, serverTable2, header2, snap2).ConfigureAwait(false);
                                }
                            }
                        }
                        catch { }

                        UpdateVersions(ref _maxRowVersionGlobal, _maxRowVersionByTable, pr?.MaxRowVersion, pr?.MaxByTable, ApplyAlias);
                        _pullErr = 0; _pullBackoffUntilMs = 0;
                        _state.LastMaxRowVersion = MaxRowVersion; PersistState();
                        return;
                    }

                    var filtered = FilterPatchesByTableVersion(pr?.Patches, pr?.MaxByTable, _maxRowVersionByTable, ApplyAlias);
                    if (filtered is { Count: > 0 })
                    {
                        XqlSheetView.ApplyPlanAndPatches(null, filtered);
                    }

                    UpdateVersions(ref _maxRowVersionGlobal, _maxRowVersionByTable, pr?.MaxRowVersion, pr?.MaxByTable, ApplyAlias);
                    _pullErr = 0; _pullBackoffUntilMs = 0;
                    _state.LastMaxRowVersion = MaxRowVersion; PersistState();
                    return;
                }

                // ② 부트스트랩(full pull)
                var ui = await OnExcelThreadAsync(() =>
                {
                    using var wsW = SmartCom<Excel.Worksheet>.Wrap(XqlAddIn.App!.ActiveSheet);
                    if (wsW?.Value == null) return (needs: false, sheetName: "", table: "", key: "", managed: false);

                    var sm = _sheet.GetOrCreateSheet(wsW.Value.Name);
                    var table = string.IsNullOrWhiteSpace(sm.TableName) ? wsW.Value.Name : sm.TableName!;
                    table = ApplyAlias(table);
                    var key = string.IsNullOrWhiteSpace(sm.KeyColumn) ? "id" : sm.KeyColumn!;
                    bool needs = XqlSheet.NeedsBootstrap(wsW.Value);

                    bool managed = XqlSheet.TryGetHeaderMarker(wsW.Value, out var hdr, out var names0);
                    if (!managed)
                    {
                        managed = hdr != null && (names0?.Count ?? 0) > 0 && !XqlSheet.IsFallbackLetterHeader(hdr);
                    }

                    return (needs: needs, sheetName: wsW.Value.Name, table, key, managed);
                }).ConfigureAwait(false);

                var hdrInfo = await EnsureHeaderFromServerAsync(ui.sheetName, ui.table, ui.key, allowCreate: false)
                                      .ConfigureAwait(false);
                if (hdrInfo != null)
                {
                    var (header, serverTable) = hdrInfo.Value;
                    var snap = await _backend.FetchRowsSnapshot(serverTable, _cts.Token).ConfigureAwait(false);
                    await ApplySnapshotToSheetAsync(ui.sheetName, serverTable, header, snap).ConfigureAwait(false);

                    try
                    {
                        var pr0 = await _backend.PullRows(0, _cts.Token).ConfigureAwait(false);

                        // 부트스트랩 후에도 패치 적용
                        var filtered0 = FilterPatchesByTableVersion(pr0?.Patches, pr0?.MaxByTable, _maxRowVersionByTable, ApplyAlias);
                        if (filtered0 is { Count: > 0 })
                        {
                            XqlSheetView.ApplyPlanAndPatches(null, filtered0);
                        }

                        if (pr0?.MaxRowVersion > 0) InterlockedMax(ref _maxRowVersionGlobal, pr0.MaxRowVersion);
                        if (pr0?.MaxByTable is { Count: > 0 })
                        {
                            foreach (var kv in pr0.MaxByTable)
                                _maxRowVersionByTable.AddOrUpdate(kv.Key, kv.Value, (_, oldv) => Math.Max(oldv, kv.Value));
                            var maxAmongTables = _maxRowVersionByTable.Count > 0 ? _maxRowVersionByTable.Values.Max() : 0;
                            if (maxAmongTables > 0) InterlockedMax(ref _maxRowVersionGlobal, maxAmongTables);
                        }
                        _state.LastMaxRowVersion = MaxRowVersion; PersistState();
                    }
                    catch { }

                    XqlSheetView.InvalidateHeaderCache(ui.sheetName);
                    _pullErr = 0;
                    _forceFullPull = false;

                    return;
                }
            }
            catch
            {
                _pullErr = Math.Min(_pullErr + 1, 4);
                _pullBackoffUntilMs = XqlCommon.NowMs() + _pullErr * 2000L;
            }
            finally
            {
                _pullSem.Release();
                Interlocked.Exchange(ref _pulling, 0);
                PullStateChanged?.Invoke(false);
                st.Stop();
                Debug.WriteLine($"PullSince => {st.ElapsedMilliseconds}ms");
            }
        }

        // ========= Private =========

        private sealed class PersistentState
        {
            public string LastSessionId { get; set; } = "";
            public string Project { get; set; } = "";
            public string Workbook { get; set; } = "";
            public long LastMaxRowVersion { get; set; } = 0;
            public DateTime LastFullPullUtc { get; set; } = DateTime.MinValue;
            public string? LastSchemaHash { get; set; }
            public DateTime LastMetaUtc { get; set; } = DateTime.MinValue;
        }

        private readonly int _pushIntervalMs;
        private readonly int _pullIntervalMs;

        private readonly IXqlBackend _backend;
        private readonly XqlSheet _sheet;

        // ===== 통합 펜딩 저장소 =====
        private readonly ConcurrentQueue<PendingItem> _pendingQueue = new();
        // SetCell 최적화: key = table\nrowKey\ncolumn → last canonical value
        private readonly ConcurrentDictionary<string, string?> _lastPendingSetCell = new(StringComparer.Ordinal);
        // 전송 중 중복 제어
        private readonly ConcurrentDictionary<string, byte> _inflightKeys = new(StringComparer.Ordinal);

        private readonly SemaphoreSlim _pushSem = new(1, 1);
        private readonly SemaphoreSlim _pullSem = new(1, 1);
        private int _pulling; // 0/1

        private long _pullBackoffUntilMs;
        private int _pullErr;

        private long _maxRowVersionGlobal;
        private readonly ConcurrentDictionary<string, long> _maxRowVersionByTable = new(StringComparer.Ordinal);

        private readonly System.Threading.Timer? _pushTimer = null;
        private readonly System.Threading.Timer? _pullTimer = null;

        private object _gate = new object();
        private volatile bool _started;
        private volatile bool _disposed;

        private const int PENDING_CHUNK = 512;
        private const int PENDING_SLICE_MS = 250;

        private const int LAST_PUSHED_MAX = 100_000;
        private readonly LinkedList<string> _lruKeys = new();
        private readonly Dictionary<string, (string? val, LinkedListNode<string> node)> _lastPushedLru
            = new(StringComparer.Ordinal);

        private const int CONFLICT_MAX = 5000;
        private readonly ConcurrentQueue<Conflict> _conflicts = new();

        private string? _workbookFullName;
        private PersistentState _state = new();
        private volatile bool _forceFullPull = false;

        private CancellationTokenSource _cts = new();

        private const string STATE_KEY_MAX_BY_TABLE = "last_max_row_version_by_table";
        private const string STATE_KEY_PENDING_JSON = "pending_json";
        private const string STATE_KEY_PENDING_SINCE = "pending_since_utc";

        private static string CompoundKey(string table, object rowKey, string column) => $"{table}\n{XqlCommon.ValueToString(rowKey)}\n{column}";
        private static string CompoundKey(PendingItem p) => $"{p.Table}\n{XqlCommon.ValueToString(p.RowKey)}\n{p.Column}";

        private bool IsSameAsLast(string k, string? v)
            => _lastPushedLru.TryGetValue(k, out var ent) && ent.val == v;

        private void RememberPushed(string k, string? v)
        {
            if (_lastPushedLru.TryGetValue(k, out var ent))
            {
                ent.val = v;
                _lruKeys.Remove(ent.node);
                _lruKeys.AddFirst(ent.node);
                _lastPushedLru[k] = (v, ent.node);
                return;
            }
            var node = new LinkedListNode<string>(k);
            _lruKeys.AddFirst(node);
            _lastPushedLru[k] = (v, node);

            if (_lastPushedLru.Count > LAST_PUSHED_MAX)
            {
                var tail = _lruKeys.Last;
                if (tail != null)
                {
                    _lastPushedLru.Remove(tail.Value);
                    _lruKeys.RemoveLast();
                }
            }
        }

        private void SetLastSentValue(string key, string? val) => RememberPushed(key, val);

        public bool TryDequeueConflict(out Conflict c) => _conflicts.TryDequeue(out c);

        public void InitPersistentState(string workbookFullName, string? project = null)
        {
            _workbookFullName = workbookFullName;
            _maxRowVersionByTable.Clear();
            _tableAlias.Clear();

            var wbName = Path.GetFileNameWithoutExtension(workbookFullName) ?? "wb";
            var proj = (project ?? XqlConfig.Project ?? "").Trim();
            if (string.IsNullOrEmpty(proj)) proj = wbName;

            _state = new PersistentState
            {
                Project = proj,
                Workbook = wbName,
                LastMaxRowVersion = 0,
                LastFullPullUtc = DateTime.MinValue
            };

            Dictionary<string, string> loaded;
            try
            {
                Dictionary<string, string> kv = new(StringComparer.Ordinal);
                _ = XqlCommon.WithWorkbook(workbookFullName, wb =>
                {
                    kv = XqlSheet.StateReadAll(wb);
                    return 0;
                });
                loaded = kv;
            }
            catch
            {
                loaded = new Dictionary<string, string>(StringComparer.Ordinal);
            }

            if (loaded.TryGetValue("last_max_row_version", out var s) && long.TryParse(s, out var l))
                _state.LastMaxRowVersion = l;
            if (loaded.TryGetValue("last_schema_hash", out var h)) _state.LastSchemaHash = h;
            if (loaded.TryGetValue("last_full_pull_utc", out var f) && DateTime.TryParse(f, out var dt))
                _state.LastFullPullUtc = dt;

            if (loaded.TryGetValue(STATE_KEY_MAX_BY_TABLE, out var jt) && !string.IsNullOrWhiteSpace(jt))
            {
                try
                {
                    var map = Newtonsoft.Json.JsonConvert
                        .DeserializeObject<Dictionary<string, long>>(jt)
                        ?? new Dictionary<string, long>(StringComparer.Ordinal);

                    foreach (var kv in map)
                        _maxRowVersionByTable[kv.Key] = kv.Value;

                    if (map.Count > 0)
                        Interlocked.Exchange(ref _maxRowVersionGlobal, map.Values.Max());
                }
                catch { }
            }
            else
            {
                Interlocked.Exchange(ref _maxRowVersionGlobal, Math.Max(_maxRowVersionGlobal, _state.LastMaxRowVersion));
            }

            // 통합 펜딩 복구
            if (loaded.TryGetValue(STATE_KEY_PENDING_JSON, out var pj) && !string.IsNullOrWhiteSpace(pj))
            {
                try
                {
                    var arr = JArray.Parse(pj);
                    foreach (var t in arr.OfType<JObject>())
                    {
                        var kindStr = t.Value<string>("k") ?? "SetCell";
                        var kind = Enum.TryParse<PendingKind>(kindStr, out var kk) ? kk : PendingKind.SetCell;
                        var p = new PendingItem
                        {
                            Kind = kind,
                            Table = t.Value<string>("t") ?? "",
                            RowKey = t.Value<string>("r"),
                            Column = t.Value<string>("c"),
                            Value = t.TryGetValue("v", out var vv) ? FromJsonValue(vv) : null,
                            NewTable = t.Value<string>("n"),
                            ClientRowKey = t.Value<string>("cr"),
                            Retry = t.Value<int?>("ry") ?? 0,
                            Utc = t.Value<DateTime?>("u") ?? DateTime.UtcNow,
                            Project = t.Value<string>("p")
                        };
                        if (p.Kind == PendingKind.SetCell && p.RowKey != null && p.Column != null)
                        {
                            var k2 = CompoundKey(p);
                            _lastPendingSetCell[k2] = XqlCommon.Canonicalize(p.Value);
                        }
                        _pendingQueue.Enqueue(Aliasify(p));
                    }
                }
                catch { }
            }

            _forceFullPull = XqlConfig.AlwaysFullPullOnStartup;
            _state.LastSessionId = Guid.NewGuid().ToString("N");
            PersistState();

            Task.Run(async () =>
            {
                try
                {
                    var meta = await _backend.TryFetchServerMeta().ConfigureAwait(false);
                    var hash = meta?["schema_hash"]?.ToString();
                    if (!string.IsNullOrWhiteSpace(hash) &&
                        !string.Equals(hash, _state.LastSchemaHash, StringComparison.Ordinal))
                        _forceFullPull = true;

                    _state.LastSchemaHash = hash;
                    _state.LastMetaUtc = DateTime.UtcNow;
                    PersistState();
                }
                catch { }
            });

            if (_lastPendingSetCell.Count > 200_000)
            {
                _lastPendingSetCell.Clear();
            }
        }

        // ========= 상태 영속화 =========

        private static object? FromJsonValue(JToken token)
        {
            if (token.Type == JTokenType.Null) return null;
            if (token.Type == JTokenType.Integer) return (long)token;
            if (token.Type == JTokenType.Float) return (double)token;
            if (token.Type == JTokenType.Boolean) return (bool)token;
            if (token.Type == JTokenType.Date) return (DateTime)token;
            if (token.Type == JTokenType.String) return (string?)token;
            return token.ToString();
        }

        private JArray SerializePendingsToJson()
        {
            var arr = new JArray();
            foreach (var p in _pendingQueue.ToArray())
            {
                var o = new JObject
                {
                    ["k"] = p.Kind.ToString(),
                    ["t"] = p.Table,
                    ["p"] = p.Project,
                    ["r"] = p.RowKey,
                    ["c"] = p.Column,
                    ["v"] = p.Value == null ? null : JToken.FromObject(p.Value),
                    ["n"] = p.NewTable,
                    ["cr"] = p.ClientRowKey,
                    ["ry"] = p.Retry,
                    ["u"] = p.Utc
                };
                arr.Add(o);
            }
            return arr;
        }

        private void PersistPendings()
        {
            try
            {
                if (_workbookFullName == null) return;

                var arr = SerializePendingsToJson();

                var bytes = System.Text.Encoding.UTF8.GetByteCount(arr.ToString(Newtonsoft.Json.Formatting.None));
                if (bytes > PENDING_JSON_MAX_BYTES)
                {
                    var drop = Math.Max(0, arr.Count / 2);
                    for (int i = 0; i < drop; i++) arr.RemoveAt(0);
                }

                var json = arr.ToString(Newtonsoft.Json.Formatting.None);
                var kv = new Dictionary<string, string>(StringComparer.Ordinal)
                {
                    [STATE_KEY_PENDING_JSON] = json,
                    [STATE_KEY_PENDING_SINCE] = DateTime.UtcNow.ToString("o")
                };

                _ = XqlCommon.OnExcelThreadAsync(() =>
                {
                    _ = XqlCommon.WithWorkbook(_workbookFullName!, wb =>
                    {
                        XqlSheet.StateSetMany(wb, kv);
                        return 0;
                    });
                    return 0;
                });
            }
            catch { }
        }

        private void PersistState()
        {
            try
            {
                if (_workbookFullName == null) return;

                var byTable = new Dictionary<string, long>(_maxRowVersionByTable, StringComparer.Ordinal);
                var byTableJson = Newtonsoft.Json.JsonConvert.SerializeObject(byTable);

                var kv = new Dictionary<string, string>(StringComparer.Ordinal)
                {
                    ["last_session_id"] = _state.LastSessionId ?? "",
                    ["project"] = _state.Project ?? "",
                    ["workbook"] = _state.Workbook ?? "",
                    ["last_max_row_version"] = MaxRowVersion.ToString(CultureInfo.InvariantCulture),
                    ["last_full_pull_utc"] = (_state.LastFullPullUtc == DateTime.MinValue ? "" : _state.LastFullPullUtc.ToString("o")),
                    ["last_schema_hash"] = _state.LastSchemaHash ?? "",
                    ["last_meta_utc"] = (_state.LastMetaUtc == DateTime.MinValue ? "" : _state.LastMetaUtc.ToString("o")),
                    [STATE_KEY_MAX_BY_TABLE] = byTableJson
                };

                _ = XqlCommon.OnExcelThreadAsync(() =>
                {
                    _ = XqlCommon.WithWorkbook(_workbookFullName!, wb =>
                    {
                        XqlSheet.StateSetMany(wb, kv);
                        return 0;
                    });
                    return 0;
                });
            }
            catch { }
        }

        // ========= 플러시 루프 =========

        // Timer 콜백: Push 쪽
        private async void OnPushTimer(object? state)
        {
            if (!IsActive) return;

            try
            {
                if (!_pushSem.Wait(0)) return;

                try
                {
                    await FlushPendingsCore(processTableOpsFirst: true).ConfigureAwait(false);
                }
                catch (Exception ex)
                {
                    PushConflict(Conflict.System("pending.core", ex.Message));
                }
                finally
                {
                    _pushSem.Release();
                }
            }
            catch (Exception ex)
            {
                PushConflict(Conflict.System("flush", ex.Message));
            }
        }

        // Timer 콜백: Pull 쪽
        private async void OnPullTimer(object? state)
        {
            if (!IsActive) return;

            try
            {
                await PullSince(null).ConfigureAwait(false);
            }
            catch (Exception ex)
            {
                PushConflict(Conflict.System("pull", ex.Message));
            }
        }

        private void PushConflict(Conflict c)
        {
            _conflicts.Enqueue(c);
            while (_conflicts.Count > CONFLICT_MAX) _conflicts.TryDequeue(out _);
        }

        private async Task<PullResult?> PullCore(long? sinceOverride = null)
        {
            if (!_started || _disposed) return null;
            try
            {
                await PullSince(sinceOverride).ConfigureAwait(false);
                return null;
            }
            catch (Exception ex)
            {
                PushConflict(Conflict.System("pull", ex.Message));
                return null;
            }
        }

        private async Task<int> FlushPendingsCore(bool processTableOpsFirst)
        {
            try
            {
                if (_pendingQueue.IsEmpty) return 0;

                long deadline = XqlCommon.NowMs() + PENDING_SLICE_MS;

                do
                {
                    var processed = await ProcessPendingOnce(PENDING_CHUNK, processTableOpsFirst).ConfigureAwait(false);
                    if (processed == 0) break;
                }
                while (!_pendingQueue.IsEmpty && XqlCommon.NowMs() < deadline);

                PersistPendings();
                return 1;
            }
            catch (Exception ex)
            {
                PushConflict(Conflict.System("pending.core.outer", ex.Message));
                return 0;
            }
        }

        private async Task<int> ProcessPendingOnce(int maxBatch, bool processTableOpsFirst)
        {
            var pulled = new List<PendingItem>(Math.Min(maxBatch * 2, 4096));
            for (int i = 0; i < maxBatch && _pendingQueue.TryDequeue(out var p); i++)
                pulled.Add(p);
            if (pulled.Count == 0) return 0;

            IEnumerable<PendingItem> ordered = pulled;
            if (processTableOpsFirst)
                ordered = pulled.OrderBy(p => p.Kind == PendingKind.SetCell ? 1 : 0);

            var setRaw = new Dictionary<string, PendingItem>(StringComparer.Ordinal);
            var tableOps = new List<PendingItem>();
            foreach (var p in ordered)
            {
                if (p.Kind == PendingKind.SetCell && p.RowKey != null && p.Column != null)
                {
                    var key0 = CompoundKey(p);
                    setRaw[key0] = p;
                }
                else
                {
                    tableOps.Add(p);
                }
            }

            int totalDone = 0;
            foreach (var op in tableOps)
            {
                op.Table = ApplyAlias(op.Table);
                if (!string.IsNullOrWhiteSpace(op.NewTable))
                    op.NewTable = ApplyAlias(op.NewTable!);

                bool ok = false;
                try
                {
                    if (op.Kind == PendingKind.RenameTable && !string.IsNullOrWhiteSpace(op.NewTable))
                    {
                        var oldTable = op.Table;
                        var newTable = op.NewTable!;

                        _sheet.TryGetSheetNameByTable(op.Table, out var prevSheetName);

                        try
                        {
                            if (_sheet.TryGetSheet(newTable, out var metaNew))
                                metaNew.TableName = newTable;
                            else
                                _sheet.GetOrCreateSheet(newTable).TableName = newTable;

                            XqlSheetView.UnregisterTable(oldTable);
                            XqlSheetView.RegisterTableSheet(newTable, prevSheetName ?? newTable);
                        }
                        catch { }

                        ok = await _backend.TryRenameTable(oldTable, newTable, _cts.Token).ConfigureAwait(false);

                        if (!ok)
                        {
                            XqlLog.Warn($"renameTable failed: {oldTable} -> {newTable}");
                            try
                            {
                                if (_sheet.TryGetSheet(oldTable, out var metaOld))
                                    metaOld.TableName = oldTable;
                                else
                                    _sheet.GetOrCreateSheet(oldTable).TableName = oldTable;

                                XqlSheetView.UnregisterTable(newTable);
                                if (!string.IsNullOrWhiteSpace(prevSheetName))
                                    XqlSheetView.RegisterTableSheet(oldTable, prevSheetName!);
                                else
                                    XqlSheetView.RegisterTableSheet(oldTable, oldTable);
                            }
                            catch { }
                        }
                        else
                        {
                            _tableAlias[oldTable] = newTable;
                            _maxRowVersionByTable.TryRemove(oldTable, out _);
                            PersistState();
                            totalDone++;
                        }
                    }
                    else if (op.Kind == PendingKind.DropTable)
                    {
                        ok = await _backend.TryDropTable(op.Table, _cts.Token).ConfigureAwait(false);
                        if (!ok)
                        {
                            XqlLog.Warn($"dropTable failed: {op.Table}");
                        }
                        else
                        {
                            _maxRowVersionByTable.TryRemove(op.Table, out _);
                            XqlSheetView.UnregisterTable(op.Table);
                            PersistState();
                            totalDone++;
                        }
                    }
                }
                catch (Exception ex)
                {
                    PushConflict(Conflict.System("tableop", ex.Message));
                }

                if (!ok)
                {
                    op.Retry++;
                    _pendingQueue.Enqueue(op);
                }
            }

            var setMap = new Dictionary<string, PendingItem>(StringComparer.Ordinal);
            foreach (var kvPre in setRaw)
            {
                var p0 = kvPre.Value;
                var aliasedTable = ApplyAlias(p0.Table);
                if (!string.Equals(aliasedTable, p0.Table, StringComparison.Ordinal))
                {
                    p0 = new PendingItem
                    {
                        Kind = p0.Kind,
                        Table = aliasedTable,
                        RowKey = p0.RowKey,
                        Column = p0.Column,
                        Value = p0.Value,
                        Project = p0.Project,
                        NewTable = p0.NewTable,
                        ClientRowKey = p0.ClientRowKey,
                        Retry = p0.Retry,
                        Utc = p0.Utc
                    };
                }
                var kFinal = CompoundKey(p0);
                setMap[kFinal] = p0;
            }

            if (setMap.Count > 0)
            {
                var toSend = new List<EditCell>(setMap.Count);
                foreach (var kv in setMap)
                {
                    var p = kv.Value;
                    var key = kv.Key;
                    var norm = XqlCommon.Canonicalize(p.Value);
                    if (_inflightKeys.ContainsKey(key)) continue;
                    if (_lastPushedLru.TryGetValue(key, out var ent) && ent.val == norm) continue;

                    toSend.Add(new EditCell(p.Table, p.RowKey!, p.Column!, p.Value));
                    _inflightKeys.TryAdd(key, 1);
                }

                if (toSend.Count > 0)
                {
                    UpsertResult? resp = null;
                    bool success = false;

                    try
                    {
                        resp = await _backend.UpsertCells(toSend, _cts.Token).ConfigureAwait(false);

                        if (resp?.Errors is { Count: > 0 })
                            foreach (var err in resp.Errors) PushConflict(Conflict.System("upsert", err));
                        if (resp?.Conflicts is { Count: > 0 })
                            foreach (var cf in resp.Conflicts) PushConflict(cf);

                        success = !((resp?.Errors?.Count ?? 0) > 0 || (resp?.Conflicts?.Count ?? 0) > 0);

                        if (resp?.MaxRowVersion > 0)
                            InterlockedMax(ref _maxRowVersionGlobal, resp.MaxRowVersion);
                        if (resp?.MaxByTable is { Count: > 0 })
                        {
                            foreach (var t in resp.MaxByTable)
                                _maxRowVersionByTable.AddOrUpdate(t.Key, t.Value, (_, oldv) => Math.Max(oldv, t.Value));
                            var maxAmong = _maxRowVersionByTable.Count > 0 ? _maxRowVersionByTable.Values.Max() : 0;
                            if (maxAmong > 0) InterlockedMax(ref _maxRowVersionGlobal, maxAmong);
                        }
                    }
                    catch (OperationCanceledException)
                    {
                        foreach (var p in setMap.Values) _pendingQueue.Enqueue(p);
                    }
                    catch (Exception ex)
                    {
                        foreach (var p in setMap.Values) _pendingQueue.Enqueue(p);
                        PushConflict(Conflict.System("upsert.core", ex.Message));
                        success = false;
                    }
                    finally
                    {
                        foreach (var kv2 in setMap)
                            _inflightKeys.TryRemove(kv2.Key, out _);
                    }

                    if (success)
                    {
                        foreach (var kv3 in setMap)
                        {
                            var p = kv3.Value;
                            SetLastSentValue(kv3.Key, XqlCommon.Canonicalize(p.Value));
                            _lastPendingSetCell.TryRemove(kv3.Key, out _);
                            totalDone++;
                        }
                    }
                }
            }

            return totalDone;
        }

        // ====== Snapshot/Bootstrap helpers ==================================

        private async Task<(List<string> Header, string ServerTable)?> EnsureHeaderFromServerAsync(string sheetName, string table, string key, bool allowCreate)
        {
            async Task<(List<string> Header, string ServerTable)?> TryOneAsync(string serverTableName, string forSheetName)
            {
                var cols = await _backend.GetTableColumns(serverTableName, _cts.Token).ConfigureAwait(false);

                if (cols.Count == 0 && !allowCreate)
                    return null;

                if (cols.Count == 0 && allowCreate)
                {
                    await _backend.TryCreateTable(serverTableName, key, _cts.Token).ConfigureAwait(false);
                    cols = await _backend.GetTableColumns(serverTableName, _cts.Token).ConfigureAwait(false);
                    if (cols.Count == 0) return null;
                }

                string pk = cols.FirstOrDefault(c => c.pk)?.name ?? key;
                var ordered = new List<string> { pk };
                ordered.AddRange(cols.Where(c => !c.pk).Select(c => c.name));

                await OnExcelThreadAsync(() =>
                {
                    string targetSheetName = forSheetName;
                    if (_sheet.TryGetSheetNameByTable(serverTableName, out var mappedSheet) && !string.IsNullOrWhiteSpace(mappedSheet))
                        targetSheetName = mappedSheet!;

                    using var wsW = SmartCom<Excel.Worksheet>.Wrap(
                        XqlSheet.FindWorksheet(targetSheetName) ??
                        XqlSheet.FindWorksheetByTable(serverTableName, out _) ??
                        XqlSheet.FindWorksheet(sheetName));

                    if (wsW?.Value == null) return 0;

                    XqlSheet.TryGetHeaderMarker(wsW.Value, out var hdrRange, out var names0);
                    using var hdr = SmartCom<Excel.Range>.Wrap(hdrRange ?? null);
                    if (hdr?.Value == null) return 0;

                    bool same = names0.Count == ordered.Count &&
                                names0.Zip(ordered, (a, b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase)).All(x => x);
                    if (same) return 0;

                    for (int i = 0; i < ordered.Count; i++)
                    {
                        using var c = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)wsW.Value.Cells[hdr.Value.Row, hdr.Value.Column + i]);
                        try { if (c?.Value != null) c.Value!.Value2 = ordered[i]; } catch { }
                    }
                    for (int j = ordered.Count; j < Math.Max(ordered.Count, names0.Count); j++)
                    {
                        using var c = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)wsW.Value.Cells[hdr.Value.Row, hdr.Value.Column + j]);
                        try { if (c?.Value != null) c.Value!.Value2 = ""; } catch { }
                    }
                    return 0;
                }).ConfigureAwait(false);

                _sheet.EnsureColumns(forSheetName, ordered);

                var m = _sheet.GetOrCreateSheet(forSheetName);
                m.TableName ??= serverTableName;
                m.KeyColumn = string.IsNullOrWhiteSpace(m.KeyColumn) ? pk : m.KeyColumn;

                XqlSheet.SaveMetaToActiveWorkbookIfAny();
                return (ordered, serverTableName);
            }

            table = ApplyAlias(table);

            var hit = await TryOneAsync(table, sheetName).ConfigureAwait(false);
            if (hit != null) return hit;

            if (!string.Equals(sheetName, table, StringComparison.OrdinalIgnoreCase))
            {
                hit = await TryOneAsync(sheetName, sheetName).ConfigureAwait(false);
                if (hit != null) return hit;
            }
            return null;
        }

        public async Task FlushUpsertsNow(bool force = false)
        {
            await FlushAllPendingsNowAsync(processTableOpsFirst: false).ConfigureAwait(false);
        }

        private async Task ApplySnapshotToSheetAsync(string sheetName, string table, List<string> header, List<RowPatch> rows)
        {
            rows ??= new List<RowPatch>();
            table = ApplyAlias(table);

            await OnExcelThreadAsync(() =>
            {
                string targetSheet = sheetName;
                if (_sheet.TryGetSheetNameByTable(table, out var mappedSheet) && !string.IsNullOrWhiteSpace(mappedSheet))
                    targetSheet = mappedSheet!;

                using var wsW = SmartCom<Excel.Worksheet>.Wrap(
                    XqlSheet.FindWorksheet(targetSheet) ??
                    XqlSheet.FindWorksheetByTable(table, out _) ??
                    XqlSheet.FindWorksheet(sheetName));
                if (wsW?.Value == null) return 0;

                using var batch = new ExcelBatchScope();

                XqlSheet.TryGetHeaderMarker(wsW.Value, out var hdrRange);
                using var hdr = SmartCom<Excel.Range>.Wrap(hdrRange ?? null);
                if (hdr?.Value == null) return 0;

                int firstDataRow = hdr.Value.Row + 1;
                int colCount = Math.Max(1, header.Count);
                int firstColAbs = hdr.Value.Column;
                int lastColAbs = firstColAbs + colCount - 1;

                var idx = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < header.Count; i++) idx[header[i]] = i;

                string keyName = header.Count > 0 ? header[0] : "id";
                if (!_sheet.TryGetSheet(targetSheet, out var sm) || string.IsNullOrWhiteSpace(sm.KeyColumn))
                {
                    var meta = _sheet.GetOrCreateSheet(targetSheet);
                    meta.KeyColumn = keyName;
                }

                Excel.Range? clearRange = null;
                try
                {
                    var lo = XqlSheet.FindListObjectContaining(wsW.Value, hdr.Value);
                    if (lo?.DataBodyRange != null)
                    {
                        clearRange = lo.DataBodyRange;
                    }
                    else
                    {
                        int lastData = firstDataRow - 1;
                        for (int i = 0; i < colCount; i++)
                        {
                            try
                            {
                                int absCol = firstColAbs + i;
                                using var lastCell = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)wsW.Value.Cells[wsW.Value.Rows.Count, absCol]);
                                if (lastCell?.Value == null) continue;

                                using var hit2 = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)lastCell.Value.End[Excel.XlDirection.xlUp]);
                                if (hit2?.Value == null) continue;

                                if (hit2.Value.Row >= firstDataRow && hit2.Value.Row > lastData)
                                    lastData = hit2.Value.Row;
                            }
                            catch { }
                        }

                        if (lastData >= firstDataRow)
                        {
                            using var r1 = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)wsW.Value.Cells[firstDataRow, firstColAbs]);
                            using var r2 = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)wsW.Value.Cells[lastData, lastColAbs]);
                            clearRange = wsW.Value.Range[r1.Value, r2.Value];
                        }
                    }
                }
                catch { clearRange = null; }

                if (clearRange != null)
                {
                    try
                    {
                        if (!idx.TryGetValue(keyName, out var keyCol0)) keyCol0 = -1;

                        if (keyCol0 < 0)
                        {
                            clearRange.ClearContents();
                        }
                        else
                        {
                            int keyAbsCol = firstColAbs + keyCol0;

                            if (keyAbsCol > firstColAbs)
                            {
                                var tl = (Excel.Range)wsW.Value.Cells[firstDataRow, firstColAbs];
                                var br = (Excel.Range)wsW.Value.Cells[Math.Max(firstDataRow, clearRange.Row + clearRange.Rows.Count - 1), keyAbsCol - 1];
                                try { wsW.Value.Range[tl, br].ClearContents(); } catch { try { wsW.Value.Range[tl, br].Value2 = null; } catch { } }
                            }
                            if (keyAbsCol < lastColAbs)
                            {
                                var tl = (Excel.Range)wsW.Value.Cells[firstDataRow, keyAbsCol + 1];
                                var br = (Excel.Range)wsW.Value.Cells[Math.Max(firstDataRow, clearRange.Row + clearRange.Rows.Count - 1), lastColAbs];
                                try { wsW.Value.Range[tl, br].ClearContents(); } catch { try { wsW.Value.Range[tl, br].Value2 = null; } catch { } }
                            }
                        }
                    }
                    catch { try { clearRange.Value2 = null; } catch { } }
                }

                var writeRows = rows.Where(p => !p.Deleted).ToList();
                if (writeRows.Count > 0)
                {
                    var data = new object[writeRows.Count, colCount];

                    for (int r = 0; r < writeRows.Count; r++)
                    {
                        var p = writeRows[r];

                        if (idx.TryGetValue(keyName, out int keyCol0))
                        {
                            data[r, keyCol0] = p.RowKey! ?? (p.Cells!.TryGetValue(keyName!, out var kv) ? kv! : null!);
                        }

                        foreach (var kv in p.Cells)
                        {
                            if (kv.Key.Equals(keyName, StringComparison.OrdinalIgnoreCase)) continue;
                            if (!idx.TryGetValue(kv.Key, out int ci)) continue;
                            data[r, ci] = kv.Value!;
                        }
                    }

                    using var topLeft = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)wsW.Value.Cells[firstDataRow, firstColAbs]);
                    using var bottomRight = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)wsW.Value.Cells[firstDataRow + writeRows.Count - 1, lastColAbs]);
                    using var destRange = SmartCom<Excel.Range>.Wrap(wsW.Value.Range[topLeft.Value, bottomRight.Value]);

                    destRange.Value!.Value2 = data;
                    try { _ = wsW.Value.UsedRange.Address[true, true, Excel.XlReferenceStyle.xlA1, false]; } catch { }
                }

                var smeta = _sheet.GetOrCreateSheet(wsW.Value.Name);
                smeta.TableName ??= table;
                if (string.IsNullOrWhiteSpace(smeta.KeyColumn)) smeta.KeyColumn = keyName;

                XqlSheetView.ApplyHeaderUi(wsW.Value, hdr.Value, smeta, withValidation: true);
                XqlSheet.SetHeaderMarker(wsW.Value, hdr.Value);

                XqlSheet.SetWsProp(wsW.Value, XqlSheet.WS_PROP_TABLE, table);
                if (!XqlSheet.TryGetWsProp(wsW.Value, XqlSheet.WS_PROP_GUID, out var _))
                    XqlSheet.SetWsProp(wsW.Value, XqlSheet.WS_PROP_GUID, Guid.NewGuid().ToString("N"));

                try { XqlSheetView.RegisterTableSheet(table, wsW.Value.Name); } catch { }

                return 0;
            }).ConfigureAwait(false);
        }

        // ========= 구독 이벤트 =========
        private async void OnServerEvent(ServerEvent ev)
        {
            if (!IsActive) return;

            try
            {
                var before = MaxRowVersion;

                bool advanced = HasAnyTableAdvanced(ev.MaxByTable) || (ev.MaxRowVersion > before);
                if (advanced)
                {
                    try
                    {
                        bool needs = await OnExcelThreadAsync(() =>
                        {
                            using var wsW = SmartCom<Excel.Worksheet>.Wrap(XqlAddIn.App!.ActiveSheet);
                            return wsW?.Value != null && XqlSheet.NeedsBootstrap(wsW.Value);
                        }).ConfigureAwait(false);

                        if (needs)
                        {
                            await PullSince(0).ConfigureAwait(false);
                        }
                        else
                        {
                            var filtered = FilterPatchesByTableVersion(ev.Patches, ev.MaxByTable, _maxRowVersionByTable, ApplyAlias);
                            if (filtered is { Count: > 0 })
                            {
                                XqlSheetView.ApplyPlanAndPatches(null, filtered);
                            }
                        }
                    }
                    catch (Exception ex) { PushConflict(Conflict.System("subscription", ex.Message)); }
                }

                if (ev.MaxRowVersion > 0)
                    InterlockedMax(ref _maxRowVersionGlobal, ev.MaxRowVersion);

                if (ev.MaxByTable is { Count: > 0 })
                {
                    foreach (var kv in ev.MaxByTable)
                        _maxRowVersionByTable.AddOrUpdate(ApplyAlias(kv.Key), kv.Value, (_, oldv) => Math.Max(oldv, kv.Value));

                    var maxAmongTables = _maxRowVersionByTable.Count > 0 ? _maxRowVersionByTable.Values.Max() : 0;
                    if (maxAmongTables > 0)
                        InterlockedMax(ref _maxRowVersionGlobal, maxAmongTables);
                }

                if (ev.MaxRowVersion > before + 1)
                {
                    var sinceArg = Math.Max(before, Interlocked.Read(ref _lastGapPullSince));
                    Interlocked.Exchange(ref _lastGapPullSince, ev.MaxRowVersion);
#pragma warning disable CS4014
                    PullSince(sinceArg);
#pragma warning restore CS4014
                }

                PersistState();
            }
            catch (Exception ex)
            {
                PushConflict(Conflict.System("subscription", ex.Message));
            }
        }

        internal static void UpdateVersions(
            ref long globalMax,
            ConcurrentDictionary<string, long> perTable,
            long? incomingGlobal,
            IReadOnlyDictionary<string, long>? incomingByTable,
            Func<string, string>? alias = null)
        {
            try
            {
                if (incomingByTable is { Count: > 0 })
                {
                    foreach (var kv in incomingByTable)
                    {
                        var key = alias != null ? alias(kv.Key) : kv.Key;
                        perTable.AddOrUpdate(key, kv.Value, (_, oldv) => Math.Max(oldv, kv.Value));
                    }
                }

                long maxAmongTables = 0;
                try { if (perTable.Count > 0) maxAmongTables = perTable.Values.Max(); } catch { }

                long best = Math.Max(globalMax, Math.Max(incomingGlobal ?? 0, maxAmongTables));
                if (best > globalMax)
                {
                    long cur;
                    do
                    {
                        cur = Volatile.Read(ref globalMax);
                        if (best <= cur) break;
                    }
                    while (Interlocked.CompareExchange(ref globalMax, best, cur) != cur);
                }
            }
            catch { }
        }

        private bool HasAnyTableAdvanced(IReadOnlyDictionary<string, long>? incoming)
        {
            if (incoming == null || incoming.Count == 0) return false;
            foreach (var kv in incoming)
            {
                var key = ApplyAlias(kv.Key);
                var local = _maxRowVersionByTable.TryGetValue(key, out var cur) ? cur : 0;
                if (kv.Value > local) return true;
            }
            return false;
        }

        private static IReadOnlyList<RowPatch>? FilterPatchesByTableVersion(
            IReadOnlyList<RowPatch>? patches,
            IReadOnlyDictionary<string, long>? incomingMaxByTable,
            ConcurrentDictionary<string, long> localMaxByTable,
            Func<string, string>? alias = null)
        {
            if (patches == null || patches.Count == 0) return patches;
            if (incomingMaxByTable == null || incomingMaxByTable.Count == 0) return patches;

            var keep = new List<RowPatch>(patches.Count);
            foreach (var g in patches.GroupBy(p => p.Table ?? "", StringComparer.Ordinal))
            {
                var tbl = alias != null ? alias(g.Key) : g.Key;
                var incoming = incomingMaxByTable.TryGetValue(tbl, out var v) ? v : 0;
                var local = localMaxByTable.TryGetValue(tbl, out var cur) ? cur : 0;
                if (incoming > local) keep.AddRange(g);
            }
            return keep;
        }

        private static void InterlockedMax(ref long target, long value)
        {
            long initial, computed;
            do
            {
                initial = Volatile.Read(ref target);
                if (value <= initial) return;
                computed = value;
            }
            while (Interlocked.CompareExchange(ref target, computed, initial) != initial);
        }
    }
}
