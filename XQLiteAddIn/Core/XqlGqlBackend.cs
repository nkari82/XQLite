// XqlGqlBackend.cs (async-first, per-table max_row_version 지원 + 하위호환)
// - rows/events/upserts 에서 max_by_table(JSON map) 선택적으로 수신
// - 스냅샷은 rowsSnapshot(table:String!) 사용: [{ id, row_version, deleted, cells{...} }]
// - project는 헤더 x-project 로 전달하므로 질의 변수에 project 인자 불필요

using GraphQL;
using GraphQL.Client.Http;
using GraphQL.Client.Serializer.Newtonsoft;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using Newtonsoft.Json.Serialization;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Reactive.Linq; // Subscribe(Action,Action,Action) 확장 사용
using System.Threading;
using System.Threading.Tasks;
using static XQLite.AddIn.XqlCommon;

namespace XQLite.AddIn
{
    // =======================================================================
    // Backend 인터페이스 (Async 전용)
    // =======================================================================
    internal interface IXqlBackend : IDisposable
    {
        enum ConnState { Disconnected, Connecting, Online, Degraded }

        // Sync
        Task<UpsertResult> SyncRows(SyncRequest request, CancellationToken ct = default);
        Task<PullResult> PullRows(long since, CancellationToken ct = default);
        void StartSubscription(Action<ServerEvent> onEvent, long since);
        void StopSubscription();


        // Collab
        Task PresenceTouch(string nickname, string? sheet, string? cell, CancellationToken ct = default);
        Task AcquireLock(string cellOrResourceKey, string by, CancellationToken ct = default);
        Task ReleaseLocksBy(string by, CancellationToken ct = default);
        Task ReleaseLocksFor(string by, IEnumerable<string> cells, CancellationToken ct = default);

        // 🔹 현재 서버에 존재하는 모든 락 스냅샷 조회 (리소스 키 + 소유자)
        Task<List<XqlCollab.LockInfo>> FetchLocks(CancellationToken ct = default);

        // Schema
        Task TryCreateTable(string table, string key, CancellationToken ct = default);
        Task TryAddColumns(string table, IEnumerable<ColumnDef> cols, CancellationToken ct = default);
        Task TryDropColumns(string table, IEnumerable<string> names, CancellationToken ct = default);
        Task TryRenameColumns(string table, IEnumerable<RenameDef> renames, CancellationToken ct = default);
        Task TryAlterColumns(string table, IEnumerable<AlterDef> alters, CancellationToken ct = default);

        // Meta / Audit / Export
        Task<JObject?> TryFetchServerMeta(CancellationToken ct = default);
        Task<JArray?> TryFetchAuditLog(long? since = null, CancellationToken ct = default);
        Task<byte[]?> TryExportDatabase(CancellationToken ct = default);

        // Presence list
        Task<PresenceItem[]?> FetchPresence(CancellationToken ct = default);

        // 상태 하트비트
        Task<long> Ping(CancellationToken ct = default);

        // Table columns
        Task<List<ColumnInfo>> GetTableColumns(string table, CancellationToken ct = default);

        // Rows snapshot(JSON 배열 → RowPatch 변환)
        Task<List<RowPatch>> FetchRowsSnapshot(string table, CancellationToken ct = default);

        // 테이블 삭제/리네임 (시트 삭제/리네임과 동기)
        Task<bool> TryDropTable(string table, CancellationToken ct = default);
        Task<bool> TryRenameTable(string oldName, string newName, CancellationToken ct = default);

        // 상태
        event Action<ConnState, string?>? StateChanged;
        ConnState State { get; }
        string? StateDetail { get; }
        DateTime LastOkUtc { get; }
    }

    // =======================================================================
    // GraphQL 구현
    // =======================================================================
    internal sealed class XqlGqlBackend : IXqlBackend
    {
        // ── GraphQL 문서 (index.ts 스키마에 max_by_table 추가됨) ─────────
        private const string Q_PULL = @"
        query($since:Int!){
          rows(since_version:$since){
            max_row_version
            max_by_table
            patches { table row_key row_version deleted cells }
          }
        }";

        // ⚠ 서버는 since_version: Int 이므로 Long → Int 로 통일
        private const string SUB_ROWS = @"
        subscription($since:Int){
            events(since_version:$since){
                max_row_version
                max_by_table
                patches { table row_key row_version deleted cells }
            }
        }";

        private const string MUT_PRESENCE = @"
        mutation($n:String!,$s:String,$c:String){
          presenceTouch(nickname:$n, sheet:$s, cell:$c){ ok }
        }";

        private const string MUT_ACQUIRE = @"
        mutation($cell:String!, $by:String!){
          acquireLock(cell:$cell, by:$by){ ok }
        }";

        private const string MUT_RELEASE_BY = @"
        mutation($by: String!) {
          releaseLocksBy(by: $by) { ok }
        }";

        private const string MUT_RELEASE_SELECTION = @"
        mutation($cells: [String!]!, $by: String!) {
          releaseLocks(cells: $cells, by: $by) { ok }
        }";

        private const string MUT_CREATE_TABLE = @"
        mutation($table:String!, $key:String!){
          createTable(table:$table, key:$key){ ok }
        }";

        private const string MUT_ADD_COLUMNS = @"
        mutation($table:String!, $columns:[ColumnDefInput!]!){
          addColumns(table:$table, columns:$columns){ ok }
        }";

        private const string MUT_DROP_COLUMNS = @"
        mutation($t:String!,$ns:[String!]!){
          dropColumns(table:$t, names:$ns){ ok }
        }";

        private const string MUT_RENAME_COLUMNS = @"
        mutation($t:String!,$rs:[RenameDefInput!]!){
          renameColumns(table:$t, renames:$rs){ ok }
        }";

        private const string MUT_ALTER_COLUMNS = @"
        mutation($t:String!,$alters:[AlterDefInput!]!){
          alterColumns(table:$t, alters:$alters){ ok }
        }";

        // 🔹 스키마 + 데이터 통합 Sync
        //   - baseSchemaHash : 클라이언트가 마지막으로 본 서버 스키마 해시
        //   - desiredSchema  : 엑셀 헤더 기반 스키마(JSON)
        //   - rowChanges     : 행 패치 목록(JSON, table/row_key/deleted/cells)
        private const string MUT_SYNC_ROWS = @"
        mutation($base:String!,$desired:JSON!,$changes:[JSON!]!,$mode:SyncMode!){
          sync(
            baseSchemaHash:$base,
            desiredSchema:$desired,
            rowChanges:$changes,
            mode:$mode
          ){
            max_row_version
            max_by_table
            errors
            conflicts { table row_key column message server_version local_version }
            assigned { table temp_row_key new_id }
            schema_hash
          }
        }";

        // 서버는 Ok{ok,error} 반환 (index.ts)
        private const string MUT_DROP_TABLE = @"
        mutation($name:String!){
          dropTable(name:$name){ ok error }
        }";

        private const string MUT_RENAME_TABLE = @"
        mutation($old:String!, $fresh:String!){
          renameTable(old:$old, fresh:$fresh){ ok error }
        }";

        private const string Q_META = @"query{ meta }";

        private const string Q_AUDIT = @"
        query($since:Int){
          audit_log(since_version:$since){
            ts user table row_key column old_value new_value row_version
          }
        }";

        private const string Q_EXPORT_DB = @"query{ exportDatabase }";

        private const string Q_PRESENCE = @"
        query {
          presence {
            nickname
            sheet
            cell
            updated_at
          }
        }";

        private const string Q_TABLE_COLUMNS = @"
        query($t:String!){
          tableColumns(table:$t){ name type notnull pk }
        }";

        // V2: 오브젝트 배열 스냅샷 (cells는 컬럼맵)
        private const string Q_ROWS_SNAPSHOT = @"
        query($t:String!) {
          rowsSnapshot(table:$t) {
            id
            row_version
            deleted
            cells
          }
        }";

        // 🔹 현재 서버 락 목록 조회용 쿼리
        //   - resource_key: XqlSheet.ColumnKey / CellKey 로 생성된 리소스 키
        //   - owner      : 락 소유자 (nickname)
        private const string Q_LOCKS = @"
        query {
          locks {
            resource_key
            owner
          }
        }";

        // ── 필드 ─────────────────────────────────────────────────────────────
        private readonly GraphQLHttpClient _http;
        private readonly GraphQLHttpClient _ws;
        private IDisposable? _subscription;
        private int _subRetry;
        private long _lastSeenVersion = 0;

        private readonly System.Threading.Timer _heartbeat;
        private System.Threading.Timer? _resubTimer;

        private volatile bool _disposed;

        public IXqlBackend.ConnState State { get; private set; } = IXqlBackend.ConnState.Connecting;
        public string? StateDetail { get; private set; }
        public DateTime LastOkUtc { get; private set; } = DateTime.MinValue;
        public event Action<IXqlBackend.ConnState, string?>? StateChanged;

        private const int HB_TTL_MS = 10_000;

        // ── 생성자 ───────────────────────────────────────────────────────────
        internal XqlGqlBackend(string httpEndpoint, string? apiKey, string? project = null, int heartbeatSec = 3)
        {
            var httpUri = new Uri(httpEndpoint);
            var wsUri = new UriBuilder(httpUri)
            {
                Scheme = httpUri.Scheme == "https" ? "wss" : "ws"
            }.Uri;

            // project 헤더 고정
            var prj = string.IsNullOrWhiteSpace(project) ? "default" : project!.Trim();

            var settings = new JsonSerializerSettings
            {
                ContractResolver = new DefaultContractResolver
                {
                    NamingStrategy = new CamelCaseNamingStrategy
                    {
                        // 핵심: Dictionary 키는 절대 변형하지 않음
                        ProcessDictionaryKeys = false,

                        // 다른 기능도 모두 허용
                        OverrideSpecifiedNames = false,
                        ProcessExtensionDataNames = false
                    }
                }
            };

            var jsonSerializer = new NewtonsoftJsonSerializer(settings);

            _http = new GraphQLHttpClient(
                new GraphQLHttpClientOptions { EndPoint = httpUri },
                jsonSerializer
            );

            _ws = new GraphQLHttpClient(
                new GraphQLHttpClientOptions
                {
                    EndPoint = wsUri,
                    UseWebSocketForQueriesAndMutations = false,
                    ConfigureWebsocketOptions = o =>
                    {
                        o.SetRequestHeader("x-project", prj);
                        if (!string.IsNullOrWhiteSpace(apiKey))
                            o.SetRequestHeader("x-api-key", apiKey);
                    }
                },
                jsonSerializer
            );

            if (!string.IsNullOrWhiteSpace(apiKey))
            {
                _http.HttpClient.DefaultRequestHeaders.Add("x-api-key", apiKey);
                _ws.HttpClient.DefaultRequestHeaders.Add("x-api-key", apiKey);
            }

            const string H = "x-project";
            try
            {
                if (_http.HttpClient.DefaultRequestHeaders.Contains(H))
                    _http.HttpClient.DefaultRequestHeaders.Remove(H);
                if (_ws.HttpClient.DefaultRequestHeaders.Contains(H))
                    _ws.HttpClient.DefaultRequestHeaders.Remove(H);

                _http.HttpClient.DefaultRequestHeaders.Add(H, prj);
                _ws.HttpClient.DefaultRequestHeaders.Add(H, prj);
            }
            catch
            {
                // ignore
            }

            _heartbeat = new System.Threading.Timer(async _ => await SafeHeartbeat().ConfigureAwait(false),
                                                    null, Timeout.Infinite, Timeout.Infinite);
            _ = SafeHeartbeat();
            _heartbeat.Change(TimeSpan.FromSeconds(heartbeatSec), TimeSpan.FromSeconds(heartbeatSec));
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;

            try { StopSubscription(); } catch { }
            try { _resubTimer?.Dispose(); _resubTimer = null; } catch { }
            try { _http.Dispose(); } catch { }
            try { _ws.Dispose(); } catch { }
            try { _heartbeat.Change(Timeout.Infinite, Timeout.Infinite); _heartbeat.Dispose(); } catch { }
        }

        // ── 상태 갱신 ────────────────────────────────────────────────────────
        private void SetState(IXqlBackend.ConnState st, string? detail = null)
        {
            bool changed = (State != st);
            State = st;
            StateDetail = detail;
            if (st == IXqlBackend.ConnState.Online)
                LastOkUtc = DateTime.UtcNow;

            if (changed)
            {
                try { StateChanged?.Invoke(st, detail); } catch { }
            }
        }

        public async Task<long> Ping(CancellationToken ct = default)
        {
            try
            {
                var req = new GraphQLHttpRequest { Query = "query { ping }" };
                var resp = await _http.SendQueryAsync<PingQueryResult>(req, ct).ConfigureAwait(false);
                var now = resp.Data?.ping ?? 0L;
                SetState(IXqlBackend.ConnState.Online, "ping ok");
                return now;
            }
            catch (Exception ex)
            {
                var now = DateTime.UtcNow;
                if (LastOkUtc == DateTime.MinValue)
                {
                    SetState(IXqlBackend.ConnState.Connecting, "ping...");
                }
                else
                {
                    var ms = (now - LastOkUtc).TotalMilliseconds;
                    if (ms > HB_TTL_MS)
                        SetState(IXqlBackend.ConnState.Disconnected, $"ping timeout {(int)(ms / 1000)}s");
                    else
                        SetState(IXqlBackend.ConnState.Degraded, $"ping fail: {ex.GetType().Name}");
                }
                throw;
            }
        }

        private async Task SafeHeartbeat()
        {
            try { await Ping().ConfigureAwait(false); } catch { /* ignore transient */ }
        }

        // ── 공통 전송 래퍼(에러/상태 일관처리) ────────────────────────────────
        private async Task<GraphQLResponse<T>> SendQuerySafeAsync<T>(GraphQLRequest req, CancellationToken ct)
        {
            try
            {
                var resp = await _http.SendQueryAsync<T>(req, ct).ConfigureAwait(false);
                if (resp.Errors != null && resp.Errors.Length > 0)
                    throw new Exception("GraphQL errors: " + string.Join(" | ", resp.Errors.Select(e => e.Message)));
                SetState(IXqlBackend.ConnState.Online, "query ok");
                return resp;
            }
            catch (Exception ex)
            {
                Degrade(ex);
                throw;
            }
        }

        private async Task<GraphQLResponse<T>> SendMutationSafeAsync<T>(GraphQLRequest req, CancellationToken ct)
        {
            try
            {
                var resp = await _http.SendMutationAsync<T>(req, ct).ConfigureAwait(false);
                if (resp.Errors != null && resp.Errors.Length > 0)
                    throw new Exception("GraphQL errors: " + string.Join(" | ", resp.Errors.Select(e => e.Message)));
                SetState(IXqlBackend.ConnState.Online, "mutation ok");
                return resp;
            }
            catch (Exception ex)
            {
                Degrade(ex);
                throw;
            }
        }

        private void Degrade(Exception ex)
        {
            var now = DateTime.UtcNow;
            if (LastOkUtc == DateTime.MinValue)
            {
                SetState(IXqlBackend.ConnState.Connecting, ex.GetType().Name);
            }
            else
            {
                var ms = (now - LastOkUtc).TotalMilliseconds;
                if (ms > HB_TTL_MS)
                    SetState(IXqlBackend.ConnState.Disconnected, ex.GetType().Name);
                else
                    SetState(IXqlBackend.ConnState.Degraded, ex.GetType().Name);
            }
        }

        // ── Sync ─────────────────────────────────────────────────────────────
        // ── 스키마 + 데이터 통합 Sync (next.md 6번) ───────────────────────
        public async Task<UpsertResult> SyncRows(SyncRequest request, CancellationToken ct = default)
        {
            if (request == null) throw new ArgumentNullException(nameof(request));

            var baseHash = request.BaseSchemaHash?.Trim() ?? string.Empty;

            // rowChanges 를 서버가 기대하는 JSON 형태로 변환
            // { table, row_key, deleted, cells{ col: valueString } }
            var normChanges = request.RowChanges.Select(ch =>
            {
                var table = ch.Table?.Trim() ?? string.Empty;
                var rowKey = ch.RowKey?.Trim() ?? string.Empty;

                var cellsObj = new Dictionary<string, object?>(StringComparer.Ordinal);
                if (ch.Cells != null)
                {
                    foreach (var kv in ch.Cells)
                    {
                        if (string.IsNullOrWhiteSpace(kv.Key))
                            continue;

                        // 값은 기존 UpsertRows / UpsertCells 와 동일하게 문자열 정규화
                        cellsObj[kv.Key] = ValueToString(kv.Value);
                    }
                }

                return (object)new
                {
                    table,
                    row_key = rowKey,
                    deleted = ch.Deleted,
                    cells = cellsObj
                };
            }).ToList();

            // SyncMode → GraphQL enum 문자열(FULL / DATA_ONLY)
            var modeStr = request.Mode switch
            {
                SyncMode.DataOnly => "DATA_ONLY",
                _ => "FULL"
            };

            var req = new GraphQLRequest
            {
                Query = MUT_SYNC_ROWS,
                Variables = new
                {
                    @base = baseHash,
                    desired = request.DesiredSchema ?? new { },
                    changes = normChanges,
                    mode = modeStr
                }
            };

            var resp = await SendMutationSafeAsync<JObject>(req, ct).ConfigureAwait(false);
            return ParseUpsert(resp.Data);
        }

        public async Task<PullResult> PullRows(long since, CancellationToken ct = default)
        {
            var since32 = (int)Clamp(since, int.MinValue, int.MaxValue);
            var req = new GraphQLRequest { Query = Q_PULL, Variables = new { since = since32 } };
            var resp = await SendQuerySafeAsync<JObject>(req, ct).ConfigureAwait(false);
            return ParsePull(resp.Data);
        }

        public void StartSubscription(Action<ServerEvent> onEvent, long since)
        {
            if (_disposed) return;

            StopSubscription();

            var start = Math.Max(since, Interlocked.Read(ref _lastSeenVersion));
            var since32 = (int)Clamp(start, int.MinValue, int.MaxValue);
            var req = new GraphQLRequest { Query = SUB_ROWS, Variables = new { since = (int?)since32 } };

            var observable = _ws.CreateSubscriptionStream<JObject>(req);
            var sub = observable.Subscribe(
                p =>
                {
                    if (_disposed) return;

                    _subRetry = 0;
                    try
                    {
                        var ev = ParseSub(p.Data);
                        if (ev.MaxRowVersion > 0)
                            Interlocked.Exchange(ref _lastSeenVersion, ev.MaxRowVersion);

                        SetState(IXqlBackend.ConnState.Online, "sub event");
                        onEvent(ev);
                    }
                    catch (Exception ex)
                    {
                        SetState(IXqlBackend.ConnState.Degraded, "sub parse: " + ex.GetType().Name);
                    }
                },
                _ =>
                {
                    if (_disposed) return;
                    Resubscribe(onEvent, since);
                },
                () =>
                {
                    if (_disposed) return;
                    Resubscribe(onEvent, since);
                });

            Interlocked.Exchange(ref _subscription, sub)?.Dispose();
        }

        private void Resubscribe(Action<ServerEvent> onEvent, long since)
        {
            if (_disposed) return;

            StopSubscription();

            var delayMs = (int)Math.Min(30_000, 500 * Math.Pow(2, Math.Min(_subRetry++, 10)));

            var old = Interlocked.Exchange(ref _resubTimer, null);
            try { old?.Dispose(); } catch { }

            _resubTimer = new System.Threading.Timer(_ =>
            {
                try
                {
                    if (_disposed) return;
                    StartSubscription(onEvent, since);
                }
                finally
                {
                    try
                    {
                        var t = Interlocked.Exchange(ref _resubTimer, null);
                        t?.Dispose();
                    }
                    catch { }
                }
            }, null, delayMs, Timeout.Infinite);

            SetState(IXqlBackend.ConnState.Connecting, $"resub in {delayMs}ms");
        }

        public void StopSubscription()
        {
            try { _subscription?.Dispose(); } catch { }
            _subscription = null;
        }

        // ── Collab ───────────────────────────────────────────────────────────
        public async Task PresenceTouch(string nickname, string? sheet, string? cell, CancellationToken ct = default)
        {
            try
            {
                var req = new GraphQLRequest
                {
                    Query = MUT_PRESENCE,
                    Variables = new
                    {
                        n = nickname,
                        s = string.IsNullOrWhiteSpace(sheet) ? null : sheet!.Trim(),
                        c = string.IsNullOrWhiteSpace(cell) ? null : cell!.Trim()
                    }
                };

                var resp = await SendMutationSafeAsync<PresenceTouchMutation>(req, ct).ConfigureAwait(false);
                if (resp.Data?.presenceTouch?.ok != true)
                    throw new Exception("presenceTouch failed");
            }
            catch (Exception ex)
            {
                SetState(IXqlBackend.ConnState.Degraded, "presenceTouch: " + ex.Message);
                throw;
            }
        }

        public Task AcquireLock(string cellOrResourceKey, string by, CancellationToken ct = default)
        {
            var req = new GraphQLRequest
            {
                Query = MUT_ACQUIRE,
                Variables = new { cell = cellOrResourceKey, by }
            };
            return SendMutationSafeAsync<JObject>(req, ct);
        }

        public Task ReleaseLocksBy(string by, CancellationToken ct = default)
        {
            var req = new GraphQLRequest
            {
                Query = MUT_RELEASE_BY,
                Variables = new { by }
            };
            return SendMutationSafeAsync<JObject>(req, ct);
        }

        public Task ReleaseLocksFor(string by, IEnumerable<string> cells, CancellationToken ct = default)
        {
            var list = cells?
                .Where(c => !string.IsNullOrWhiteSpace(c))
                .Distinct(StringComparer.Ordinal)
                .ToArray() ?? Array.Empty<string>();

            if (list.Length == 0) return Task.CompletedTask;

            var req = new GraphQLRequest
            {
                Query = MUT_RELEASE_SELECTION,
                Variables = new { cells = list, by }
            };
            return SendMutationSafeAsync<JObject>(req, ct);
        }

        // 🔹 현재 서버 락 목록 스냅샷 조회
        //    - GraphQL 스키마 예시:
        //      type Lock { resource_key: String!, owner: String! }
        //      type Query { locks: [Lock!]! }
        public async Task<List<XqlCollab.LockInfo>> FetchLocks(CancellationToken ct = default)
        {
            var req = new GraphQLRequest { Query = Q_LOCKS };
            var resp = await SendQuerySafeAsync<LocksResp>(req, ct).ConfigureAwait(false);

            var arr = resp.Data?.locks;
            var result = new List<XqlCollab.LockInfo>();

            if (arr == null || arr.Length == 0)
                return result;

            foreach (var l in arr)
            {
                if (l == null) continue;

                // 필드 이름이 resource_key / resourceKey / by 등으로 들어와도 대응
                var key = (l.resource_key ?? l.resourceKey ?? "").Trim();
                var owner = (l.owner ?? l.by ?? "").Trim();

                if (string.IsNullOrWhiteSpace(key))
                    continue;

                result.Add(new XqlCollab.LockInfo
                {
                    ResourceKey = key,
                    Owner = owner
                });
            }

            return result;
        }

        // ── Schema ───────────────────────────────────────────────────────────
        public Task TryCreateTable(string table, string key, CancellationToken ct = default)
            => SendMutationSafeAsync<object>(
                new GraphQLRequest
                {
                    Query = MUT_CREATE_TABLE,
                    Variables = new { table, key }
                }, ct);

        public Task TryAddColumns(string table, IEnumerable<ColumnDef> cols, CancellationToken ct = default)
            => SendMutationSafeAsync<object>(
                new GraphQLRequest
                {
                    Query = MUT_ADD_COLUMNS,
                    Variables = new
                    {
                        table,
                        columns = cols?
                            .Where(c => !string.IsNullOrWhiteSpace(c.Name))
                            .Select(c => new
                            {
                                name = c.Name,
                                type = MapType(c.Kind),
                                notNull = c.NotNull,
                                check = c.Check
                            }).ToArray() ?? Array.Empty<object>()
                    }
                }, ct);

        public Task TryDropColumns(string table, IEnumerable<string> names, CancellationToken ct = default)
        {
            var list = names?
                .Where(n => !string.IsNullOrWhiteSpace(n))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToArray() ?? Array.Empty<string>();

            if (list.Length == 0) return Task.CompletedTask;

            return SendMutationSafeAsync<object>(
                new GraphQLRequest
                {
                    Query = MUT_DROP_COLUMNS,
                    Variables = new { t = table, ns = list }
                }, ct);
        }

        public Task TryRenameColumns(string table, IEnumerable<RenameDef> renames, CancellationToken ct = default)
        {
            var pairs = renames?
                .Where(r => !string.IsNullOrWhiteSpace(r.From) &&
                            !string.IsNullOrWhiteSpace(r.To) &&
                            !r.From.Equals(r.To, StringComparison.OrdinalIgnoreCase))
                .Select(r => new { from = r.From, to = r.To })
                .ToArray() ?? Array.Empty<object>();

            if (pairs.Length == 0) return Task.CompletedTask;

            return SendMutationSafeAsync<object>(
                new GraphQLRequest
                {
                    Query = MUT_RENAME_COLUMNS,
                    Variables = new { t = table, rs = pairs }
                }, ct);
        }

        public Task TryAlterColumns(string table, IEnumerable<AlterDef> alters, CancellationToken ct = default)
        {
            var list = alters?
                .Where(a => !string.IsNullOrWhiteSpace(a.Name))
                .Select(a => new
                {
                    name = a.Name,
                    toType = a.ToType != null ? MapType(a.ToType) : null,
                    toNotNull = a.ToNotNull,
                    toCheck = a.ToCheck
                })
                .ToArray() ?? Array.Empty<object>();

            if (list.Length == 0) return Task.CompletedTask;

            return SendMutationSafeAsync<object>(
                new GraphQLRequest
                {
                    Query = MUT_ALTER_COLUMNS,
                    Variables = new { t = table, alters = list }
                }, ct);
        }

        // ── Meta / Audit / Export / Presence ────────────────────────────────
        public async Task<JObject?> TryFetchServerMeta(CancellationToken ct = default)
        {
            try
            {
                var resp = await SendQuerySafeAsync<JObject>(
                    new GraphQLRequest { Query = Q_META }, ct).ConfigureAwait(false);

                var raw = resp.Data?["meta"];
                if (raw is JObject jo) return jo;

                if (raw is JValue jv)
                {
                    var s = jv.Type == JTokenType.String
                        ? (string?)jv.Value
                        : jv.ToString(Newtonsoft.Json.Formatting.None);

                    if (!string.IsNullOrWhiteSpace(s))
                    {
                        try { return JObject.Parse(s!); } catch { }
                    }
                }
                return null;
            }
            catch
            {
                return null;
            }
        }

        public async Task<JArray?> TryFetchAuditLog(long? since = null, CancellationToken ct = default)
        {
            int? s = null;
            if (since.HasValue)
            {
                var clamped = Math.Max(int.MinValue, Math.Min(int.MaxValue, since.Value));
                s = unchecked((int)clamped);
            }

            var resp = await SendQuerySafeAsync<JObject>(
                new GraphQLRequest { Query = Q_AUDIT, Variables = new { since = s } }, ct
            ).ConfigureAwait(false);

            return resp.Data?["audit_log"] as JArray;
        }

        public async Task<byte[]?> TryExportDatabase(CancellationToken ct = default)
        {
            var resp = await SendQuerySafeAsync<JObject>(
                new GraphQLRequest { Query = Q_EXPORT_DB }, ct).ConfigureAwait(false);

            var s = (string?)resp.Data?["exportDatabase"];
            if (string.IsNullOrWhiteSpace(s)) return null;

            try { return Convert.FromBase64String(s); }
            catch { return null; }
        }

        public async Task<PresenceItem[]?> FetchPresence(CancellationToken ct = default)
        {
            var req = new GraphQLRequest { Query = Q_PRESENCE };
            var resp = await SendQuerySafeAsync<PresenceResp>(req, ct).ConfigureAwait(false);
            var arr = resp.Data?.presence ?? Array.Empty<PresenceItem>();
            return arr.Where(p => p != null).ToArray();
        }

        // V2 스냅샷(오브젝트 배열) → RowPatch 변환
        public async Task<List<RowPatch>> FetchRowsSnapshot(string table, CancellationToken ct = default)
        {
            try
            {
                var req = new GraphQLRequest
                {
                    Query = Q_ROWS_SNAPSHOT,
                    Variables = new { t = table }
                };
                var resp = await SendQuerySafeAsync<JObject>(req, ct).ConfigureAwait(false);

                var arr = resp.Data?["rowsSnapshot"] as JArray;
                var list = new List<RowPatch>();
                if (arr == null || arr.Count == 0) return list;

                foreach (var it in arr.OfType<JObject>())
                {
                    var rk = it["id"]?.ToString() ?? it["row_key"]?.ToString() ?? "";
                    var deleted = ParseDeleted(it["deleted"]);

                    var cells = new Dictionary<string, object?>(StringComparer.Ordinal);
                    var cc = it["cells"] as JObject;
                    if (cc != null)
                    {
                        foreach (var p in cc.Properties())
                            cells[p.Name] = p.Value.Type == JTokenType.Null
                                ? null
                                : p.Value.ToObject<object?>();
                    }

                    list.Add(new RowPatch
                    {
                        Table = table,
                        RowKey = rk,
                        Deleted = deleted,
                        RowVersion = (long?)it["row_version"] ?? 0,
                        Cells = cells
                    });
                }
                return list;
            }
            catch
            {
                return new List<RowPatch>();
            }
        }

        public async Task<List<ColumnInfo>> GetTableColumns(string table, CancellationToken ct = default)
        {
            var req = new GraphQLRequest { Query = Q_TABLE_COLUMNS, Variables = new { t = table } };
            var resp = await SendQuerySafeAsync<JObject>(req, ct).ConfigureAwait(false);
            var arr = resp.Data?["tableColumns"] as JArray;
            return arr?.ToObject<List<ColumnInfo>>() ?? new List<ColumnInfo>();
        }

        // ── Parser ───────────────────────────────────────────────────────────
        private static UpsertResult ParseUpsert(JObject? data)
        {
            var res = new UpsertResult
            {
                MaxRowVersion = 0,
                Errors = new List<string>(),
                Conflicts = new List<Conflict>(),
                Assigned = null,
                MaxByTable = null,
                SchemaHash = null
            };
            if (data == null) return res;

            // upsertCells / upsertRows / sync 세 경우를 모두 지원
            var root = data["upsertCells"] ?? data["upsertRows"] ?? data["sync"];
            if (root is not JObject u) return res;

            res.MaxRowVersion = (long?)u["max_row_version"] ?? 0;
            res.MaxByTable = ParseMaxByTable(u["max_by_table"]);

            // 🔹 schema_hash (Sync 에서만 내려오지만, 있으면 항상 파싱)
            var sh = u["schema_hash"]?.ToString();
            if (!string.IsNullOrWhiteSpace(sh))
                res.SchemaHash = sh;

            if (u["assigned"] is JArray aa)
            {
                res.Assigned = aa
                    .OfType<JObject>()
                    .Select(a => new AssignedId
                    {
                        Table = a["table"]?.ToString() ?? "",
                        TempRowKey = a["temp_row_key"]?.ToString(),
                        NewId = a["new_id"]?.ToString() ?? ""
                    })
                    .Where(x => !string.IsNullOrWhiteSpace(x.NewId))
                    .ToList();
            }

            if (u["errors"] is JArray errs)
            {
                foreach (var e in errs)
                    res.Errors!.Add(e?.ToString() ?? "");
            }
            if (res.Errors != null && res.Errors.Count == 0) res.Errors = null;

            if (u["conflicts"] is JArray cts)
            {
                foreach (var c in cts.OfType<JObject>())
                {
                    res.Conflicts!.Add(new Conflict
                    {
                        Kind = "conflict",
                        Table = c["table"]?.ToString() ?? "",
                        RowKey = c["row_key"]?.ToObject<object>(),
                        Column = c["column"]?.ToString(),
                        Message = c["message"]?.ToString() ?? "",
                        ServerVersion = (long?)c["server_version"],
                        LocalVersion = (long?)c["local_version"],
                    });
                }
            }
            if (res.Conflicts != null && res.Conflicts.Count == 0) res.Conflicts = null;

            return res;
        }

        private static PullResult ParsePull(JObject? data)
        {
            var res = new PullResult
            {
                MaxRowVersion = 0,
                Patches = new List<RowPatch>(),
                MaxByTable = null
            };
            if (data == null) return res;

            var root = data["rows"] as JObject;
            if (root == null) return res;

            res.MaxRowVersion = (long?)root["max_row_version"] ?? 0;
            res.MaxByTable = ParseMaxByTable(root["max_by_table"]);

            if (root["patches"] is JArray pts)
            {
                foreach (var p in pts.OfType<JObject>())
                {
                    var rp = new RowPatch
                    {
                        Table = p["table"]?.ToString() ?? "",
                        RowKey = p["row_key"]?.ToObject<object>() ?? 0,
                        RowVersion = (long?)p["row_version"] ?? 0,
                        Deleted = ParseDeleted(p["deleted"]),
                        Cells = new Dictionary<string, object?>(StringComparer.Ordinal)
                    };

                    if (p["cells"] is JObject cc)
                    {
                        foreach (var prop in cc.Properties())
                            rp.Cells[prop.Name] = prop.Value.Type == JTokenType.Null
                                ? null
                                : prop.Value.ToObject<object?>();
                    }

                    res.Patches!.Add(rp);
                }
            }
            return res;
        }

        private static ServerEvent ParseSub(JObject? data)
        {
            var ev = new ServerEvent
            {
                MaxRowVersion = 0,
                Patches = new List<RowPatch>(),
                MaxByTable = null
            };
            if (data == null) return ev;

            var root = data["events"] as JObject;
            if (root == null && data["events"] is JArray arr && arr.Count > 0)
                root = arr[0] as JObject;
            if (root == null) return ev;

            ev.MaxRowVersion = (long?)root["max_row_version"] ?? 0;
            ev.MaxByTable = ParseMaxByTable(root["max_by_table"]);

            if (root["patches"] is JArray pts)
            {
                foreach (var p in pts.OfType<JObject>())
                {
                    var rp = new RowPatch
                    {
                        Table = p["table"]?.ToString() ?? "",
                        RowKey = p["row_key"]?.ToObject<object>() ?? 0,
                        RowVersion = (long?)p["row_version"] ?? 0,
                        Deleted = ParseDeleted(p["deleted"]),

                        Cells = new Dictionary<string, object?>(StringComparer.Ordinal)
                    };

                    if (p["cells"] is JObject cc)
                    {
                        foreach (var prop in cc.Properties())
                            rp.Cells[prop.Name] = prop.Value.Type == JTokenType.Null
                                ? null
                                : prop.Value.ToObject<object?>();
                    }

                    ev.Patches!.Add(rp);
                }
            }
            return ev;
        }

        private static Dictionary<string, long>? ParseMaxByTable(JToken? tok)
        {
            if (tok == null || tok.Type == JTokenType.Null) return null;
            if (tok is not JObject jo) return null;

            var dict = new Dictionary<string, long>(StringComparer.Ordinal);
            foreach (var p in jo.Properties())
            {
                var name = (p.Name ?? "").Trim();
                if (name.Length == 0) continue;

                long v = 0;
                var val = p.Value;

                if (val == null || val.Type == JTokenType.Null)
                {
                    dict[name] = 0;
                    continue;
                }

                switch (val.Type)
                {
                    case JTokenType.Integer:
                        v = val.Value<long>();
                        break;
                    case JTokenType.String:
                        long.TryParse(val.Value<string>(), out v);
                        break;
                    case JTokenType.Boolean:
                        v = val.Value<bool>() ? 1 : 0;
                        break;
                    case JTokenType.Object:
                        var inner = (JObject)val;
                        if (inner["max_row_version"] != null)
                            v = inner["max_row_version"]!.Value<long>();
                        break;
                }

                dict[name] = Math.Max(0, v);
            }
            return dict.Count == 0 ? null : dict;
        }

        private static bool ParseDeleted(JToken? tok)
        {
            if (tok == null || tok.Type == JTokenType.Null) return false;
            if (tok.Type == JTokenType.Boolean) return (bool)tok!;
            if (tok.Type == JTokenType.Integer) return ((long)tok!) != 0;
            if (tok.Type == JTokenType.String && long.TryParse((string)tok!, out var n)) return n != 0;
            return false;
        }

        private static string MapType(string? kind)
        {
            if (string.IsNullOrWhiteSpace(kind)) return "TEXT";
            var k = kind!.Trim().ToUpperInvariant();
            if (k is "INT" or "INTEGER") return "INTEGER";
            if (k is "REAL" or "FLOAT" or "DOUBLE" or "NUMERIC") return "REAL";
            if (k is "BOOL" or "BOOLEAN") return "INTEGER";
            if (k is "DATE" or "DATETIME" or "TIMESTAMP") return "TEXT";
            if (k is "JSON") return "JSON";
            if (k is "TEXT" or "STRING") return "TEXT";
            return "TEXT";
        }

        // ── 테이블 삭제/리네임 (시트 삭제/리네임과 동기) ─────────────────────
        public async Task<bool> TryDropTable(string table, CancellationToken ct = default)
        {
            var req = new GraphQLRequest { Query = MUT_DROP_TABLE, Variables = new { name = table } };
            try
            {
                var resp = await SendMutationSafeAsync<JObject>(req, ct).ConfigureAwait(false);
                return ParseOkOrBool(resp.Data as JObject, "dropTable", out _);
            }
            catch
            {
                return false;
            }
        }

        public async Task<bool> TryRenameTable(string oldName, string newName, CancellationToken ct = default)
        {
            var req = new GraphQLRequest
            {
                Query = MUT_RENAME_TABLE,
                Variables = new { old = oldName, fresh = newName }
            };
            try
            {
                var resp = await SendMutationSafeAsync<JObject>(req, ct).ConfigureAwait(false);
                return ParseOkOrBool(resp.Data as JObject, "renameTable", out _);
            }
            catch
            {
                return false;
            }
        }

        private static bool ParseOkOrBool(JObject? data, string field, out string? error)
        {
            error = null;
            var node = data?[field];
            if (node == null) return false;

            if (node.Type == JTokenType.Boolean)
                return node.Value<bool>();

            if (node is JObject obj)
            {
                var ok = obj["ok"]?.Value<bool>() ?? false;
                error = obj["error"]?.Value<string>();
                return ok;
            }
            return false;
        }
    }

    // =======================================================================
    // DTOs
    // =======================================================================

    internal sealed class PingQueryResult { public long ping { get; set; } }
    internal sealed class PresenceTouchMutation { public OkResult? presenceTouch { get; set; } }
    internal sealed class OkResult { public bool ok { get; set; } }

    internal readonly record struct EditCell(string Table, object RowKey, string Column, object? Value);

    internal sealed class RowPatch
    {
        public string Table { get; set; } = "";
        public object RowKey { get; set; } = default!;
        public Dictionary<string, object?> Cells { get; set; } = new(StringComparer.Ordinal);
        public long RowVersion { get; set; }
        public bool Deleted { get; set; }
    }

    internal sealed class Conflict
    {
        public string Kind { get; set; } = "conflict";
        public string Table { get; set; } = "";
        public object? RowKey { get; set; }
        public string? Column { get; set; }
        public string Message { get; set; } = "";
        public long? ServerVersion { get; set; }
        public long? LocalVersion { get; set; }

        public static Conflict System(string where, string msg) =>
            new() { Kind = "system", Message = $"[{where}] {msg}" };
    }

    internal sealed class ColumnDef
    {
        public string Name = "";
        public string Kind = "text";
        public bool NotNull = false;
        public string? Check;
    }

    internal sealed class RenameDef
    {
        public string From = "";
        public string To = "";
    }

    internal sealed class AlterDef
    {
        public string Name = "";
        public string? ToType;
        public bool? ToNotNull;
        public string? ToCheck;
    }

    internal sealed class PresenceItem
    {
        public string? nickname { get; set; }
        public string? sheet { get; set; }
        public string? cell { get; set; }
        public long? updated_at { get; set; }
    }

    internal sealed class PresenceResp
    {
        public PresenceItem[]? presence { get; set; }
    }

    public sealed class ColumnInfo
    {
        public string name { get; set; } = "";
        public string? type { get; set; }
        public bool notnull { get; set; }
        public bool pk { get; set; }
    }

    internal sealed class AssignedId
    {
        public string Table { get; set; } = "";
        public string? TempRowKey { get; set; }
        public string NewId { get; set; } = "";
    }

    internal sealed class UpsertResult
    {
        public long MaxRowVersion;
        public Dictionary<string, long>? MaxByTable;   // per-table max_row_version
        public List<string>? Errors;
        public List<Conflict>? Conflicts;
        public List<AssignedId>? Assigned;

        // 🔹 Sync 결과로 내려오는 최신 schema_hash (없으면 null)
        public string? SchemaHash;
    }

    internal sealed class PullResult
    {
        public long MaxRowVersion;
        public Dictionary<string, long>? MaxByTable;   // per-table max_row_version
        public List<RowPatch>? Patches;
    }

    internal sealed class ServerEvent
    {
        public long MaxRowVersion;
        public Dictionary<string, long>? MaxByTable;   // per-table max_row_version
        public List<RowPatch>? Patches;
    }

    // 🔹 locks 쿼리 응답 DTO
    internal sealed class LockDto
    {
        public string? resource_key { get; set; }
        public string? resourceKey { get; set; }
        public string? owner { get; set; }
        public string? by { get; set; }
    }

    internal sealed class LocksResp
    {
        public LockDto[]? locks { get; set; }
    }

    // SyncRows 호출 모드 (Commit/자동저장 공용)
    internal enum SyncMode
    {
        Full,      // 스키마 + 데이터 (Commit 버튼 등)
        DataOnly   // 데이터만 (자동 저장, Recover, UpsertCells/Rows 래핑)
    }


    // 스키마 + 행 변경을 한 번에 보내기 위한 요청 DTO
    internal sealed class SyncRequest
    {
        // 클라이언트가 마지막으로 본 서버 스키마 해시(meta.schema_hash)
        public string BaseSchemaHash { get; set; } = string.Empty;

        // 엑셀 헤더를 기반으로 만든 "원하는 스키마"
        //   예) { table:"items", columns:[{ name:"id", type:"INTEGER", pk:true }, ...] }
        // GraphQLJSON 으로 그대로 직렬화되므로 형식은 자유롭게 설계 가능
        public object? DesiredSchema { get; set; }

        // 행 변경 목록
        public List<SyncRowChange> RowChanges { get; } = new();

        // Sync 호출 모드 (기본: Full)
        public SyncMode Mode { get; set; } = SyncMode.Full;


        public SyncRequest Add(string table, string rowKey, string column, object? value)
        {
            table = table?.Trim() ?? "";
            rowKey = rowKey?.Trim() ?? "";
            column = column?.Trim() ?? "";

            if (string.IsNullOrWhiteSpace(table) ||
                string.IsNullOrWhiteSpace(column))
                return this;

            // (table,rowKey) 기준으로 rowChanges 그룹핑
            var key = (Table: table, RowKey: rowKey);

            var ch = RowChanges.FirstOrDefault(
                rc => rc.Table == key.Table && rc.RowKey == key.RowKey);

            if (ch == null)
            {
                ch = new SyncRowChange
                {
                    Table = key.Table,
                    RowKey = key.RowKey,
                    Deleted = false,
                    Cells = new Dictionary<string, object?>(StringComparer.Ordinal)
                };
                RowChanges.Add(ch);
            }

            ch.Cells[column] = value;
            return this;
        }

        public SyncRequest Add(string table, Dictionary<string, object?> row)
        {
            if (row == null) return this;

            table = table?.Trim() ?? "";

            // PK = "id" 가정 (Recover 등 기존 UpsertRows 규칙)
            string rowKey = "";
            if (row.TryGetValue("id", out var idVal) && idVal != null)
            {
                rowKey = ValueToString(idVal) ?? "";
            }

            var ch = new SyncRowChange
            {
                Table = table,
                RowKey = rowKey,
                Deleted = false,
                Cells = new Dictionary<string, object?>(StringComparer.Ordinal)
            };

            foreach (var kv in row)
            {
                if (string.Equals(kv.Key, "id", StringComparison.OrdinalIgnoreCase))
                    continue;

                ch.Cells[kv.Key] = kv.Value;
            }

            if (ch.Cells.Count > 0)
                RowChanges.Add(ch);

            return this;
        }



        public static SyncRequest From(IEnumerable<EditCell> cells)
        {
            var req = new SyncRequest
            {
                BaseSchemaHash = string.Empty,
                DesiredSchema = null,
                Mode = SyncMode.DataOnly,
            };

            if (cells == null)
                return req;

            foreach (var c in cells)
            {
                if (c.Table == null || c.Column == null)
                    continue;

                req.Add(
                    c.Table ?? "",
                    ValueToString(c.RowKey) ?? "",
                    c.Column ?? "",
                    c.Value
                );
            }

            return req;
        }


        public static SyncRequest From(string table, IEnumerable<Dictionary<string, object?>> rows)
        {
            var req = new SyncRequest
            {
                BaseSchemaHash = string.Empty,
                DesiredSchema = null,
                Mode = SyncMode.DataOnly
            };

            if (rows == null)
                return req;

            foreach (var row in rows)
                req.Add(table, row);

            return req;
        }


        // 🔸 5) 모드 전환
        public SyncRequest AsFull()
        {
            Mode = SyncMode.Full;
            return this;
        }

        public SyncRequest AsDataOnly()
        {
            Mode = SyncMode.DataOnly;
            return this;
        }
    }

    internal sealed class SyncRowChange
    {
        public string Table { get; set; } = string.Empty;
        public string RowKey { get; set; } = string.Empty;
        public bool Deleted { get; set; }

        // 컬럼명 → 값 (C# 측에서는 object, 전송 시에는 ValueToString 으로 정규화)
        public Dictionary<string, object?> Cells { get; set; } = new(StringComparer.Ordinal);
    }
}
