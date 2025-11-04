// XqlSync.cs  (pending/재큐/스냅샷 안정화 + 자동부트스트랩 통합판 + per-table 버전 영속 + UI-무변경 최적화)
// - 배치 전송 경합 차단(_pendingKeys)
// - 스냅샷 적용시 헤더명→열 인덱스 매핑으로 정확 기입
// - 성공시에만 LRU 갱신, 실패/예외는 전량 재큐
// - PK(id) 클라이언트 편집 무시
// - 시작/타이머/구독 이벤트의 자동 Pull도 항상 PullSince(…)=부트스트랩 경로 공유
// - 새 시트 자동 헤더 설치 금지(서버 스키마 없고 allowCreate=false면 UI 미변경)
// - per-table MaxRowVersion을 .xql_state에 JSON으로 저장/복구(전원 재시작 후에도 유지)
// - 🔥 버전 게이팅: per-table max_row_version이 증가하지 않으면 UI에 일절 접근하지 않음(UI 이름편집 강제완료 버그 차단)

using ExcelDna.Integration;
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
using Microsoft.Office.Interop.Excel;
using static XQLite.AddIn.XqlCommon;

namespace XQLite.AddIn
{
    internal sealed class XqlSync : IDisposable
    {
        // ========= Public (필드/속성/이벤트/생명주기/API) =========

        public bool IsPulling => System.Threading.Volatile.Read(ref _pulling) == 1;

        /// <summary>Pull 시작/종료 알림(true=start, false=end)</summary>
        public event Action<bool>? PullStateChanged;

        public long MaxRowVersion => Interlocked.Read(ref _maxRowVersionGlobal);

        public XqlSync(IXqlBackend backend, XqlSheet sheet, int pushIntervalMs = 2000, int pullIntervalMs = 10000)
        {
            _sheet = sheet ?? throw new ArgumentNullException(nameof(sheet));
            _backend = backend ?? throw new ArgumentNullException(nameof(backend));

            _pushIntervalMs = Math.Max(250, pushIntervalMs);
            _pullIntervalMs = Math.Max(1000, pullIntervalMs);

            _pushTimer = new Timer(_ => FlushUpserts(), null, Timeout.Infinite, Timeout.Infinite);
            _pullTimer = new Timer(_ => Pull(), null, Timeout.Infinite, Timeout.Infinite);
        }

        public void Start()
        {
            if (_disposed || _started) return;
            _started = true;

            _cts = new CancellationTokenSource();

            // 구독 시작 — 서버가 per-table 패치/버전도 보낼 수 있음(선택)
            _backend.StartSubscription(OnServerEvent, MaxRowVersion);

            _pushTimer.Change(_pushIntervalMs, _pushIntervalMs);
            _pullTimer.Change(_pullIntervalMs, _pullIntervalMs);

            // 시작 직후 1회: 안정화 버퍼 후 부트스트랩 공유 경로
            _ = Task.Run(async () =>
            {
                try
                {
                    await Task.Delay(200).ConfigureAwait(false);
                    await PullSince(0).ConfigureAwait(false);
                }
                catch { /* ignore */ }
            });
        }

        public void Stop()
        {
            if (!_started) return;
            _started = false;

            try { _cts.Cancel(); } catch { }

            try { _pushTimer.Change(Timeout.Infinite, Timeout.Infinite); } catch { }
            try { _pullTimer.Change(Timeout.Infinite, Timeout.Infinite); } catch { }

            try { _backend.StopSubscription(); } catch { }
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            try { Stop(); } catch { }
            try { _pushTimer.Dispose(); } catch { }
            try { _pullTimer.Dispose(); } catch { }
            try { _cts.Dispose(); } catch { }
        }

        /// <summary>사용자 편집 enqueue(동일 값 연속 전송 방지). id는 클라이언트 편집 무시.</summary>
        public void EnqueueIfChanged(string table, string rowKey, string column, object? value)
        {
            // 🔒 내부 관리 시트/테이블 패스(.xql_* 등)
            if (string.IsNullOrWhiteSpace(table) || table.StartsWith(".", StringComparison.Ordinal)) return;

            if (!string.IsNullOrEmpty(column) && column.Equals("id", StringComparison.OrdinalIgnoreCase))
                return; // PK는 서버 관리

            var e = new EditCell(Table: table, RowKey: rowKey, Column: column, Value: value);
            var k = Key(e);
            var norm = XqlCommon.Canonicalize(value);
            if (IsSameAsLast(k, norm)) return; // 직전 성공 값과 같으면 전송 불필요

            _outbox.Enqueue(e);
        }

        public bool TryDequeueConflict(out Conflict c) => _conflicts.TryDequeue(out c);

        /// <summary>워크북 열릴 때 1회 상태 로드(.xql_state K/V 포함)</summary>
        public void InitPersistentState(string workbookFullName, string? project = null)
        {
            _workbookFullName = workbookFullName;

            // 🔧 PATCH #1: 워크북/프로젝트 전환 시 이전 테이블별 버전 잔여치 제거
            _maxRowVersionByTable.Clear();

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

            // 워크북 K/V 읽기 (UI 스레드)
            Dictionary<string, string> loaded;
            try
            {
                loaded = OnExcelThreadAsync(() =>
                {
                    using var appW = SmartCom<Excel.Application>.Wrap((Excel.Application)ExcelDnaUtil.Application);
                    if (appW.Value == null) return new Dictionary<string, string>(StringComparer.Ordinal);

                    Dictionary<string, string> kv = new(StringComparer.Ordinal);
                    _ = XqlCommon.WithWorkbook(appW.Value, workbookFullName, wb =>
                    {
                        kv = XqlSheet.StateReadAll(wb);
                        return 0;
                    });
                    return kv;
                }).GetAwaiter().GetResult();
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

            // per-table max_row_version 복구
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
                catch { /* ignore corrupt */ }
            }
            else
            {
                // 하위호환: 전역값만 있었다면 글로벌만 반영
                Interlocked.Exchange(ref _maxRowVersionGlobal, Math.Max(_maxRowVersionGlobal, _state.LastMaxRowVersion));
            }

            _forceFullPull = XqlConfig.AlwaysFullPullOnStartup;
            _state.LastSessionId = Guid.NewGuid().ToString("N");
            PersistState();

            if (XqlConfig.FullPullWhenSchemaChanged)
            {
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
            }
        }

        public void FlushUpsertsNow() => _ = FlushUpsertsNow(false);

        /// <summary>
        /// Pull(증분/부트스트랩 공유 경로). 새 시트면 헤더/데이터 일절 건드리지 않음.
        /// </summary>
        public async Task PullSince(long? sinceOverride = null)
        {
            if (XqlCommon.NowMs() < _pullBackoffUntilMs) return;
            if (Interlocked.Exchange(ref _pulling, 1) == 1) return;

            PullStateChanged?.Invoke(true);
            if (!await _pullSem.WaitAsync(0).ConfigureAwait(false))
            {
                Interlocked.Exchange(ref _pulling, 0);
                PullStateChanged?.Invoke(false);
                return;
            }

            try
            {
                var since = sinceOverride ?? (_forceFullPull ? 0 : MaxRowVersion);

                // ───────────────────── ① 증분: UI 접근 전에 서버 결과로 먼저 판정
                if (since > 0)
                {
                    PullResult? pr = null;
                    try
                    {
                        pr = await _backend.PullRows(since, _cts.Token).ConfigureAwait(false);
                    }
                    catch (OperationCanceledException) { return; }

                    // per-table 증가가 없고, 패치도 없으면 완전 노-옵(UI 불접근)
                    if (!HasAnyTableAdvanced(pr?.MaxByTable) && (pr?.Patches?.Count ?? 0) == 0)
                    {
                        // ★ 추가: 증분이어도 현재 활성 시트가 부트스트랩 필요하면 원샷 부트스트랩 수행
                        try
                        {
                            var ui2 = await OnExcelThreadAsync(() =>
                            {
                                var app2 = ExcelDnaUtil.Application as Excel.Application;
                                using var wsW2 = SmartCom<Excel.Worksheet>.Wrap(app2?.ActiveSheet);
                                if (wsW2?.Value == null)
                                    return (needs: false, sheetName: "", table: "", key: "");

                                var sm2 = _sheet.GetOrCreateSheet(wsW2.Value.Name);
                                var table2 = string.IsNullOrWhiteSpace(sm2.TableName) ? wsW2.Value.Name : sm2.TableName!;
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
                        catch { /* ignore and proceed with version update */ }

                        // 그래도 MaxRowVersion/MaxByTable은 동기화
                        UpdateVersions(ref _maxRowVersionGlobal, _maxRowVersionByTable, pr?.MaxRowVersion, pr?.MaxByTable);

                        _pullErr = 0; _pullBackoffUntilMs = 0;
                        _state.LastMaxRowVersion = MaxRowVersion; PersistState();
                        return; // ✅ UI를 건드리지 않고(또는 부트스트랩 완료 후) 끝
                    }

                    // 실제로 진전 있는 테이블만 패치 적용
                    var filtered = FilterPatchesByTableVersion(pr?.Patches, pr?.MaxByTable, _maxRowVersionByTable);
                    if (filtered is { Count: > 0 })
                        XqlSheetView.ApplyPlanAndPatches(null, filtered);

                    UpdateVersions(ref _maxRowVersionGlobal, _maxRowVersionByTable, pr?.MaxRowVersion, pr?.MaxByTable);

                    _pullErr = 0; _pullBackoffUntilMs = 0;
                    _state.LastMaxRowVersion = MaxRowVersion; PersistState();
                    return;
                }

                // ───────────────────── ② 부트스트랩(full pull): 여기서만 UI 스냅샷 접근
                var ui = await OnExcelThreadAsync(() =>
                {
                    var app = ExcelDnaUtil.Application as Excel.Application;
                    using var wsW = SmartCom<Excel.Worksheet>.Wrap(app?.ActiveSheet);
                    if (wsW?.Value == null) return (needs: false, sheetName: "", table: "", key: "", managed: false);

                    var sm = _sheet.GetOrCreateSheet(wsW.Value.Name);
                    var table = string.IsNullOrWhiteSpace(sm.TableName) ? wsW.Value.Name : sm.TableName!;
                    var key = string.IsNullOrWhiteSpace(sm.KeyColumn) ? "id" : sm.KeyColumn!;
                    bool needs = XqlSheet.NeedsBootstrap(wsW.Value);

                    // “관리중인지” = 헤더 마커가 있거나, 실헤더가 존재(기본 A/B/C…아님)
                    bool managed = XqlSheet.TryGetHeaderMarker(wsW.Value, out _);
                    if (!managed)
                    {
                        var (hdr, names0) = XqlSheet.GetHeaderAndNames(wsW.Value);
                        managed = hdr != null && (names0?.Count ?? 0) > 0 && !XqlSheet.IsFallbackLetterHeader(hdr);
                    }

                    return (needs: needs, sheetName: wsW.Value.Name, table, key, managed);
                }).ConfigureAwait(false);

                // 새 시트면 헤더를 쓰지 않음(allowCreate:false, 서버 스키마 없으면 null)
                var hdrInfo = await EnsureHeaderFromServerAsync(ui.sheetName, ui.table, ui.key, allowCreate: false)
                                      .ConfigureAwait(false);
                if (hdrInfo != null)
                {
                    var (header, serverTable) = hdrInfo.Value;

                    var snap = await _backend.FetchRowsSnapshot(serverTable, _cts.Token).ConfigureAwait(false);
                    await ApplySnapshotToSheetAsync(ui.sheetName, serverTable, header, snap).ConfigureAwait(false);

                    // 🔧 PATCH #2: 스냅샷 직후 버전 동기화(경량 PullRows(0)) — 패치는 적용하지 않고 버전만 흡수
                    try
                    {
                        var pr0 = await _backend.PullRows(0, _cts.Token).ConfigureAwait(false);

                        if (pr0?.MaxRowVersion > 0)
                            InterlockedMax(ref _maxRowVersionGlobal, pr0.MaxRowVersion);

                        if (pr0?.MaxByTable is { Count: > 0 })
                        {
                            foreach (var kv in pr0.MaxByTable)
                                _maxRowVersionByTable.AddOrUpdate(kv.Key, kv.Value, (_, __) => Math.Max(__, kv.Value));

                            var maxAmongTables = _maxRowVersionByTable.Count > 0 ? _maxRowVersionByTable.Values.Max() : 0;
                            if (maxAmongTables > 0)
                                InterlockedMax(ref _maxRowVersionGlobal, maxAmongTables);
                        }

                        _state.LastMaxRowVersion = MaxRowVersion;
                        PersistState();
                    }
                    catch { /* 네트워크 이슈는 무시, 다음 주기에서 보정 */ }

                    XqlSheetView.InvalidateHeaderCache(ui.sheetName);
                    _pullErr = 0;
                    _forceFullPull = false;
                    return;
                }
                // header == null → UI 미변경(새 시트 그대로 둠)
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
            }
        }

        // ========= Private =========

        // ----- 내부 상태/필드 -----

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

        private readonly ConcurrentQueue<EditCell> _outbox = new();
        private readonly ConcurrentDictionary<string, byte> _pendingKeys = new(StringComparer.Ordinal);

        private readonly SemaphoreSlim _pushSem = new(1, 1);
        private readonly SemaphoreSlim _pullSem = new(1, 1);
        private int _pulling; // 0/1

        private long _pullBackoffUntilMs;
        private int _pullErr;

        private long _maxRowVersionGlobal;
        private readonly ConcurrentDictionary<string, long> _maxRowVersionByTable = new(StringComparer.Ordinal);

        private readonly Timer _pushTimer;
        private readonly Timer _pullTimer;

        private volatile bool _started;
        private volatile bool _disposed;

        private const int UPSERT_CHUNK = 512;    // 1회 전송 셀 수
        private const int UPSERT_SLICE_MS = 250; // 한번에 잡는 시간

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

        // ----- 내부 유틸/헬퍼 -----

        private static string Key(EditCell e) => $"{e.Table}\n{XqlCommon.ValueToString(e.RowKey)}\n{e.Column}";
        private static string Key(string table, object rowKey, string column) => $"{table}\n{XqlCommon.ValueToString(rowKey)}\n{column}";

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

        // LRU 래퍼(가독성)
        private bool TryGetLastSentValue(string key, out string? val)
        {
            if (_lastPushedLru.TryGetValue(key, out var ent)) { val = ent.val; return true; }
            val = null; return false;
        }
        private void SetLastSentValue(string key, string? val) => RememberPushed(key, val);

        private void PersistState()
        {
            try
            {
                if (_workbookFullName == null) return;

                // per-table 버전 직렬화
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
                    using var appW = SmartCom<Excel.Application>.Wrap((Excel.Application)ExcelDnaUtil.Application);
                    if (appW.Value == null) return 0;

                    _ = XqlCommon.WithWorkbook(appW.Value, _workbookFullName, wb =>
                    {
                        XqlSheet.StateSetMany(wb, kv);
                        return 0;
                    });
                    return 0;
                });
            }
            catch { }
        }

        private void FlushUpserts()
        {
            if (!_started || _disposed) return;

            try
            {
                if (!_pushSem.Wait(0)) return;
                _ = Task.Run(async () =>
                {
                    try { await FlushUpsertsCore(); }
                    catch (Exception ex) { PushConflict(Conflict.System("upsert.core", ex.Message)); }
                    finally { _pushSem.Release(); }
                });
            }
            catch (Exception ex)
            {
                PushConflict(Conflict.System("flush", ex.Message));
            }
        }

        private void PushConflict(Conflict c)
        {
            _conflicts.Enqueue(c);
            while (_conflicts.Count > CONFLICT_MAX) _conflicts.TryDequeue(out _);
        }

        private void Pull()
        {
            _ = PullCore();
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

        // ===== 단일 파이프라인: 한 번에 디듀프/스킵/전송/사후처리 =====
        private async Task<int> ProcessPendingEditsOnce(int maxBatch)
        {
            // 1) 큐에서 뽑기
            var pulled = new List<EditCell>(Math.Min(maxBatch * 2, 4096));
            for (int i = 0; i < maxBatch && _outbox.TryDequeue(out var e); i++)
                pulled.Add(e);
            if (pulled.Count == 0) return 0;

            // 2) 전송중 키는 보류 재큐, 키별 최신값만 남김
            var sendMap = new Dictionary<string, EditCell>(pulled.Count, StringComparer.Ordinal);
            var defer = new List<EditCell>(pulled.Count);
            foreach (var e in pulled)
            {
                var key = Key(e);
                if (_pendingKeys.ContainsKey(key)) { defer.Add(e); continue; }
                sendMap[key] = e; // 최신값 우선
            }
            foreach (var d in defer) _outbox.Enqueue(d);

            // 3) “직전 성공 값”과 동일하면 스킵(정규화 값 기준)
            var toSend = new List<EditCell>(sendMap.Count);
            foreach (var kv in sendMap)
            {
                var e = kv.Value;
                var norm = XqlCommon.Canonicalize(e.Value);
                if (TryGetLastSentValue(kv.Key, out var last) && last == norm) continue;
                toSend.Add(new EditCell(e.Table, e.RowKey, e.Column, e.Value));
            }
            if (toSend.Count == 0) return 0;

            // 4) pending 마킹
            foreach (var e in toSend) _pendingKeys.TryAdd(Key(e), 1);

            UpsertResult? resp = null;
            bool success = false;

            try
            {
                resp = await _backend.UpsertCells(toSend, _cts.Token).ConfigureAwait(false);

                // 에러/컨플릭트는 충돌큐 적재
                if (resp?.Errors is { Count: > 0 })
                    foreach (var err in resp.Errors) PushConflict(Conflict.System("upsert", err));
                if (resp?.Conflicts is { Count: > 0 })
                    foreach (var cf in resp.Conflicts) PushConflict(cf);

                success = !((resp?.Errors?.Count ?? 0) > 0 || (resp?.Conflicts?.Count ?? 0) > 0);

                // 버전 갱신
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
                // 전체 재큐
                foreach (var e in toSend) _outbox.Enqueue(e);
                return 0;
            }
            catch (Exception ex)
            {
                foreach (var e in toSend) _outbox.Enqueue(e);
                PushConflict(Conflict.System("upsert.core", ex.Message));
                success = false;
            }
            finally
            {
                foreach (var e in toSend) _pendingKeys.TryRemove(Key(e), out _);
            }

            if (!success)
            {
                // 실패시 이미 재큐 완료
                return 0;
            }

            // 5) 성공: “직전 성공 값” 기억(LRU)
            foreach (var e in toSend)
                SetLastSentValue(Key(e), XqlCommon.Canonicalize(e.Value));

            // 상태 저장(간헐)
            PersistState();

            return toSend.Count;
        }

        private async Task FlushUpsertsCore()
        {
            try
            {
                if (_outbox.IsEmpty) return;

                long deadline = XqlCommon.NowMs() + UPSERT_SLICE_MS;
                do
                {
                    var pushed = await ProcessPendingEditsOnce(UPSERT_CHUNK).ConfigureAwait(false);
                    if (pushed == 0) break;
                }
                while (!_outbox.IsEmpty && XqlCommon.NowMs() < deadline);
            }
            catch (Exception ex)
            {
                PushConflict(Conflict.System("upsert.core.outer", ex.Message));
            }
        }

        private void OnServerEvent(ServerEvent ev)
        {
            try
            {
                var before = MaxRowVersion;

                // 먼저 버전/진전만 판단 — 진전이 없으면 UI 건드리지 않음
                bool advanced = HasAnyTableAdvanced(ev.MaxByTable) || (ev.MaxRowVersion > before);
                if (advanced)
                {
                    _ = Task.Run(async () =>
                    {
                        try
                        {
                            bool needs = await OnExcelThreadAsync(() =>
                            {
                                var app = ExcelDnaUtil.Application as Excel.Application;
                                using var wsW = SmartCom<Excel.Worksheet>.Wrap(app?.ActiveSheet);
                                return wsW?.Value != null && XqlSheet.NeedsBootstrap(wsW.Value);
                            }).ConfigureAwait(false);

                            if (needs)
                            {
                                await PullSince(0).ConfigureAwait(false);
                            }
                            else
                            {
                                var filtered = FilterPatchesByTableVersion(ev.Patches, ev.MaxByTable, _maxRowVersionByTable);
                                if (filtered is { Count: > 0 })
                                    XqlSheetView.ApplyPlanAndPatches(null, filtered);
                            }
                        }
                        catch (Exception ex) { PushConflict(Conflict.System("subscription", ex.Message)); }
                    });
                }

                // 버전 갱신(전역 + per-table 선택적)
                if (ev.MaxRowVersion > 0)
                    InterlockedMax(ref _maxRowVersionGlobal, ev.MaxRowVersion);

                if (ev.MaxByTable is { Count: > 0 })
                {
                    foreach (var kv in ev.MaxByTable)
                        _maxRowVersionByTable.AddOrUpdate(kv.Key, kv.Value, (_, __) => Math.Max(__, kv.Value));

                    var maxAmongTables = _maxRowVersionByTable.Count > 0 ? _maxRowVersionByTable.Values.Max() : 0;
                    if (maxAmongTables > 0)
                        InterlockedMax(ref _maxRowVersionGlobal, maxAmongTables);
                }

                // 큰 점프면 백그라운드 Pull
                if (ev.MaxRowVersion > before + 1)
                {
#pragma warning disable CS4014
                    PullSince(before);
#pragma warning restore CS4014
                }

                // 상태 저장(간헐)
                PersistState();
            }
            catch (Exception ex)
            {
                PushConflict(Conflict.System("subscription", ex.Message));
            }
        }

        internal static void UpdateVersions(
            ref long globalMax,
            System.Collections.Concurrent.ConcurrentDictionary<string, long> perTable,
            long? incomingGlobal,
            IReadOnlyDictionary<string, long>? incomingByTable)
        {
            try
            {
                if (incomingByTable is { Count: > 0 })
                {
                    foreach (var kv in incomingByTable)
                        perTable.AddOrUpdate(kv.Key, kv.Value, (_, oldv) => Math.Max(oldv, kv.Value));
                }

                // 전역 후보 = (기존 globalMax, incomingGlobal, perTable.Values.Max()) 중 최댓값
                long maxAmongTables = 0;
                try { if (perTable.Count > 0) maxAmongTables = perTable.Values.Max(); } catch { }

                long best = Math.Max(globalMax, Math.Max(incomingGlobal ?? 0, maxAmongTables));
                if (best > globalMax)
                {
                    long cur;
                    do
                    {
                        cur = System.Threading.Volatile.Read(ref globalMax);
                        if (best <= cur) break;
                    }
                    while (System.Threading.Interlocked.CompareExchange(ref globalMax, best, cur) != cur);
                }
            }
            catch { /* 무음 */ }
        }

        // ----- 배치 빌드/재큐 -----
        private static void Requeue(ConcurrentQueue<EditCell> q, List<EditCell> items)
        {
            foreach (var e in items)
                q.Enqueue(e);
        }

        // ----- Excel UI 작업들 -----

        /// <summary>
        /// 서버 스키마로 헤더 보장: 서버 스키마가 없고 allowCreate=false면 UI에 아무것도 쓰지 않고 null 반환.
        /// allowCreate=true이고 생성 성공/기존 스키마가 있으면 헤더를 시트에 씀.
        /// 성공 시 (헤더, 실제사용서버테이블명)를 반환.
        /// </summary>
        private async Task<(List<string> Header, string ServerTable)?> EnsureHeaderFromServerAsync(string sheetName, string table, string key, bool allowCreate)
        {
            async Task<(List<string> Header, string ServerTable)?> TryOneAsync(string serverTableName)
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
                    var app = ExcelDnaUtil.Application as Excel.Application;
                    using var wsW = SmartCom<Excel.Worksheet>.Wrap(
                        XqlSheet.FindWorksheetByTable(app!, serverTableName, out _) ?? XqlSheet.FindWorksheet(app!, sheetName));
                    if (wsW?.Value == null) return 0;

                    var (hdrRange, names0) = XqlSheet.GetHeaderAndNames(wsW.Value);
                    using var hdr = SmartCom<Excel.Range>.Wrap(hdrRange ?? XqlSheet.GetHeaderRange(wsW.Value));
                    if (hdr?.Value == null) return 0;

                    bool same = names0.Count == ordered.Count &&
                                names0.Zip(ordered, (a, b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase)).All(x => x);
                    if (same) return 0;

                    for (int i = 0; i < ordered.Count; i++)
                    {
                        using var c = SmartCom<Excel.Range>.Acquire(
                            () => (Excel.Range)wsW.Value.Cells[hdr.Value.Row, hdr.Value.Column + i]);
                        try { if (c?.Value != null) c.Value!.Value2 = ordered[i]; } catch { }
                    }
                    for (int j = ordered.Count; j < Math.Max(ordered.Count, names0.Count); j++)
                    {
                        using var c = SmartCom<Excel.Range>.Acquire(
                            () => (Excel.Range)wsW.Value.Cells[hdr.Value.Row, hdr.Value.Column + j]);
                        try { if (c?.Value != null) c.Value!.Value2 = ""; } catch { }
                    }
                    return 0;
                }).ConfigureAwait(false);

                _sheet.EnsureColumns(sheetName, ordered);
                return (ordered, serverTableName);
            }

            // 1차: 지정된 table로 시도
            var hit = await TryOneAsync(table).ConfigureAwait(false);
            if (hit != null) return hit;

            // 2차: 시트 이름으로 재시도 (시트명 변경 등으로 서버 테이블명이 다를 수 있음)
            if (!string.Equals(sheetName, table, StringComparison.OrdinalIgnoreCase))
            {
                hit = await TryOneAsync(sheetName).ConfigureAwait(false);
                if (hit != null) return hit;
            }

            return null;
        }

        /// <summary>스냅샷을 시트에 기록(헤더는 이미 확정되었다고 가정)</summary>
        private async Task ApplySnapshotToSheetAsync(string sheetName, string table, List<string> header, List<RowPatch> rows)
        {
            rows ??= new List<RowPatch>();

            await OnExcelThreadAsync(() =>
            {
                var app = ExcelDnaUtil.Application as Excel.Application;
                using var wsW = SmartCom<Excel.Worksheet>.Wrap(
                    XqlSheet.FindWorksheetByTable(app!, table, out _) ?? XqlSheet.FindWorksheet(app!, sheetName));
                if (wsW?.Value == null) return 0;

                var (hdrRange, _) = XqlSheet.GetHeaderAndNames(wsW.Value);
                using var hdr = SmartCom<Excel.Range>.Wrap(hdrRange ?? XqlSheet.GetHeaderRange(wsW.Value));
                if (hdr?.Value == null) return 0;

                int firstDataRow = hdr.Value.Row + 1;
                int colCount = Math.Max(1, header.Count);
                int firstColAbs = hdr.Value.Column;
                int lastColAbs = firstColAbs + colCount - 1;

                // 지울 범위 산출 (ListObject 우선, 없으면 각 열 End[xlUp])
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
                                using var lastCell = SmartCom<Excel.Range>.Acquire(
                                    () => (Excel.Range)wsW.Value.Cells[wsW.Value.Rows.Count, absCol]);
                                if (lastCell?.Value == null) continue;

                                using var hit2 = SmartCom<Excel.Range>.Acquire(
                                    () => (Excel.Range)lastCell.Value.End[Excel.XlDirection.xlUp]);
                                if (hit2?.Value == null) continue;

                                if (hit2.Value.Row >= firstDataRow && hit2.Value.Row > lastData)
                                    lastData = hit2.Value.Row;
                            }
                            catch { /* per col skip */ }
                        }

                        if (lastData < firstDataRow)
                        {
                            try
                            {
                                using var used = SmartCom<Excel.Range>.Wrap(wsW.Value.UsedRange);
                                try { _ = used?.Value?.Address[true, true, Excel.XlReferenceStyle.xlA1, false]; } catch { }
                                int usedLast = (used?.Value?.Row ?? 1) + (used?.Value?.Rows.Count ?? 1) - 1;
                                if (usedLast >= firstDataRow) lastData = usedLast;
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
                    try { clearRange.ClearContents(); }
                    catch { try { clearRange.Value2 = null; } catch { } }
                }

                // 열 이름 → 인덱스 맵
                var idx = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < header.Count; i++) idx[header[i]] = i;

                // 스냅샷 써넣기
                int r = firstDataRow;
                foreach (var p in rows)
                {
                    object? id = p.RowKey;
                    if (id == null && p.Cells.TryGetValue("id", out var id2)) id = id2;

                    if (id != null && idx.TryGetValue("id", out int idCol0))
                    {
                        using var c = SmartCom<Excel.Range>.Acquire(
                            () => (Excel.Range)wsW.Value.Cells[r, firstColAbs + idCol0]);
                        try { if (c?.Value != null) c.Value!.Value2 = id; } catch { }
                    }

                    foreach (var kv in p.Cells)
                    {
                        if (!idx.TryGetValue(kv.Key, out int ci)) continue;
                        using var c = SmartCom<Excel.Range>.Acquire(
                            () => (Excel.Range)wsW.Value.Cells[r, firstColAbs + ci]);
                        try { if (c?.Value != null) c.Value!.Value2 = kv.Value is null ? null : kv.Value; } catch { }
                    }
                    r++;
                }

                // 헤더 UI/마커/매핑
                if (hdr.Value != null)
                {
                    var sm = _sheet.GetOrCreateSheet(wsW.Value.Name);
                    XqlSheetView.ApplyHeaderUi(wsW.Value, hdr.Value, sm, withValidation: true);
                    XqlSheet.SetHeaderMarker(wsW.Value, hdr.Value);
                    XqlSheetView.RegisterTableSheet(table, wsW.Value.Name);
                }
                return 0;
            }).ConfigureAwait(false);
        }

        // ----- 보조 구현 -----

        public async Task FlushUpsertsNow(bool force = false)
        {
            if (_disposed) return;
            if (!force && (!_started)) return;

            if (!_pushSem.Wait(0)) return;
            try { await FlushUpsertsCore().ConfigureAwait(false); }
            finally { _pushSem.Release(); }
        }

        private Task ApplyIncrementalPatches(PullResult pr)
        {
            var filtered = FilterPatchesByTableVersion(pr?.Patches, pr?.MaxByTable, _maxRowVersionByTable);
            if (filtered is { Count: > 0 })
                XqlSheetView.ApplyPlanAndPatches(null, filtered);
            return Task.CompletedTask;
        }

        // --- 버전 게이팅 유틸리티 ------------------------------------------

        // per-table MaxByTable을 보고 "이번에 실제로 새로 온 테이블이 있는지" 판정
        private bool HasAnyTableAdvanced(IReadOnlyDictionary<string, long>? incoming)
        {
            if (incoming == null || incoming.Count == 0) return false;
            foreach (var kv in incoming)
            {
                var local = _maxRowVersionByTable.TryGetValue(kv.Key, out var cur) ? cur : 0;
                if (kv.Value > local) return true;
            }
            return false;
        }

        // PullResult/ServerEvent에서 "실제 진전이 있는 테이블"의 패치만 통과
        private static IReadOnlyList<RowPatch>? FilterPatchesByTableVersion(
            IReadOnlyList<RowPatch>? patches,
            IReadOnlyDictionary<string, long>? incomingMaxByTable,
            ConcurrentDictionary<string, long> localMaxByTable)
        {
            if (patches == null || patches.Count == 0) return patches;
            if (incomingMaxByTable == null || incomingMaxByTable.Count == 0) return patches;

            var keep = new List<RowPatch>(patches.Count);
            foreach (var g in patches.GroupBy(p => p.Table ?? "", StringComparer.Ordinal))
            {
                var tbl = g.Key;
                var incoming = incomingMaxByTable.TryGetValue(tbl, out var v) ? v : 0;
                var local = localMaxByTable.TryGetValue(tbl, out var cur) ? cur : 0;
                if (incoming > local) keep.AddRange(g); // 진짜 새 것만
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
