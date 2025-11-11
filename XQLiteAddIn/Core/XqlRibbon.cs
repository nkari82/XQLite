// XqlRibbon.cs (EnsureStateSheet 레거시 제거, 커스텀프로퍼티 기반 로컬상태 판단 + 이벤트 강참조)
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using System;
using System.Linq;
using System.Threading; // Interlocked / Volatile
using System.Threading.Tasks;
using System.Windows.Forms;
using static XQLite.AddIn.IXqlBackend;
using Excel = Microsoft.Office.Interop.Excel;
using static XQLite.AddIn.XqlCommon;

namespace XQLite.AddIn
{
    public sealed class XqlRibbon : ExcelRibbon
    {
        private IRibbonUI? _ribbon;

        // Commit 가드 상태 (서버에 동일 테이블 존재 && 이 워크북이 '처음'이면 Commit 잠금)
        private volatile bool _blockCommit;     // true면 Commit 비활성화
        private long _blockCheckedMs;           // 마지막 점검 시각(ms) - Interlocked로 접근
        private readonly object _blockSync = new();

        // ── Excel.Application 이벤트 강참조(연결점 끊김 방지)
        private Excel.AppEvents_SheetActivateEventHandler? _ehSheetActivate;
        private Excel.AppEvents_WorkbookNewSheetEventHandler? _ehWorkbookNewSheet;

        // ───────────────────────── Ribbon XML ─────────────────────────
        public override string GetCustomUI(string ribbonId) => @"
<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui' onLoad='OnRibbonLoad'>
  <ribbon>
    <tabs>
      <tab id='tabXQL' label='XQLite' insertAfterMso='TabHome'>

        <!-- 설정 -->
        <group id='grpConfig' label='설정'>
          <button id='btnConfig' label='환경설정' size='large'
                  onAction='OnConfig' imageMso='PropertySheet'
                  screentip='환경설정'
                  supertip='서버 주소, 계정, 디바운스/풀 주기 등 XQLite 전역 설정을 관리합니다.'/>
        </group>

        <!-- 동기화 -->
        <group id='grpSync' label='동기화'>
          <button id='btnPull' label='풀'
                  onAction='OnPull' imageMso='Refresh'
                  getEnabled='Pull_GetEnabled'
                  screentip='풀'
                  supertip='서버의 최신 증분만 내려받아 반영합니다.'/>
          <button id='btnCommit' label='커밋'
                  onAction='OnCommit' imageMso='SaveAll'
                  getEnabled='Commit_GetEnabled'
                  screentip='커밋'
                  supertip='필요하면 테이블/컬럼을 생성하고, 변경된 셀만 효율적으로 업서트합니다.'/>
        </group>

        <!-- 연결 상태 -->
        <group id='grpConn' label='연결 상태'>
          <button id='btnStatus' size='large'
                  getLabel='XqlStatus_GetLabel'
                  getImage='XqlStatus_GetImage'
                  getSupertip='XqlStatus_GetSupertip'
                  onAction='XqlStatus_OnClick' />
        </group>

        <!-- 헤더 -->
        <group id='grpMeta' label='헤더'>
          <button id='btnInsertHeader' label='헤더 삽입' size='large'
                  onAction='OnInsertHeader' imageMso='TableInsertDialog'
                  screentip='메타 헤더 삽입'
                  supertip='선택 영역을 표 헤더로 지정하고, 컬럼 메타·검증·툴팁을 설치합니다.'/>
          <button id='btnRefreshHeader' label='새로고침'
                  onAction='OnRefreshHeader' imageMso='Refresh'
                  screentip='메타 새로고침'
                  supertip='현재 헤더 기준으로 툴팁/검증 표시를 다시 적용합니다.'/>
          <button id='btnHeaderInfo' label='헤더 정보'
                  onAction='OnHeaderInfo' imageMso='ZoomPrintPreviewExcel'
                  screentip='헤더 정보'
                  supertip='현재 시트의 컬럼 타입/제약 정보를 요약해서 보여줍니다.'/>
          <button id='btnHeaderRemove' label='헤더 제거'
                  onAction='OnHeaderRemove' imageMso='TableDelete'
                  screentip='헤더 제거'
                  supertip='헤더 표시, 검증, 마커(Name)를 제거합니다.'/>
          <menu id='menuColType' label='컬럼 타입' imageMso='TableProperties'
                screentip='Column Type'
                supertip='선택한 헤더 셀의 컬럼 타입을 지정합니다.'>
            <button id='typeInt'  label='INT (정수)'     onAction='OnSetType' tag='INT'/>
            <button id='typeReal' label='REAL (실수)'    onAction='OnSetType' tag='REAL'/>
            <button id='typeText' label='TEXT (문자)'    onAction='OnSetType' tag='TEXT'/>
            <button id='typeBool' label='BOOL (참/거짓)' onAction='OnSetType' tag='BOOL'/>
            <button id='typeDate' label='DATE (날짜)'    onAction='OnSetType' tag='DATE'/>
          </menu>
        </group>

        <!-- 협업 -->
        <group id='grpCollab' label='협업'>
          <button id='btnPresence'  label='프레즌스 HUD' size='large'
                  onAction='OnPresence' imageMso='PeoplePane'
                  screentip='Presence HUD'
                  supertip='동시작업자 위치/셀 잠금을 확인합니다.'/>
          <button id='btnLockMgr'   label='잠금 관리'
                  onAction='OnLockMgr' imageMso='Lock'
                  screentip='Lock Manager'
                  supertip='현재 시트/셀의 잠금 정보를 점검하고 해제할 수 있습니다.'/>
        </group>

        <!-- DB/스키마 -->
        <group id='grpDb' label='DB/스키마'>
          <button id='btnInspector' label='인스펙터' size='large'
                  onAction='OnInspector' imageMso='Search'
                  screentip='Inspector'
                  supertip='동기화 기록/충돌/버전 정보를 빠르게 확인합니다.'/>
          <button id='btnSchema'    label='스키마'
                  onAction='OnSchema' imageMso='TableDesign'
                  screentip='Schema'
                  supertip='SQLite(서버)의 테이블/인덱스/뷰/트리거를 확인합니다.'/>
        </group>

        <!-- 백업/복구/진단 -->
        <group id='grpBackup' label='백업/복구/진단'>
          <button id='btnRecover'   label='복구' size='large'
                  onAction='OnRecover' imageMso='FileCompactAndRepairDatabase'
                  screentip='복구'
                  supertip='엑셀 파일을 DB 원본으로 간주하여 서버를 재구성합니다.'/>
          <button id='btnExport'    label='내보내기'
                  onAction='OnExport' imageMso='ExportTextFile'
                  screentip='내보내기'
                  supertip='DB와 메타/로그를 zip으로 내보냅니다.'/>
          <button id='btnDiag'      label='진단 내보내기'
                  onAction='OnDiag' imageMso='FileSaveAs'
                  screentip='진단 내보내기'
                  supertip='문제 분석을 위한 진단 패키지를 zip으로 내보냅니다.'/>
        </group>

      </tab>
    </tabs>
  </ribbon>
</customUI>";

        // ───────────────────── Ribbon lifecycle / dynamic enable ─────────────────────
        public void OnRibbonLoad(IRibbonUI ribbon)
        {
            _ribbon = ribbon;

            // Excel Application 이벤트 구독: 새 시트 생성 / 시트 전환 시 즉시 재평가 (강참조 유지)
            try
            {
                if (XqlAddIn.App != null)
                {
                    _ehSheetActivate = new Excel.AppEvents_SheetActivateEventHandler(App_SheetActivate);
                    _ehWorkbookNewSheet = new Excel.AppEvents_WorkbookNewSheetEventHandler(App_WorkbookNewSheet);
                    XqlAddIn.App.SheetActivate += _ehSheetActivate;
                    XqlAddIn.App.WorkbookNewSheet += _ehWorkbookNewSheet;
                }
            }
            catch { /* ignore */ }

            // ⬇️ Pull 진행 상태 변경 시 버튼 갱신
            try
            {
                XqlAddIn.Sync?.PullStateChanged += _ =>
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        try { _ribbon?.InvalidateControl("btnPull"); } catch { }
                    });
            }
            catch { /* ignore */ }

            // 백엔드 상태 변화 시 버튼 재평가
            if (XqlAddIn.Backend is XqlGqlBackend be)
            {
                be.StateChanged += (_, __) =>
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        RefreshUi(statusButton: true, commitButton: true, commitEval: true, statusBar: true);
                    });
            }

            // ✅ 이벤트 허브 구독: 스키마/커밋 재평가 신호
            XqlExcelInterop.SchemaChanged += () =>
            {
                SetBlock(false);
                try { _ribbon?.InvalidateControl("btnCommit"); } catch { }
            };

            XqlExcelInterop.RequestReevalCommit += () =>
            {
                try { _ribbon?.InvalidateControl("btnCommit"); } catch { }
                _ = RefreshCommitEnabled();
            };
        }

        // Excel-DNA에는 기본 언로드 훅이 별도 없으므로, AddIn 쪽 Dispose/Stop에서 호출해도 됨.
        internal void DetachApplicationEvents()
        {
            try
            {
                if (XqlAddIn.App != null)
                {
                    if (_ehSheetActivate != null) XqlAddIn.App.SheetActivate -= _ehSheetActivate;
                    if (_ehWorkbookNewSheet != null) XqlAddIn.App.WorkbookNewSheet -= _ehWorkbookNewSheet;
                }
            }
            catch { /* ignore */ }
            finally
            {
                _ehSheetActivate = null;
                _ehWorkbookNewSheet = null;
            }
        }

        private void App_WorkbookNewSheet(Excel.Workbook wb, object sh)
        {
            ExcelAsyncUtil.QueueAsMacro(SafeReevalCommit);
        }
        private void App_SheetActivate(object Sh)
        {
            ExcelAsyncUtil.QueueAsMacro(SafeReevalCommit);
        }
        private void SafeReevalCommit()
        {
            try { _ribbon?.InvalidateControl("btnCommit"); } catch { }
#pragma warning disable CS4014
            RefreshCommitEnabled(); // 반환값 무시
#pragma warning restore CS4014
        }

        // 1초에 한 번만 재평가(스레드 안전)
        private bool ShouldRecheck()
        {
            var now = XqlCommon.NowMs();
            var last = Interlocked.Read(ref _blockCheckedMs);
            if (now - last <= 1000) return false;
            Interlocked.Exchange(ref _blockCheckedMs, now);
            return true;
        }

        // Commit 활성/비활성 동적 제어
        public bool Commit_GetEnabled(IRibbonControl _)
        {
            // Pull 중일 땐 커밋 버튼 비활성
            if (XqlAddIn.Sync?.IsPulling == true) return false;

            if (ShouldRecheck())
#pragma warning disable CS4014
                RefreshCommitEnabled(); // 비동기 재평가
#pragma warning restore CS4014
            return !_blockCommit;
        }

        // Pull 버튼 활성/비활성
        public bool Pull_GetEnabled(IRibbonControl _)
        {
            var pulling = XqlAddIn.Sync?.IsPulling ?? false;
            return !pulling;
        }

        // 보조 DTO
        private struct CommitSnapshot
        {
            public bool WorkbookPresent;
            public string? TableName;
            public bool HasLocal;
            public bool HasUsableHeader;
        }

        private async Task RefreshCommitEnabled()
        {
            try
            {
                var be = XqlAddIn.Backend as XqlGqlBackend;
                var sheet = XqlAddIn.Sheet;
                if (be == null || sheet == null) { SetBlock(false); return; }

                // 1) UI 스냅샷: Excel/COM 접근은 전부 여기에서만 (RCW 절대 보존/캐싱 금지)
                var snap = await XqlCommon.OnExcelThreadAsync(() =>
                {
                    using var ws = SmartCom<Excel.Worksheet>.Wrap(XqlAddIn.App!.ActiveSheet);
                    if (ws?.Value == null) return new CommitSnapshot();

                    using var wb = SmartCom<Excel.Workbook>.Wrap(ws.Value.Parent);
                    if (wb?.Value == null) return new CommitSnapshot();

                    // 🔁 로컬 상태: 커스텀 문서 프로퍼티(PROP_STATE) JSON 유무로 판단
                    bool hasLocal = false;
                    try
                    {
                        var kv = XqlSheet.StateReadAll(wb.Value);
                        hasLocal = kv.Count > 0;
                    }
                    catch { hasLocal = false; }

                    // 헤더/사용 가능 헤더 판단 — Header Range도 즉시 해제
                    bool hasUsableHeader = false;
                    try
                    {
                        using var header = SmartCom<Excel.Range>.Wrap(
                            XqlSheet.TryGetHeaderMarker(ws.Value, out var mk) ? mk : XqlSheet.GetHeaderRange(ws.Value));
                        if (header?.Value != null)
                        {
                            var names = XqlSheet.ComputeHeaderNames(header.Value);
                            bool allFallback = XqlSheet.IsFallbackLetterHeader(header.Value);
                            hasUsableHeader = !allFallback && names.Any(n => !string.IsNullOrWhiteSpace(n));
                        }
                    }
                    catch { hasUsableHeader = false; }

                    // 테이블명 추출(메타) — 문자열만 복사
                    var sm = XqlAddIn.Sheet!.GetOrCreateSheet(ws.Value.Name);
                    var table = string.IsNullOrWhiteSpace(sm.TableName) ? ws.Value.Name : sm.TableName!;

                    return new CommitSnapshot
                    {
                        WorkbookPresent = true,
                        TableName = table,
                        HasLocal = hasLocal,
                        HasUsableHeader = hasUsableHeader
                    };
                });

                if (!snap.WorkbookPresent) { SetBlock(false); return; }

                // 2) 백엔드 콜만 비동기 처리 (COM 접근 없음!)
                bool hasServer = false;
                try
                {
                    var cols = await be.GetTableColumns(snap.TableName!).ConfigureAwait(false);
                    hasServer = cols != null && cols.Count > 0;
                }
                catch { hasServer = false; }

                // 서버에 동일 테이블이 있고 로컬이 '처음'이며, 헤더도 쓸만하지 않으면 => 블록
                SetBlock(hasServer && !snap.HasLocal && !snap.HasUsableHeader);
            }
            catch
            {
                SetBlock(false);
            }
        }

        private void SetBlock(bool block)
        {
            bool changed;
            lock (_blockSync)
            {
                changed = (_blockCommit != block);
                _blockCommit = block;
            }
            if (changed)
            {
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    try { _ribbon?.InvalidateControl("btnCommit"); } catch { }
                });
            }
        }

        // ───────────────────────── 동작(Commands) ─────────────────────────
        public void OnConfig(IRibbonControl _)
        {
            try { XqlConfigForm.ShowSingleton(); }
            catch (Exception ex) { MessageBox.Show(ex.Message, "XQLite", MessageBoxButtons.OK, MessageBoxIcon.Error); }
        }

        public void OnPull(IRibbonControl _)
        {
            try { XqlAddIn.ExcelInterop?.Cmd_PullOnly(); }
            catch (Exception ex) { MessageBox.Show("Pull 실패: " + ex.Message, "XQLite"); }
            finally
            {
                SafeReevalCommit();
                try { _ribbon?.InvalidateControl("btnPull"); } catch { }
            }
        }

        // 커밋은 “스키마 보강 → 업서트 → 필요 시 Pull”
        public void OnCommit(IRibbonControl _)
        {
            try { XqlAddIn.ExcelInterop?.Cmd_CommitSync(); }
            catch (Exception ex) { MessageBox.Show("Commit 실패: " + ex.Message, "XQLite"); }
            finally { SafeReevalCommit(); }
        }

        // ───────────────────────── 상태 표시(라벨/아이콘/툴팁) ─────────────────────────
        public string XqlStatus_GetLabel(IRibbonControl _)
        {
            var be = XqlAddIn.Backend as XqlGqlBackend;
            if (be == null) return "연결: 알 수 없음";
            return be.State switch
            {
                ConnState.Online => "연결: 정상",
                ConnState.Connecting => "연결 중…",
                ConnState.Degraded => "연결: 지연",
                _ => "연결: 끊김"
            };
        }

        public stdole.IPictureDisp? XqlStatus_GetImage(IRibbonControl _)
        {
            try
            {
                string idMso = (XqlAddIn.Backend as XqlGqlBackend)?.State switch
                {
                    ConnState.Online => "PersonaStatusOnline",
                    ConnState.Connecting => "PersonaStatusAway",
                    ConnState.Degraded => "PersonaStatusBusy",
                    _ => "PersonaStatusOffline"
                } ?? "PersonaStatusOffline";
                return XqlCommon.MsoImageHelper.Get(idMso, 32);
            }
            catch { return null; }
        }

        public string XqlStatus_GetSupertip(IRibbonControl _)
        {
            var be = XqlAddIn.Backend as XqlGqlBackend;
            if (be == null) return "백엔드가 초기화되지 않았습니다.";
            return be.State switch
            {
                ConnState.Online => "서버 상태가 정상입니다.",
                ConnState.Connecting => "서버에 연결 중입니다.",
                ConnState.Degraded => "지연이 감지되었습니다.",
                _ => "서버 연결이 끊겼습니다."
            };
        }

        public async void XqlStatus_OnClick(IRibbonControl _)
        {
            var be = XqlAddIn.Backend as XqlGqlBackend;
            if (be == null) return;
            try { await be.Ping(); }
            catch { /* 실패해도 상태 이벤트로 갱신됨 */ }
            finally
            {
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    try { RefreshUi(statusButton: true, commitButton: false, commitEval: false, statusBar: true); } catch { }
                });
            }
        }

        // ───────────────────────── Backup / Recover / Diagnostics ─────────────────────────
        public void OnRecover(IRibbonControl _)
        {
            try { XqlRecoverForm.ShowSingleton(); }
            catch (Exception ex) { MessageBox.Show("Recover UI failed: " + ex.Message, "XQLite"); }
        }

        public void OnExport(IRibbonControl _)
        {
            if (XqlAddIn.Backup == null) { MessageBox.Show("Backup 모듈이 초기화되지 않았습니다.", "XQLite"); return; }
            using var sfd = new SaveFileDialog
            {
                Title = "Export (zip)",
                Filter = "Zip (*.zip)|*.zip",
                FileName = $"xql_export_{DateTime.Now:yyyyMMdd_HHmm}.zip",
                OverwritePrompt = true
            };
            if (sfd.ShowDialog() == DialogResult.OK)
                XqlAddIn.Backup?.ExportDb(sfd.FileName);
        }

        public void OnDiag(IRibbonControl _)
        {
            if (XqlAddIn.Backup == null) { MessageBox.Show("Backup 모듈이 초기화되지 않았습니다.", "XQLite"); return; }
            using var sfd = new SaveFileDialog
            {
                Title = "Export Diagnostics (zip)",
                Filter = "Zip (*.zip)|*.zip",
                FileName = $"xql_diag_{DateTime.Now:yyyyMMdd_HHmm}.zip",
                OverwritePrompt = true
            };
            if (sfd.ShowDialog() == DialogResult.OK)
                XqlAddIn.Backup?.ExportDiagnostics(sfd.FileName);
        }

        // ───────────────────────── Inspector / Schema / Presence / Locks ─────────────────────────
        public void OnInspector(IRibbonControl _)
        {
            try { XqlInspectorForm.ShowSingleton(); }
            catch (Exception ex) { MessageBox.Show("Inspector failed: " + ex.Message, "XQLite"); }
        }

        public void OnSchema(IRibbonControl _)
        {
            try { XqlSchemaForm.ShowSingleton(); }
            catch (Exception ex) { MessageBox.Show("Schema explorer failed: " + ex.Message, "XQLite"); }
        }

        public void OnPresence(IRibbonControl _)
        {
            try { XqlPresenceHudForm.ShowSingleton(); }
            catch (Exception ex) { MessageBox.Show("Presence HUD failed: " + ex.Message, "XQLite"); }
        }

        public void OnLockMgr(IRibbonControl _)
        {
            try { XqlLockForm.ShowSingleton(); }
            catch (Exception ex) { MessageBox.Show("Lock Manager failed: " + ex.Message, "XQLite"); }
        }

        // ───────────────────────── Meta / Header ─────────────────────────
        public void OnInsertHeader(IRibbonControl _) => XqlSheetView.InstallHeader();
        public void OnHeaderInfo(IRibbonControl _) => XqlSheetView.ShowHeaderInfo();
        public void OnHeaderRemove(IRibbonControl _) => XqlSheetView.RemoveHeader();
        public void OnRefreshHeader(IRibbonControl _) => XqlSheetView.RefreshHeader();

        // 컬럼 타입 변경 (메타 반영 + 툴팁/검증 갱신)
        public void OnSetType(IRibbonControl c)
        {
            // 콜백이 비메인 스레드에서 호출되어도 안전하도록 UI 마샬링
            _ = XqlCommon.OnExcelThreadAsync(() =>
            {
                try
                {
                    var tag = (c?.Tag as string ?? "").Trim().ToUpperInvariant();
                    if (string.IsNullOrEmpty(tag)) return 0;

                    XqlSheet.ColumnKind kind = tag switch
                    {
                        "INT" or "INTEGER" => XqlSheet.ColumnKind.Int,
                        "REAL" => XqlSheet.ColumnKind.Real,
                        "TEXT" => XqlSheet.ColumnKind.Text,
                        "BOOL" or "BOOLEAN" => XqlSheet.ColumnKind.Bool,
                        "DATE" => XqlSheet.ColumnKind.Date,
                        _ => XqlSheet.ColumnKind.Text,
                    };

                    using var ws = SmartCom<Excel.Worksheet>.Wrap(XqlAddIn.App!.ActiveSheet as Excel.Worksheet);
                    if (ws?.Value == null) return 0;

                    if (!XqlSheetView.TryGetSelectedHeaderNameOrWarn(ws.Value!, out var colName)) return 0;

                    var sheet = XqlAddIn.Sheet;
                    if (sheet == null) { MessageBox.Show("MetaRegistry not ready.", "XQLite"); return 0; }

                    using var sel = SmartCom<Excel.Range>.Wrap(XqlAddIn.App!.Selection as Excel.Range);
                    using var header = SmartCom<Excel.Range>.Wrap(XqlSheetView.ResolveHeader(ws.Value, sel?.Value, sheet));
                    if (header?.Value == null) { MessageBox.Show("헤더를 선택하거나 표 헤더에서 실행하세요.", "XQLite"); return 0; }

                    using var hit = SmartCom<Excel.Range>.Wrap(sel?.Value != null ? XqlCommon.Intersect(header.Value, sel.Value) : null);
                    using var cell = SmartCom<Excel.Range>.Acquire(() =>
                        (Excel.Range)((hit?.Value != null && hit.Value.Cells.Count >= 1) ? hit.Value.Cells[1, 1] : header.Value.Cells[1, 1]));

                    if (cell?.Value == null) return 0;

                    colName = (cell.Value.Value2 as string)?.Trim();
                    if (string.IsNullOrEmpty(colName))
                        colName = XqlCommon.ColumnIndexToLetter(cell.Value.Column); // 폴백

                    if (string.IsNullOrEmpty(colName))
                    {
                        MessageBox.Show("컬럼명을 찾을 수 없습니다.", "XQLite");
                        return 0;
                    }

                    var sm = sheet.GetOrCreateSheet(ws.Value.Name);
                    var ct = sm.Columns.TryGetValue(colName!, out var cur) ? cur : new XqlSheet.ColumnType();
                    ct.Kind = kind;
                    sm.SetColumn(colName!, ct);

                    // 툴팁/검증 갱신
                    var tips = XqlSheetView.BuildHeaderTooltips(sm, header.Value);
                    XqlSheetView.SetHeaderTooltips(header.Value, tips);
                    XqlSheetView.ApplyDataValidationForHeader(ws.Value, header.Value, sm);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Set Type failed: " + ex.Message, "XQLite");
                }
                return 0;
            });
        }

        // XqlRibbon 내부 어딘가(Helpers 섹션) 추가
        private void RefreshUi(bool statusButton = true, bool commitButton = true, bool commitEval = true, bool statusBar = true)
        {
            try
            {
                if (statusButton) _ribbon?.InvalidateControl("btnStatus");
            }
            catch { /* ignore */ }

            try
            {
                if (commitButton) _ribbon?.InvalidateControl("btnCommit");
            }
            catch { /* ignore */ }

            if (commitEval)
            {
#pragma warning disable CS4014
                RefreshCommitEnabled(); // fire-and-forget
#pragma warning restore CS4014
            }

            if (!statusBar) return;

            try
            {
                if (XqlAddIn.App != null && XqlAddIn.App!.Interactive && XqlAddIn.App.Ready)
                    XqlAddIn.App.StatusBar = XqlStatus_GetLabel(null!);
            }
            catch { /* ignore */ }
        }
    }
}
