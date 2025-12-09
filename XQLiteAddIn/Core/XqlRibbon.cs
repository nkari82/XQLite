// XqlRibbon.cs (EnsureStateSheet 레거시 제거, 커스텀프로퍼티 기반 로컬상태 판단 + 이벤트 강참조)
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using System;
using System.Windows.Forms;
using static XQLite.AddIn.IXqlBackend;
using Excel = Microsoft.Office.Interop.Excel;
using static XQLite.AddIn.XqlCommon;

namespace XQLite.AddIn
{
    public sealed class XqlRibbon : ExcelRibbon
    {
        private IRibbonUI? _ribbon;

        // ✅ 프로그레스 폼 표시 중 여부 (표시 시 Sync 버튼 비활성화)
        private volatile bool _syncInProgress;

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
          <button id='btnSync' label='Sync' size='large'
                  onAction='OnSync' imageMso='RefreshAll'
                  getEnabled='Sync_GetEnabled'
                  screentip='Sync'
                  supertip='변경된 셀과 신규 행을 서버에 업서트하고, 최신 데이터를 다시 내려받아 동기화합니다.'/>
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

          <menu id='menuColType' imageMso='TableProperties'
                screentip='Column Type'
                supertip='헤더 셀이나 그 아래 데이터 셀을 선택하면 해당 컬럼의 타입을 확인/변경할 수 있습니다.'
                getLabel='ColTypeMenu_GetLabel'
                getEnabled='ColTypeMenu_GetEnabled'>
            <button id='typeInt'  label='INT (정수)'     onAction='OnSetType' tag='INT'/>
            <button id='typeReal' label='REAL (실수)'    onAction='OnSetType' tag='REAL'/>
            <button id='typeText' label='TEXT (문자)'    onAction='OnSetType' tag='TEXT'/>
            <button id='typeBool' label='BOOL (참/거짓)' onAction='OnSetType' tag='BOOL'/>
            <button id='typeDate' label='DATE (날짜)'    onAction='OnSetType' tag='DATE'/>
          </menu>

          <!-- PK 체크박스 -->
          <checkBox id='chkPrimaryKey'
                    label='Primary Key'
                    getEnabled='PkCheck_GetEnabled'
                    getPressed='PkCheck_GetPressed'
                    onAction='OnPrimaryKeyCheck'
                    screentip='Primary Key 설정'
                    supertip='선택된 컬럼을 Primary Key로 지정하거나 해제합니다. INT 타입 컬럼에서만 PK를 허용합니다.'/>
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

          <button id='btnCellLock'  label='셀 잠금'
                  onAction='OnCellLock' imageMso='Lock'
                  screentip='선택 영역 잠금'
                  supertip='현재 선택된 셀/행을 잠금 상태로 표시하고 서버에 락을 요청합니다.'/>

          <button id='btnCellUnlock' label='잠금 해제'
                  onAction='OnCellUnlock' imageMso='Lock'
                  screentip='잠금 해제'
                  supertip='현재 선택된 셀/행의 잠금을 해제합니다.'/>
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

  <!-- 우클릭 컨텍스트 메뉴: 셀 잠금 / 해제 -->
  <contextMenus>
    <contextMenu idMso='ContextMenuCell'>
      <button id='ctxXqlLock' label='XQLite 셀 잠금'
              imageMso='Lock'
              onAction='OnCellLock' />
      <button id='ctxXqlUnlock' label='XQLite 셀 잠금 해제'
              imageMso='Lock'
              onAction='OnCellUnlock' />
    </contextMenu>
  </contextMenus>
</customUI>";

        // ───────────────────── Ribbon lifecycle / dynamic enable ─────────────────────
        public void OnRibbonLoad(IRibbonUI ribbon)
        {
            _ribbon = ribbon;

            // ⬇️ Pull 진행 상태 변경 시 버튼 갱신 (이제 Sync 버튼만 사용)
            try
            {
                XqlAddIn.Sync?.PullStateChanged += _ =>
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        try { _ribbon?.InvalidateControl("btnSync"); } catch { }
                    });
            }
            catch { /* ignore */ }

            // 백엔드 상태 변화 시 버튼 재평가
            if (XqlAddIn.Backend is XqlGqlBackend be)
            {
                be.StateChanged += (_, __) =>
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        RefreshUi(statusButton: true, commitButton: true, commitEval: false, statusBar: true);
                    });
            }

            // ✅ Sync Progress 폼 상태 변경 훅 연결
            try
            {
                XqlSyncProgressForm.SyncStateHook = active =>
                {
                    _syncInProgress = active;
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        try { _ribbon?.InvalidateControl("btnSync"); } catch { }
                    });
                };
            }
            catch
            {
                // 폼 타입이 아직 로드 안됐거나 하면 그냥 무시
            }

            // ✅ 선택 셀 변경 시 컬럼 타입 메뉴 재평가
            try
            {
                XqlExcelInterop.RequestReevalHeaderUi += () =>
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        try { _ribbon?.InvalidateControl("menuColType"); } catch { }
                        try { _ribbon?.InvalidateControl("chkPrimaryKey"); } catch { }
                    });
            }
            catch
            {
                // ignore
            }
        }

        private void SafeReevalSync()
        {
            try { _ribbon?.InvalidateControl("btnSync"); } catch { }
        }

        // Sync 버튼 활성/비활성 동적 제어
        public bool Sync_GetEnabled(IRibbonControl _)
        {
            // ✅ 프로그레스 폼 떠 있을 땐 Sync 버튼 비활성
            if (_syncInProgress) return false;

            // 그 외에는 항상 활성
            return true;
        }

        // ───────────────────────── 동작(Commands) ─────────────────────────
        public void OnConfig(IRibbonControl _)
        {
            try { XqlConfigForm.ShowSingleton(); }
            catch (Exception ex) { MessageBox.Show(ex.Message, "XQLite", MessageBoxButtons.OK, MessageBoxIcon.Error); }
        }

        // ▼ 새로운 Sync 버튼 동작: 기존 Cmd_CommitSync (Commit+Pull) 호출
        public void OnSync(IRibbonControl _)
        {
            try { XqlAddIn.ExcelInterop?.Cmd_Sync(); }
            catch (Exception ex) { MessageBox.Show("Sync 실패: " + ex.Message, "XQLite"); }
            finally { SafeReevalSync(); }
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
#if false
            try { XqlRecoverForm.ShowSingleton(); }
            catch (Exception ex) { MessageBox.Show("Recover UI failed: " + ex.Message, "XQLite"); }
#endif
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

        // 🔒 셀 잠금 / 해제 (리본 + 우클릭 메뉴 공용)
        public void OnCellLock(IRibbonControl _)
        {
            try { XqlAddIn.ExcelInterop?.Cmd_LockSelection(); }
            catch (Exception ex) { MessageBox.Show("셀 잠금 실패: " + ex.Message, "XQLite"); }
        }

        public void OnCellUnlock(IRibbonControl _)
        {
            try { XqlAddIn.ExcelInterop?.Cmd_UnlockSelection(); }
            catch (Exception ex) { MessageBox.Show("셀 잠금 해제 실패: " + ex.Message, "XQLite"); }
        }

        public void OnLockSelection(IRibbonControl control)
            => XqlAddIn.ExcelInterop?.Cmd_LockSelection();

        public void OnUnlockSelection(IRibbonControl control)
            => XqlAddIn.ExcelInterop?.Cmd_UnlockSelection();

        public void OnUnlockMyLocks(IRibbonControl control)
            => XqlAddIn.ExcelInterop?.Cmd_UnlockMyLocks();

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

                    using var wsW = SmartCom<Excel.Worksheet>.Wrap(XqlAddIn.App!.ActiveSheet as Excel.Worksheet);
                    var ws = wsW?.Value;
                    if (ws == null) return 0;

                    var sheet = XqlAddIn.Sheet;
                    if (sheet == null)
                    {
                        MessageBox.Show("MetaRegistry not ready.", "XQLite");
                        return 0;
                    }

                    // 헤더 범위
                    using var headerW = SmartCom<Excel.Range>.Wrap(XqlSheetView.GetHeaderOrFallback(ws));
                    var header = headerW?.Value;
                    if (header == null)
                    {
                        MessageBox.Show("헤더를 먼저 설치해 주세요.", "XQLite");
                        return 0;
                    }

                    // 현재 Selection 의 첫 셀 기준으로 "관련 컬럼" 판정
                    using var selW = SmartCom<Excel.Range>.Wrap(ws.Application.Selection as Excel.Range);
                    var sel = selW?.Value;
                    if (sel == null)
                    {
                        MessageBox.Show("선택된 셀을 찾을 수 없습니다.", "XQLite");
                        return 0;
                    }

                    Excel.Range? first = null;
                    try { first = (Excel.Range)sel.Cells[1, 1]; } catch { }
                    if (first == null) return 0;

                    int col = first.Column;
                    int row = first.Row;

                    Excel.Range? hdrCell = null;

                    // ───── HeaderLayout 우선 사용 ─────
                    XqlHeaderLayout? layout = null;
                    try
                    {
                        XqlHeaderLayoutScanner.TryFromHeaderRange(ws, header, out layout);
                    }
                    catch
                    {
                        layout = null;
                    }

                    if (layout != null)
                    {
                        if (row < layout.HeaderRow)
                        {
                            MessageBox.Show("헤더 또는 해당 컬럼의 데이터 셀을 선택하세요.", "XQLite");
                            return 0;
                        }

                        if (!layout.TryMapExcelColumnToLogical(col, out var _))
                        {
                            MessageBox.Show("헤더 열과 관련 없는 셀입니다. 헤더 또는 해당 컬럼의 데이터 셀을 선택하세요.", "XQLite");
                            return 0;
                        }

                        try { hdrCell = (Excel.Range)ws.Cells[layout.HeaderRow, col]; } catch { }
                        if (hdrCell == null)
                        {
                            MessageBox.Show("해당 헤더 셀을 찾을 수 없습니다.", "XQLite");
                            return 0;
                        }
                    }
                    else
                    {
                        // ───── 폴백: 기존 단일 구간 로직 ─────
                        int hdrRow = header.Row;
                        int hdrFirstCol = header.Column;
                        int hdrCols;
                        try { hdrCols = header.Columns.Count; } catch { hdrCols = 0; }

                        // 헤더 열 범위 밖이면 타입 변경 불가
                        if (col < hdrFirstCol || col >= hdrFirstCol + hdrCols)
                        {
                            MessageBox.Show("헤더 열과 관련 없는 셀입니다. 헤더 또는 해당 컬럼의 데이터 셀을 선택하세요.", "XQLite");
                            return 0;
                        }

                        // 헤더보다 위쪽 행이면 타입 변경 불가
                        if (row < hdrRow)
                        {
                            MessageBox.Show("헤더 또는 해당 컬럼의 데이터 셀을 선택하세요.", "XQLite");
                            return 0;
                        }

                        int headerIdx = col - hdrFirstCol + 1;

                        try { hdrCell = (Excel.Range)header.Cells[1, headerIdx]; } catch { }
                        if (hdrCell == null)
                        {
                            MessageBox.Show("해당 헤더 셀을 찾을 수 없습니다.", "XQLite");
                            return 0;
                        }
                    }

                    string name = "";
                    try { name = Convert.ToString(hdrCell.Value2)?.Trim() ?? ""; } catch { }
                    if (string.IsNullOrEmpty(name))
                    {
                        try { name = XqlCommon.ColumnIndexToLetter(hdrCell.Column); } catch { name = ""; }
                    }
                    if (string.IsNullOrEmpty(name))
                    {
                        MessageBox.Show("컬럼 이름을 확인할 수 없습니다.", "XQLite");
                        return 0;
                    }

                    var sm = sheet.GetOrCreateSheet(ws.Name);

                    if (!sm.Columns.TryGetValue(name, out var ct) || ct == null)
                    {
                        ct = new XqlSheet.ColumnType { Name = name, Kind = kind };
                        sm.Columns[name] = ct;
                    }
                    else
                    {
                        ct.Kind = kind;
                    }

                    // 키 컬럼이면 KeyColumn 동기화
                    if (string.Equals(name, sm.KeyColumn, StringComparison.OrdinalIgnoreCase))
                        sm.KeyColumn = name;

                    // 메타 저장 + 헤더 UI 갱신
                    //sheet.Save();
                    XqlSheet.SaveMetaToActiveWorkbookIfAny();
                    using var header2W = SmartCom<Excel.Range>.Wrap(XqlSheetView.GetHeaderOrFallback(ws));
                    if (header2W.Value != null)
                        XqlSheetView.ApplyHeaderUi(ws, header2W.Value, sm, withValidation: true);

                    // 리본 메뉴 라벨/Enabled 재평가
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        try { _ribbon?.InvalidateControl("menuColType"); } catch { }
                    });
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Set Type failed: " + ex.Message, "XQLite");
                }
                return 0;
            });
        }

        // ───────────────────────── 컬럼 타입 메뉴 동적 라벨/Enabled ─────────────────────────
        public string ColTypeMenu_GetLabel(IRibbonControl _)
        {
            try
            {
                bool hasColumn;
                return GetCurrentColumnTypeLabel(out hasColumn);
            }
            catch
            {
                return "컬럼 타입";
            }
        }

        public bool ColTypeMenu_GetEnabled(IRibbonControl _)
        {
            try
            {
                bool hasColumn;
                GetCurrentColumnTypeLabel(out hasColumn);
                return hasColumn;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// 현재 선택된 셀이 "헤더 or 그 아래 데이터행"에 속하면
        ///   "컬럼: Name [INT]" 형식의 짧은 라벨을 리턴하고,
        /// 아니면 "컬럼 타입"을 리턴한다.
        /// </summary>
 private string GetCurrentColumnTypeLabel(out bool hasColumn)
{
    hasColumn = false;
    const string DefaultLabel = "컬럼 타입";

    try
    {
        if (!TryGetCurrentHeaderColumnName(out var ws, out var name) ||
            ws == null ||
            string.IsNullOrEmpty(name))
        {
            return DefaultLabel;
        }

        var sheet = XqlAddIn.Sheet;
        if (sheet == null) return DefaultLabel;

        var sm = sheet.GetOrCreateSheet(ws.Name);

        string kindLabel;
        if (!string.IsNullOrWhiteSpace(sm.KeyColumn) &&
            string.Equals(sm.KeyColumn, name, StringComparison.OrdinalIgnoreCase))
        {
            kindLabel = "PK";
        }
        else if (sm.Columns != null &&
                 sm.Columns.TryGetValue(name!, out var ct) &&
                 ct != null)
        {
            kindLabel = ct.Kind switch
            {
                XqlSheet.ColumnKind.Int  => "INT",
                XqlSheet.ColumnKind.Real => "REAL",
                XqlSheet.ColumnKind.Bool => "BOOL",
                XqlSheet.ColumnKind.Date => "DATE",
                XqlSheet.ColumnKind.Json => "JSON",
                _                         => "TEXT"
            };
        }
        else
        {
            kindLabel = "TEXT";
        }

        hasColumn = true;
        return $"컬럼: {name} [{kindLabel}]";
    }
    catch
    {
        return DefaultLabel;
    }
}

        // XqlRibbon 내부 어딘가(Helpers 섹션) 추가
        private void RefreshUi(bool statusButton = true, bool commitButton = true, bool commitEval = false, bool statusBar = true)
        {
            try
            {
                if (statusButton) _ribbon?.InvalidateControl("btnStatus");
            }
            catch { /* ignore */ }

            try
            {
                if (commitButton) _ribbon?.InvalidateControl("btnSync");
            }
            catch { /* ignore */ }

            // commitEval 플래그는 더 이상 사용하지 않음 (커밋 가드 로직 제거)

            if (!statusBar) return;

            try
            {
                if (XqlAddIn.App != null && XqlAddIn.App!.Interactive && XqlAddIn.App.Ready)
                    XqlAddIn.App.StatusBar = XqlStatus_GetLabel(null!);
            }
            catch { /* ignore */ }
        }

        public bool PkCheck_GetEnabled(IRibbonControl control)
        {
            try
            {
                bool hasColumn;
                GetCurrentColumnTypeLabel(out hasColumn);
                return hasColumn;
            }
            catch
            {
                return false;
            }
        }

        public bool PkCheck_GetPressed(IRibbonControl control)
        {
            try
            {
                if (!TryGetCurrentHeaderColumnName(out var ws, out var name) ||
                    ws == null ||
                    string.IsNullOrEmpty(name))
                    return false;

                var sheet = XqlAddIn.Sheet;
                if (sheet == null) return false;

                var sm = sheet.GetOrCreateSheet(ws.Name);
                if (string.IsNullOrWhiteSpace(sm.KeyColumn)) return false;

                return string.Equals(sm.KeyColumn, name, StringComparison.OrdinalIgnoreCase);
            }
            catch
            {
                return false;
            }
        }

        public void OnPrimaryKeyCheck(IRibbonControl control, bool isPressed)
        {
            try
            {
                if (!TryGetCurrentHeaderColumnName(out var ws, out var name) ||
                    ws == null ||
                    string.IsNullOrEmpty(name))
                {
                    MessageBox.Show(
                        "헤더 셀이나 그 아래 데이터 셀을 선택한 상태에서만 Primary Key를 설정할 수 있습니다.",
                        "XQLite",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                    return;
                }

                var sheet = XqlAddIn.Sheet;
                if (sheet == null)
                {
                    MessageBox.Show("MetaRegistry not ready.", "XQLite");
                    return;
                }

                var sm = sheet.GetOrCreateSheet(ws.Name);

                // 체크 해제: 현재 PK였다면 해제
                if (!isPressed)
                {
                    if (!string.IsNullOrWhiteSpace(sm.KeyColumn) &&
                        string.Equals(sm.KeyColumn, name, StringComparison.OrdinalIgnoreCase))
                    {
                        sm.KeyColumn = "";
                        XqlSheet.SaveMetaToActiveWorkbookIfAny();
                    }

                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        try { _ribbon?.InvalidateControl("chkPrimaryKey"); } catch { }
                        try { _ribbon?.InvalidateControl("menuColType"); } catch { }
                    });
                    return;
                }

                // 체크 ON: INT 타입 아닌 경우 거부
                XqlSheet.ColumnType? ct = null;
                if (sm.Columns != null && sm.Columns.TryGetValue(name!, out var tmp))
                    ct = tmp;

                if (ct == null || ct.Kind != XqlSheet.ColumnKind.Int)
                {
                    MessageBox.Show(
                        "Primary Key는 INT 타입 컬럼에서만 사용할 수 있습니다.\r\n" +
                        "먼저 컬럼 타입을 INT로 지정한 후 다시 시도하세요.",
                        "XQLite",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);

                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        try { _ribbon?.InvalidateControl("chkPrimaryKey"); } catch { }
                    });
                    return;
                }

                // PK 설정: 이 컬럼 하나만 PK
                sm.KeyColumn = name;
                XqlSheet.SaveMetaToActiveWorkbookIfAny();

                try
                {
                    using var headerW = SmartCom<Excel.Range>.Wrap(XqlSheetView.GetHeaderOrFallback(ws));
                    if (headerW.Value != null)
                        XqlSheetView.ApplyHeaderUi(ws, headerW.Value, sm, withValidation: true);
                }
                catch
                {
                    // UI 실패는 치명적이지 않으므로 무시
                }

                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    try { _ribbon?.InvalidateControl("chkPrimaryKey"); } catch { }
                    try { _ribbon?.InvalidateControl("menuColType"); } catch { }
                });
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Primary Key 설정 중 오류가 발생했습니다:\r\n" + ex.Message,
                    "XQLite",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }


        /// <summary>
        /// 현재 Selection 기준으로 "헤더 기준 컬럼 이름"을 찾는다.
        /// 성공 시 ws/name 이 채워지고 true, 실패 시 false.
        /// </summary>
        private bool TryGetCurrentHeaderColumnName(
            out Excel.Worksheet? ws,
            out string? name)
        {
            ws = null;
            name = null;

            if (XqlAddIn.App == null || XqlAddIn.Sheet == null)
                return false;

            using var wsW = SmartCom<Excel.Worksheet>.Wrap(XqlAddIn.App.ActiveSheet as Excel.Worksheet);
            ws = wsW?.Value;
            if (ws == null) return false;

            using var headerW = SmartCom<Excel.Range>.Wrap(XqlSheetView.GetHeaderOrFallback(ws));
            var header = headerW?.Value;
            if (header == null) return false;

            using var selW = SmartCom<Excel.Range>.Wrap(ws.Application.Selection as Excel.Range);
            var sel = selW?.Value;
            if (sel == null) return false;

            Excel.Range? first = null;
            try { first = (Excel.Range)sel.Cells[1, 1]; } catch { }
            if (first == null) return false;

            int col = first.Column;
            int row = first.Row;

            Excel.Range? hdrCell = null;

            // ───── HeaderLayout 우선 ─────
            XqlHeaderLayout? layout = null;
            try
            {
                XqlHeaderLayoutScanner.TryFromHeaderRange(ws, header, out layout);
            }
            catch
            {
                layout = null;
            }

            if (layout != null)
            {
                if (row < layout.HeaderRow)
                    return false;

                if (!layout.TryMapExcelColumnToLogical(col, out var _))
                    return false;

                try { hdrCell = (Excel.Range)ws.Cells[layout.HeaderRow, col]; } catch { }
                if (hdrCell == null) return false;
            }
            else
            {
                // ───── 폴백: 단일 구간 헤더 ─────
                int hdrRow;
                try { hdrRow = header.Row; } catch { hdrRow = 1; }

                if (row < hdrRow)
                    return false;

                int colCount;
                try { colCount = header.Columns.Count; } catch { colCount = 0; }
                if (colCount <= 0) return false;

                try
                {
                    for (int i = 1; i <= colCount; i++)
                    {
                        using var c = SmartCom<Excel.Range>.Acquire(() => (Excel.Range)header.Cells[1, i]);
                        if (c?.Value == null) continue;
                        if (c.Value.Column == col)
                        {
                            hdrCell = c.Value;
                            break;
                        }
                    }
                }
                catch
                {
                    hdrCell = null;
                }

                if (hdrCell == null) return false;
            }

            string nm = "";
            try { nm = Convert.ToString(hdrCell.Value2)?.Trim() ?? ""; } catch { }

            if (string.IsNullOrEmpty(nm))
            {
                try { nm = XqlCommon.ColumnIndexToLetter(hdrCell.Column); } catch { nm = ""; }
            }

            if (string.IsNullOrEmpty(nm))
                return false;

            name = nm;
            return true;
        }
    }
}
