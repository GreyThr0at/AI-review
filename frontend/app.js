

/**
 * AI Excel/CSVレビューシステム - フロントエンドJavaScript
 * 逻辑：上传Excel/CSV文件，AI指出文件中的数据质量问题
 */

// ================= 状态管理 =================
const state = {
    selectedFiles: [],   // Excel/CSV文件列表
    currentSessionId: null,
    currentPoints: [],
    currentFilter: 'all',
    sessions: [],
    recordExcelFilename: null,  // AIReviewRecord Excel文件名
    recordExcelFilenameCn: null, // AIReviewRecord 中国語版Excel文件名
    thinkingEnabled: true,      // AI thinking模式开关（true=开启思考，false=直接输出）
    // ===== 后台review任务（页面关闭后任务继续，履历可见「レビュー中」） =====
    currentReviewId: null,      // 当前正在查看/执行的review任务ID
    eventSource: null,          // 当前SSE连接
    reviewFormData: null,       // 本次review上传用的FormData（SSE失败回退用）
    reviewTasks: [],            // 后台review任务一览（履历合并显示用）
    seenPointIds: new Set(),    // 已显示指摘のID集合（SSE重连重放時に重複防止）
    isReviewComplete: false,    // レビュー完了フラグ（未完了時はダウンロード禁止）
    chunkErrorCount: 0,         // chunkエラー数
    // ===== 多ファイル順次レビュー =====
    batchFileTotal: 0,          // 今回のレビューのファイル総数（1=単一ファイル従来動作）
    currentFileIndex: 0,        // 現在レビュー中のファイル（0始まり）
    fileSessions: {},           // file_index -> session_id（file_completeで確定、指摘状態更新のルーティング用）
    fileExcelNames: {},         // file_index -> record_excel_filename（ファイル別ダウンロード用）
    fileExcelNamesCn: {},       // file_index -> record_excel_filename_cn（中国語版）
    batchFiles: [],             // complete時のファイル別結果一覧
    // ===== SWIレビュー用ログzip（SWI成績書ごとに1ファイル） =====
    fileLogs: {},               // {excelIndex(文字列): File} SWI成績書ごとのログzip
    // ===== SWIレビュー対象シート（デフォルト=全シート） =====
    fileSheets: {},             // {excelIndex: [sheet名]} レビュー対象シート一覧
    fileSheetSelections: {},    // {excelIndex: [sheet名]} 選択中シート（未設定=全シート）
    fileSheetLoading: {},       // {excelIndex: true} シート一覧取得中
    // ===== Skill作成（ReviewRecord → skills自動生成） =====
    skillRecordFiles: [],       // 選択中のReviewRecord Excel
    skillAssignments: {},       // {excelIndex(文字列): skillRecordIndex} 帳票とReviewRecordの対応関係
    skillGenSource: null,       // skill生成進捗のEventSource
    skillGenCategories: {},     // {cause_category: {status, count, filename}} 進捗表示用
    skillGenTaskId: null,       // 実行中のskill生成タスクID（再接続用）
    skillReviewNumber: null,    // 直近に作成/使用中のスキルセットのレビュー番号
    chainedReviewId: null,      // チェーン（スキル作成→自動レビュー）先のreview_id
    skillGenOwnRunning: false,  // このページで開始したskill生成が実行中（他ユーザー/履歴閲覧はロックしない）
    skillTasks: [],             // skill生成タスク一覧（履歴表示用）
    currentReviewNumber: null,  // 今回のレビュー番号（アップロードページに表示）
    uploadsLocked: false,       // レビュー開始後はアップロード操作をロック
    // ===== V2拡張: SWRA Domain選択・夜間ウィンドウ制御 =====
    availableDomains: [],       // GET /api/domains の結果一覧
    nightWindow: { start: '22:00', end: '08:00' },
    scheduleMode: 'immediate',  // 'immediate' | 'night_window'
    fileDomains: {}             // {excelIndex(文字列): ['common_base', 'memory_mgmt']}
};

// ================= マイルストーン進捗管理（並列レビュー対応） =================
// 並列実行のため、複数のスキルが同時に「レビュー中」になる。
// 各スキルチップは完了数/総数とミニ進捗バーを持ち、バックエンドの
// skills_progressスナップショットで毎回全体を再描画する。
const milestoneState = {
    skills: [],          // [{name, completed, errors, total}]
    skillNames: [],      // スキル名リスト（file_start再初期化用に保持）
    numChunks: 0,        // 各スキルあたりのチャンク数
    numSkills: 0,        // スキル総数
    completedSteps: 0,   // 完了したタスク数（成功+エラー）
    totalSteps: 0,       // 全タスク数（skill数 × chunk数、SWI時=ケース数）
    parallelWorkers: 0,  // 並列実行数（バックエンドから取得）
    isCaseParallel: false, // SWIケース並列モード（1ケース=1LLM呼び出し、全スキル統合）
    items: []            // スキルチップのDOM要素
};

function initMilestones(skillNames, numChunks, parallelWorkers, isCaseParallel, explicitFileTotalSteps) {
    // スキル名を日本語部分に変換（例: "記述ミス・Miswriting" → "記述ミス"）
    const displayNames = (skillNames && skillNames.length > 0
        ? skillNames
        : ['レビュー']
    ).map(name => {
        if (name && name.includes('・')) {
            return name.split('・')[0].trim();
        }
        return name || 'レビュー';
    });

    milestoneState.skillNames = skillNames || [];  // file_start再初期化用に元の名前を保持

    milestoneState.numChunks = numChunks || 1;
    milestoneState.numSkills = displayNames.length;
    // SWIケース並列モード: 1ケース=1LLM呼び出し（全スキル統合）のため総ステップ=ケース数
    // V2 SWRA融合モード: バックエンドから file_total_steps（chunks + cross_row骨格）が渡される場合はそれを正確な分母とする
    milestoneState.isCaseParallel = !!isCaseParallel;
    const resolvedTotal = (explicitFileTotalSteps && explicitFileTotalSteps > 0)
        ? explicitFileTotalSteps
        : (milestoneState.isCaseParallel
            ? milestoneState.numChunks
            : milestoneState.numSkills * milestoneState.numChunks);
    milestoneState.totalSteps = resolvedTotal;
    milestoneState.completedSteps = 0;
    milestoneState.parallelWorkers = parallelWorkers || 0;
    milestoneState.skills = displayNames.map(name => ({
        name: name, completed: 0, errors: 0, total: resolvedTotal
    }));
    milestoneState.items = [];

    const container = document.getElementById('skillMilestones');
    container.innerHTML = '';

    // SWIケース並列モード: スキル単位のチップではなく、
    // 「レビュー済みケース数 / 総ケース数」の長い進捗バー1本で表示する
    const progressRoot = document.getElementById('milestoneProgress');
    if (milestoneState.isCaseParallel) {
        progressRoot.classList.add('case-mode');
        const wrap = document.createElement('div');
        wrap.className = 'case-progress';

        const count = document.createElement('div');
        count.className = 'case-progress-count';
        count.innerHTML = `<span id="caseProgressDone">0</span><span class="case-progress-sep"> / </span>${milestoneState.totalSteps}<span class="case-progress-unit"> ケース</span>`;
        const errSpan = document.createElement('span');
        errSpan.className = 'case-progress-errors';
        errSpan.id = 'caseProgressErrors';
        errSpan.style.display = 'none';
        count.appendChild(errSpan);

        const caption = document.createElement('div');
        caption.className = 'case-progress-caption';
        caption.textContent = 'レビュー済みテストケース数 / 総テストケース数（1ケース=全スキル統合レビュー）';

        wrap.appendChild(count);
        wrap.appendChild(caption);
        container.appendChild(wrap);
        milestoneState.items = [];
    } else {
        progressRoot.classList.remove('case-mode');

    milestoneState.skills.forEach((skill, index) => {
        const chip = document.createElement('div');
        chip.className = 'skill-milestone';
        // 並列実行では先頭のタスク群から同時に走るため、
        // 先頭付近のスキルを「レビュー中」として初期表示
        // SWIケース並列モードでは全スキルが同時に適用されるため全て「レビュー中」
        const initialActive = milestoneState.isCaseParallel
            ? true
            : index < Math.max(1, Math.min(milestoneState.parallelWorkers, milestoneState.numSkills));
        chip.classList.add(initialActive ? 'active' : 'pending');

        const circle = document.createElement('div');
        circle.className = 'skill-milestone-circle';

        const label = document.createElement('div');
        label.className = 'skill-milestone-label';
        label.textContent = skill.name;

        const count = document.createElement('div');
        count.className = 'skill-milestone-count';
        count.textContent = `0/${skill.total}`;

        const mini = document.createElement('div');
        mini.className = 'skill-milestone-mini';
        const miniFill = document.createElement('div');
        miniFill.className = 'skill-milestone-mini-fill';
        miniFill.style.width = '0%';
        mini.appendChild(miniFill);

        chip.appendChild(circle);
        chip.appendChild(label);
        chip.appendChild(count);
        chip.appendChild(mini);
        container.appendChild(chip);
        milestoneState.items.push(chip);
    });
    } // ← else（非ケース並列モード）の終端

    // 進捗バーと全体状態をリセット
    document.getElementById('skillProgressFill').style.width = '0%';
    document.getElementById('milestoneProgress').classList.remove('completed');
    document.getElementById('milestoneProgress').classList.remove('cancelled');
    const spinner = document.querySelector('#milestoneProgress .milestone-spinner');
    if (spinner) spinner.style.display = 'inline-block';

    // 並列バッジを表示
    const badge = document.getElementById('parallelBadge');
    if (badge && milestoneState.parallelWorkers > 1) {
        badge.textContent = `⚡ 並列 ${milestoneState.parallelWorkers}同時実行`;
        badge.style.display = 'inline-block';
    } else if (badge) {
        badge.style.display = 'none';
    }

    // ステータステキスト（SWIケース並列モードではケース単位の進捗）
    if (milestoneState.isCaseParallel) {
        updateMilestoneStatus(`ケース並列レビュー中: 0/${milestoneState.totalSteps} ケース完了（全スキル統合）`);
    } else {
        updateMilestoneStatus(`並列レビュー中: 0/${milestoneState.totalSteps} 完了`);
    }
}

// 多ファイルレビュー時：ファイル進捗ラベルを更新（「ファイル 2/5: xxx.xlsx」）
function updateFileLabel(fileIndex, fileTotal, fileName) {
    const label = document.getElementById('fileProgressLabel');
    if (!label) return;
    if (!fileTotal || fileTotal <= 1) {
        label.style.display = 'none';
        label.textContent = '';
        return;
    }
    const shortName = fileName && fileName.length > 28 ? fileName.substring(0, 25) + '...' : (fileName || '');
    label.textContent = `ファイル ${fileIndex + 1}/${fileTotal}：${shortName}`;
    label.style.display = 'inline-block';
}

// 全体進捗バーを更新（多ファイル時：全体ステップベース）
function updateOverallProgressBarRaw(step, total) {
    const percent = total > 0 ? Math.min(100, (step / total) * 100) : 0;
    document.getElementById('skillProgressFill').style.width = `${percent}%`;
}

// 全体進捗バーを更新（単一ファイル時：milestoneState基準）
function updateOverallProgressBar(completedSteps) {
    const total = milestoneState.totalSteps || 1;
    const percent = Math.min(100, (completedSteps / total) * 100);
    document.getElementById('skillProgressFill').style.width = `${percent}%`;
}

// 進捗を更新（progressイベントで呼び出し。バックエンドのスナップショットで全体を再描画）
// fileCtx: 多ファイルreview時のファイル情報 {file_index, file_name, file_total, overall_step, overall_total}
function updateSkillsProgress(skillsProgress, completedSteps, fileCtx) {
    // SWIケース並列モード: ケース数カウンタと長い進捗バーのみ更新
    if (milestoneState.isCaseParallel) {
        const doneEl = document.getElementById('caseProgressDone');
        if (doneEl) doneEl.textContent = completedSteps;
        // エラー情報（全スキル統合のため1本のスナップショットのみ）
        const errEl = document.getElementById('caseProgressErrors');
        if (errEl) {
            const errors = (skillsProgress && skillsProgress[0] && skillsProgress[0].errors) || 0;
            if (errors > 0) {
                errEl.textContent = `（エラー${errors}件）`;
                errEl.style.display = 'inline';
            } else {
                errEl.style.display = 'none';
            }
        }
    } else if (skillsProgress && skillsProgress.length > 0) {
        milestoneState.skills.forEach((skill, index) => {
            const p = skillsProgress[index];
            if (!p) return;
            skill.completed = p.completed;
            skill.errors = p.errors;
            skill.total = p.total;

            const item = milestoneState.items[index];
            if (!item) return;

            // カウントテキスト更新
            const countEl = item.querySelector('.skill-milestone-count');
            if (countEl) {
                countEl.textContent = p.errors > 0
                    ? `${p.completed}/${p.total}（エラー${p.errors}）`
                    : `${p.completed}/${p.total}`;
            }

            // ミニ進捗バー更新
            const miniFill = item.querySelector('.skill-milestone-mini-fill');
            if (miniFill) {
                miniFill.style.width = `${p.total > 0 ? (p.completed / p.total) * 100 : 0}%`;
            }

            // 状態クラス更新（並列のため複数が同時にactiveになり得る）
            item.classList.remove('pending', 'active', 'completed', 'error', 'just-completed');
            if (p.completed >= p.total) {
                item.classList.add(p.errors >= p.total ? 'error' : 'completed');
            } else if (p.completed > 0) {
                item.classList.add('active');
            } else {
                item.classList.add('pending');
            }
        });
    }

    milestoneState.completedSteps = completedSteps;

    // 進捗バー：多ファイル時は全体ステップベース、それ以外はファイル内ステップベース
    if (fileCtx && fileCtx.overall_total > 0) {
        updateOverallProgressBarRaw(fileCtx.overall_step, fileCtx.overall_total);
    } else {
        updateOverallProgressBar(completedSteps);
    }

    // ステータステキスト更新（多ファイル時はファイル番号を先頭に付ける）
    const filePrefix = (fileCtx && fileCtx.file_total > 1)
        ? `ファイル ${fileCtx.file_index + 1}/${fileCtx.file_total} `
        : '';
    const runningSkills = milestoneState.skills
        .filter(s => s.completed > 0 && s.completed < s.total)
        .map(s => s.name);
    if (milestoneState.totalSteps > 0 && completedSteps >= milestoneState.totalSteps) {
        updateMilestoneStatus(`${filePrefix}このファイルのレビュー完了`);
    } else if (milestoneState.isCaseParallel) {
        // SWIケース並列モード: 進捗=完了ケース数（全スキル同時適用のためスキル列挙は不要）
        updateMilestoneStatus(`${filePrefix}ケース並列レビュー中: ${completedSteps}/${milestoneState.totalSteps} ケース完了（全スキル統合）`);
    } else if (runningSkills.length > 0) {
        const shown = runningSkills.slice(0, 3).join('・');
        const more = runningSkills.length > 3 ? ` ほか${runningSkills.length - 3}件` : '';
        updateMilestoneStatus(`${filePrefix}並列レビュー中: ${completedSteps}/${milestoneState.totalSteps} 完了（${shown}${more}）`);
    } else {
        updateMilestoneStatus(`${filePrefix}並列レビュー中: ${completedSteps}/${milestoneState.totalSteps} 完了`);
    }
}

function markAllMilestonesCompleted() {
    milestoneState.items.forEach((item, skillIndex) => {
        const skill = milestoneState.skills[skillIndex];
        item.classList.remove('pending', 'active', 'just-completed');
        if (skill && skill.errors >= skill.total) {
            item.classList.add('error');
        } else {
            item.classList.add('completed');
        }
        const miniFill = item.querySelector('.skill-milestone-mini-fill');
        if (miniFill) miniFill.style.width = '100%';
    });
    updateOverallProgressBar(milestoneState.totalSteps);
    document.getElementById('milestoneProgress').classList.add('completed');
    updateMilestoneStatus('レビュー完了');
}

function updateMilestoneStatus(text) {
    const statusEl = document.querySelector('.milestone-status-text');
    if (statusEl) {
        statusEl.textContent = text;
    }
}

function hideMilestones() {
    document.getElementById('milestoneProgress').style.display = 'none';
    // 多ファイル用のファイル進捗ラベルも非表示
    const label = document.getElementById('fileProgressLabel');
    if (label) {
        label.style.display = 'none';
        label.textContent = '';
    }
}

// ================= 支持的文件扩展名 =================
const ALLOWED_EXTENSIONS = ['.xlsx', '.xlsm', '.csv', '.tsv'];

// ================= Thinking模式切换 =================
function toggleThinkingMode() {
    state.thinkingEnabled = !state.thinkingEnabled;
    updateThinkingToggleUI();
    
    const message = state.thinkingEnabled
        ? 'AI思考モード ON：より深く分析します（処理時間が長め）'
        : 'AI思考モード OFF：高速に出力します';
    showToast(message, 'info');
}

function updateThinkingToggleUI() {
    const toggle = document.getElementById('thinkingToggle');
    if (!toggle) return;
    
    // 通过 class 控制 SVG 灯泡的亮灭状态
    if (state.thinkingEnabled) {
        toggle.classList.add('thinking-on');
        toggle.classList.remove('thinking-off');
        toggle.title = 'AI思考モード: ON（クリックでOFF）';
        toggle.setAttribute('aria-label', 'AI思考モード: オン');
    } else {
        toggle.classList.add('thinking-off');
        toggle.classList.remove('thinking-on');
        toggle.title = 'AI思考モード: OFF（クリックでON）';
        toggle.setAttribute('aria-label', 'AI思考モード: オフ');
    }
}

// ================= V2拡張: Domain Skill・スケジュール・DB出力 =================
async function loadAvailableDomains() {
    try {
        const resp = await fetch('/api/domains');
        if (!resp.ok) return;
        const data = await resp.json();
        state.availableDomains = data.domains || [];
        if (data.night_window) {
            state.nightWindow = data.night_window;
        }
        if (data.default_schedule_mode) {
            state.scheduleMode = data.default_schedule_mode;
            const sel = document.getElementById('scheduleModeSelect');
            if (sel) sel.value = state.scheduleMode;
        }
        const hint = document.getElementById('nightWindowHint');
        if (hint && state.nightWindow) {
            hint.textContent = `夜間ウィンドウ（${state.nightWindow.start}〜${state.nightWindow.end}）中は高スループット並列制御・朝${state.nightWindow.end}で自動断点保存されます`;
        }
        state.selectedFiles.forEach((f, idx) => {
            if (!isSwiFileName(f.name) && !state.fileDomains[idx]) {
                state.fileDomains[idx] = autoMatchDomainsForFile(f.name);
            }
        });
        updateFileList();
    } catch (e) {
        console.warn('Domain一覧の取得に失敗:', e);
    }
}

function autoMatchDomainsForFile(filename) {
    const lower = (filename || '').toLowerCase();
    const matched = [];
    (state.availableDomains || []).forEach(d => {
        if (d.is_default) {
            if (!matched.includes(d.domain_id)) matched.push(d.domain_id);
            return;
        }
        const kws = d.keywords || [];
        if (kws.some(kw => kw && lower.includes(String(kw).toLowerCase()))) {
            if (!matched.includes(d.domain_id)) matched.push(d.domain_id);
        }
    });
    if (matched.length === 0) {
        matched.push('common_base');
    }
    return matched;
}

function toggleFileDomain(fileIndex, domainId, checked) {
    // ユーザーが常設Domain Skillを明示操作した場合は一時スキル番号による上書きを解除
    state.skillReviewNumber = null;
    const cur = (state.fileDomains[fileIndex] || autoMatchDomainsForFile(
        state.selectedFiles[fileIndex] ? state.selectedFiles[fileIndex].name : ''
    )).slice();
    if (checked) {
        if (!cur.includes(domainId)) cur.push(domainId);
    } else {
        const next = cur.filter(d => d !== domainId);
        if (next.length === 0) {
            showToast('少なくとも1つのDomainを選択してください', 'info');
            updateFileList();
            return;
        }
        state.fileDomains[fileIndex] = next;
        updateFileList();
        return;
    }
    state.fileDomains[fileIndex] = cur;
    updateFileList();
}

function setScheduleMode(mode) {
    state.scheduleMode = (mode === 'night_window') ? 'night_window' : 'immediate';
}

function exportDbXlsx() {
    showToast('SQLite全データのExcel（.xlsx）を生成してダウンロードします...', 'info');
    window.location.href = '/api/export-db-xlsx';
}

async function resumeTask(reviewId) {
    if (!reviewId) return;
    try {
        const resp = await fetch(`/api/review-tasks/${reviewId}/resume`, { method: 'POST' });
        const data = await resp.json();
        if (!resp.ok) {
            throw new Error(data.detail || '再開に失敗しました');
        }
        showToast(data.message || '中断箇所からレビューを再開しました', 'success');
        await openReviewTask(reviewId);
    } catch (error) {
        showToast(`エラー: ${error.message}`, 'error');
    }
}

// ================= タブ切り替え =================
function switchTab(tabName) {
    document.querySelectorAll('.tab-btn').forEach(btn => {
        btn.classList.toggle('active', btn.dataset.tab === tabName);
    });
    document.querySelectorAll('.tab-content').forEach(content => {
        content.classList.toggle('active', content.id === `tab-${tabName}`);
    });

    if (tabName === 'history') {
        loadHistory();
    }
}

// ================= ファイル選択 =================
const uploadArea = document.getElementById('uploadArea');
const fileInput = document.getElementById('fileInput');

uploadArea.addEventListener('click', () => fileInput.click());

uploadArea.addEventListener('dragover', (e) => {
    e.preventDefault();
    uploadArea.classList.add('dragover');
});

uploadArea.addEventListener('dragleave', () => {
    uploadArea.classList.remove('dragover');
});

uploadArea.addEventListener('drop', (e) => {
    e.preventDefault();
    uploadArea.classList.remove('dragover');
    const files = Array.from(e.dataTransfer.files);
    addFiles(files);
});

function handleFileSelect(event) {
    const files = Array.from(event.target.files);
    addFiles(files);
    event.target.value = '';
}

function addFiles(files) {
    if (state.uploadsLocked) {
        showToast('レビュー実行中はファイルを変更できません', 'info');
        return;
    }
    files.forEach(file => {
        const ext = file.name.substring(file.name.lastIndexOf('.')).toLowerCase();
        if (ALLOWED_EXTENSIONS.includes(ext)) {
            if (!state.selectedFiles.some(f => f.name === file.name)) {
                state.selectedFiles.push(file);
                // SWI成績書はレビュー対象シート一覧を取得（デフォルト全選択）
                const addedIdx = state.selectedFiles.length - 1;
                /* [SWI一時無効化：現在モデルがログ解析未対応のため一時コメントアウト。将来再開時に解除]
                if (isSwiFileName(file.name)) {
                    loadSwiSheetList(file, addedIdx);
                } else {
                    state.fileDomains[addedIdx] = autoMatchDomainsForFile(file.name);
                }
                */
                state.fileDomains[addedIdx] = autoMatchDomainsForFile(file.name);
            } else {
                showToast(`「${file.name}」は既に選択されています`, 'info');
            }
        } else {
            showToast(`「${file.name}」はサポートされていない形式です。.xlsx, .xlsm, .csv, .tsv ファイルのみ対応しています`, 'error');
        }
    });

    autoPairSkillRecords();
    updateFileList();
    updateReviewButton();
}

function removeFile(index) {
    state.selectedFiles.splice(index, 1);
    // 削除された成績書のログzipを除去し、後続インデックスの対応を詰める
    const newFileLogs = {};
    Object.keys(state.fileLogs).forEach(k => {
        const excelIdx = parseInt(k, 10);
        if (excelIdx === index) return;
        if (excelIdx > index) {
            newFileLogs[excelIdx - 1] = state.fileLogs[k];
        } else {
            newFileLogs[k] = state.fileLogs[k];
        }
    });
    state.fileLogs = newFileLogs;

    // 対象シートの対応付けも同様に詰める
    ['fileSheets', 'fileSheetSelections', 'fileSheetLoading'].forEach(key => {
        const src = state[key];
        const next = {};
        Object.keys(src).forEach(k => {
            const excelIdx = parseInt(k, 10);
            if (excelIdx === index) return;
            if (excelIdx > index) {
                next[excelIdx - 1] = src[k];
            } else {
                next[k] = src[k];
            }
        });
        state[key] = next;
    });

    // ReviewRecordの対応付けも同様に詰める
    ['skillAssignments', 'fileDomains'].forEach(key => {
        const src = state[key] || {};
        const next = {};
        Object.keys(src).forEach(k => {
            const excelIdx = parseInt(k, 10);
            if (excelIdx === index) return;
            if (excelIdx > index) {
                next[excelIdx - 1] = src[k];
            } else {
                next[k] = src[k];
            }
        });
        state[key] = next;
    });

    autoPairSkillRecords();
    updateFileList();
    updateReviewButton();
}

// ================= SWIログzip選択（成績書ごとに1ファイル） =================
const LOG_ALLOWED_EXTENSIONS = ['.zip', '.7z'];

function isSwiFileName(name) {
    // バックエンドのis_swi_fileと同じ判定
    // （ファイル名にSWIまたは「ソフトウェア結合テスト」を含む）
    return !!(name && (name.toLowerCase().includes('swi') || name.includes('ソフトウェア結合テスト')));
}

// SWI成績書の行から、その成績書専用のログzipを選択する
function handleFileLogSelect(event, fileIndex) {
    const file = event.target.files && event.target.files[0];
    event.target.value = '';
    if (!file) return;
    if (state.uploadsLocked) {
        showToast('レビュー実行中はファイルを変更できません', 'info');
        return;
    }
    const ext = file.name.substring(file.name.lastIndexOf('.')).toLowerCase();
    if (!LOG_ALLOWED_EXTENSIONS.includes(ext)) {
        showToast(`「${file.name}」はログファイルとして使えません。.zip, .7z ファイルのみ対応しています`, 'error');
        return;
    }
    state.fileLogs[fileIndex] = file;
    updateFileList();
}

function removeFileLog(fileIndex) {
    delete state.fileLogs[fileIndex];
    updateFileList();
}

// SWI成績書のレビュー対象シート一覧を取得する（デフォルトは全シート選択）
async function loadSwiSheetList(file, index) {
    state.fileSheetLoading[index] = true;
    updateFileList();
    try {
        const formData = new FormData();
        formData.append('file', file);
        const response = await fetch('/api/swi-sheets', { method: 'POST', body: formData });
        if (!response.ok) throw new Error('シート一覧の取得に失敗しました');
        const data = await response.json();
        // 取得中にファイルが削除/並び替えされた場合は破棄
        if (state.selectedFiles[index] !== file) return;
        const sheets = data.sheets || [];
        state.fileSheets[index] = sheets;
        state.fileSheetSelections[index] = sheets.slice();
    } catch (e) {
        if (state.selectedFiles[index] === file) {
            state.fileSheets[index] = [];
        }
    } finally {
        if (state.selectedFiles[index] === file) {
            delete state.fileSheetLoading[index];
            updateFileList();
        }
    }
}

function toggleSwiSheet(index, sheetIdx, checked) {
    const all = state.fileSheets[index] || [];
    const name = all[sheetIdx];
    if (!name) return;
    let selected = (state.fileSheetSelections[index] || all.slice()).slice();
    if (checked) {
        if (!selected.includes(name)) selected.push(name);
    } else {
        selected = selected.filter(s => s !== name);
    }
    // 元のシート順を維持
    state.fileSheetSelections[index] = all.filter(s => selected.includes(s));
    updateFileList();
}

function toggleAllSwiSheets(index, checked) {
    const all = state.fileSheets[index] || [];
    state.fileSheetSelections[index] = checked ? all.slice() : [];
    updateFileList();
}

// ================= Skill作成（ReviewRecord → skills自動生成） =================
const SKILL_RECORD_EXTENSIONS = ['.xlsx', '.xlsm'];

const skillMakerArea = document.getElementById('skillMakerArea');
const skillRecordInput = document.getElementById('skillRecordInput');

if (skillMakerArea && skillRecordInput) {
    skillMakerArea.addEventListener('click', () => skillRecordInput.click());
    skillMakerArea.addEventListener('dragover', (e) => {
        e.preventDefault();
        skillMakerArea.classList.add('dragover');
    });
    skillMakerArea.addEventListener('dragleave', () => {
        skillMakerArea.classList.remove('dragover');
    });
    skillMakerArea.addEventListener('drop', (e) => {
        e.preventDefault();
        skillMakerArea.classList.remove('dragover');
        addSkillRecordFiles(Array.from(e.dataTransfer.files));
    });
}

function handleSkillRecordSelect(event) {
    addSkillRecordFiles(Array.from(event.target.files));
    event.target.value = '';
}

function addSkillRecordFiles(files) {
    if (state.uploadsLocked) {
        showToast('レビュー実行中はファイルを変更できません', 'info');
        return;
    }
    files.forEach(file => {
        const ext = file.name.substring(file.name.lastIndexOf('.')).toLowerCase();
        if (SKILL_RECORD_EXTENSIONS.includes(ext)) {
            const duplicated = state.skillRecordFiles.some(f =>
                f.name === file.name && f.size === file.size && f.lastModified === file.lastModified
            );
            if (!duplicated) {
                state.skillRecordFiles.push(file);
            } else {
                showToast(`「${file.name}」は既に選択されています`, 'info');
            }
        } else {
            showToast(`「${file.name}」はReviewRecordとして使えません。.xlsx ファイルのみ対応しています`, 'error');
        }
    });
    autoPairSkillRecords();
    updateSkillRecordFileList();
    updateFileList();
    updateReviewButton();
}

function removeSkillRecordFile(index) {
    state.skillRecordFiles.splice(index, 1);
    // 削除されたReviewRecordへの対応を解除し、後続インデックスを詰める
    const newAssignments = {};
    Object.keys(state.skillAssignments).forEach(k => {
        const recIdx = state.skillAssignments[k];
        if (recIdx === index) return;
        if (recIdx > index) {
            newAssignments[k] = recIdx - 1;
        } else {
            newAssignments[k] = recIdx;
        }
    });
    state.skillAssignments = newAssignments;
    autoPairSkillRecords();
    updateSkillRecordFileList();
    updateFileList();
    updateReviewButton();
}

// 帳票とReviewRecordの対応変更（selectのonchange）
function assignSkillRecord(excelIndex, recordIndexStr) {
    if (recordIndexStr === '' || recordIndexStr === null) {
        delete state.skillAssignments[excelIndex];
    } else {
        state.skillAssignments[excelIndex] = parseInt(recordIndexStr, 10);
    }
    updateFileList();
}

// 帳票とReviewRecordを自動対応付け（同数の場合のみ順番に対応。1帳票=1 ReviewRecord）
function autoPairSkillRecords() {
    const files = state.selectedFiles;
    const records = state.skillRecordFiles;
    if (files.length === 0 || records.length === 0) {
        state.skillAssignments = {};
        return;
    }
    if (records.length === files.length) {
        files.forEach((_, idx) => {
            state.skillAssignments[idx] = idx;
        });
    } else {
        // 数が合わない場合は自動対応せず、既存の対応のうち有効なものだけ残す
        const next = {};
        Object.keys(state.skillAssignments).forEach(k => {
            const fileIdx = parseInt(k, 10);
            const recIdx = state.skillAssignments[k];
            if (fileIdx < files.length && recIdx < records.length) {
                next[fileIdx] = recIdx;
            }
        });
        state.skillAssignments = next;
    }
}

// Skills作成ボタンの状態更新（生成中は押せない）
function updateSkillGenButton() {
    const genBtn = document.getElementById('skillGenBtn');
    if (!genBtn) return;
    // ロックするのは「このページで開始した生成」のみ（履歴閲覧中は他ユーザー操作を妨げない）
    const running = state.skillGenOwnRunning;
    genBtn.disabled = running || state.skillRecordFiles.length === 0;
    genBtn.textContent = running ? 'Skills作成中...' : 'Skills作成';
    const cancelBtn = document.getElementById('cancelSkillGenBtn');
    if (cancelBtn) cancelBtn.style.display = running ? 'inline-flex' : 'none';
}

function updateSkillRecordFileList() {
    const listEl = document.getElementById('skillRecordFileList');
    if (!listEl) return;

    updateSkillGenButton();

    if (state.skillRecordFiles.length === 0) {
        listEl.innerHTML = '';
        return;
    }

    listEl.innerHTML = '';
    state.skillRecordFiles.forEach((file, index) => {
        const assignedTo = Object.keys(state.skillAssignments)
            .filter(k => state.skillAssignments[k] === index)
            .map(k => {
                const f = state.selectedFiles[parseInt(k, 10)];
                return f ? f.name : null;
            })
            .filter(Boolean);
        const assignedBadge = assignedTo.length > 0
            ? ` <small style="color:#059669">（${assignedTo.length}件の帳票に対応）</small>`
            : '';
        const li = document.createElement('li');
        li.innerHTML = `
            <span><span class="log-file-icon">XLSX</span>${index + 1}. ${escapeHtml(file.name)} <small style="color:#94a3b8">(${formatFileSize(file.size)})</small>${assignedBadge}</span>
            <button class="file-remove" onclick="removeSkillRecordFile(${index})" title="削除">×</button>
        `;
        listEl.appendChild(li);
    });
}

// skill生成進捗UIを初期化してDOM参照を返す
function initSkillGenUI() {
    const progressEl = document.getElementById('skillGenProgress');
    const statusText = document.getElementById('skillGenStatusText');
    const countEl = document.getElementById('skillGenCount');
    const fillEl = document.getElementById('skillGenFill');
    const categoriesEl = document.getElementById('skillGenCategories');
    const reviewNumberEl = document.getElementById('skillGenReviewNumber');
    progressEl.style.display = 'block';
    statusText.textContent = '準備中...';
    countEl.textContent = '';
    fillEl.style.width = '0%';
    categoriesEl.innerHTML = '';
    if (reviewNumberEl) {
        reviewNumberEl.style.display = 'none';
        reviewNumberEl.textContent = '';
    }
    state.skillGenCategories = {};
    updateSkillGenButton();
    return { statusText, countEl, fillEl, categoriesEl, reviewNumberEl };
}

// skill生成進捗SSEに接続する（新規作成・チェーン・再接続で共通。
// eventsがサーバー側に蓄積されるため、接続時に最初から全イベントが再生される）
function openSkillGenStream(taskId) {
    // 既に開いている進捗SSEがあれば閉じる（閲覧→新規作成切替時に二重接続しない）
    if (state.skillGenSource) {
        state.skillGenSource.close();
        state.skillGenSource = null;
    }
    const ui = initSkillGenUI();
    ui.statusText.textContent = '進捗を取得中...';
    const es = new EventSource(`/api/skills/generate-stream/${taskId}`);
    state.skillGenSource = es;

    es.onmessage = function(event) {
        const data = JSON.parse(event.data);
        handleSkillGenEvent(data, ui);
    };
    es.onerror = function() {
        // 生成自体はバックグラウンドで継続される（履歴からいつでも進捗を確認可能）
        es.close();
        state.skillGenSource = null;
        state.skillGenOwnRunning = false;
        ui.statusText.textContent = '進捗接続が切断されました（生成は継続されています。履歴から確認できます）';
        updateSkillGenButton();
        updateReviewButton();
    };
    return ui;
}

// Skills作成開始：アップロード→SSE接続→進捗表示
async function startSkillGeneration() {
    // 他ユーザーの生成を履歴から閲覧中でも、自分の生成は開始できる
    if (state.skillRecordFiles.length === 0 || state.skillGenOwnRunning) return;

    const ui = initSkillGenUI();
    ui.statusText.textContent = 'ReviewRecordをアップロード中...';
    updateReviewButton();

    const formData = new FormData();
    state.skillRecordFiles.forEach(file => formData.append('files', file));

    try {
        const response = await fetch('/api/skills/generate', {
            method: 'POST',
            body: formData
        });
        if (!response.ok) {
            const errorData = await response.json();
            throw new Error(errorData.detail || 'アップロードに失敗しました');
        }
        const result = await response.json();
        state.skillGenTaskId = result.task_id;
        state.skillReviewNumber = result.review_number;
        state.chainedReviewId = null;  // 単体作成（レビューは別途開始）
        // 生成はバックグラウンドで実行（このページのロックのみ、進捗は履歴からも確認可能）
        state.skillGenOwnRunning = true;
        openSkillGenStream(result.task_id);
    } catch (error) {
        showToast(`エラー: ${error.message}`, 'error');
        ui.statusText.textContent = 'エラーが発生しました';
        state.skillGenTaskId = null;
        updateSkillGenButton();
        updateReviewButton();
    }
}

// 指定IDのskill生成タスクをキャンセル（進捗エリア・履歴カード両方から使用）
async function cancelSkillTaskById(taskId) {
    if (!taskId) return;
    try {
        const response = await fetch(`/api/skills/generate/${taskId}/cancel`, { method: 'POST' });
        const data = await response.json();
        if (!response.ok) throw new Error(data.detail || 'キャンセルに失敗しました');
    } catch (error) {
        showToast(`エラー: ${error.message}`, 'error');
    }
}

// スキル生成のキャンセル（キャンセルイベントはSSE経由でUIに反映される）
async function cancelSkillGeneration() {
    await cancelSkillTaskById(state.skillGenTaskId);
}

// skill生成SSEイベント処理
function handleSkillGenEvent(data, ui) {
    const { statusText, countEl, fillEl, categoriesEl, reviewNumberEl } = ui;

    // レビュー番号の表示（スキルセットのバッチ識別用）
    if (data.review_number && reviewNumberEl) {
        reviewNumberEl.style.display = 'block';
        reviewNumberEl.textContent = `スキルセット（レビュー番号）: ${data.review_number}`;
    }

    if (data.type === 'record_start') {
        // ReviewRecordごとにスキル生成する場合：進捗リストを切り替える
        state.skillGenCategories = {};
        renderSkillGenCategories(categoriesEl);
        statusText.textContent =
            `ReviewRecord ${data.index + 1}/${data.total}: ${data.filename} のスキルを生成中...`;
        countEl.textContent = '';
        fillEl.style.width = '0%';
    } else if (data.type === 'status') {
        statusText.textContent = data.message;
    } else if (data.type === 'parse_done') {
        const cats = data.categories || [];
        state.skillGenCategories = {};
        cats.forEach(c => { state.skillGenCategories[c.name] = { status: 'pending', count: c.count }; });
        renderSkillGenCategories(categoriesEl);
        statusText.textContent = `原因区分 ${cats.length}件を検出。スキル生成を開始...`;
    } else if (data.type === 'category_start') {
        if (state.skillGenCategories[data.category]) {
            state.skillGenCategories[data.category].status = 'running';
        }
        renderSkillGenCategories(categoriesEl);
        statusText.textContent = `スキル生成中: ${data.category}（${data.count}件の指摘記録）`;
        if (data.total > 0) {
            countEl.textContent = ` ${data.index + 1}/${data.total}`;
            fillEl.style.width = `${(data.index / data.total) * 100}%`;
        }
    } else if (data.type === 'category_complete') {
        if (state.skillGenCategories[data.category]) {
            state.skillGenCategories[data.category].status = 'done';
            state.skillGenCategories[data.category].filename = data.filename;
        }
        renderSkillGenCategories(categoriesEl);
        if (data.total > 0) {
            fillEl.style.width = `${((data.index + 1) / data.total) * 100}%`;
            countEl.textContent = ` ${data.index + 1}/${data.total}`;
        }
    } else if (data.type === 'category_error') {
        if (state.skillGenCategories[data.category]) {
            state.skillGenCategories[data.category].status = 'error';
        }
        renderSkillGenCategories(categoriesEl);
    } else if (data.type === 'complete') {
        if (state.skillGenSource) {
            state.skillGenSource.close();
            state.skillGenSource = null;
        }
        state.skillGenTaskId = null;
        state.skillGenOwnRunning = false;
        fillEl.style.width = '100%';
        const skills = data.skills || [];
        const errors = data.errors || [];
        const loaded = data.loaded_skills || 0;
        statusText.textContent = `スキル生成完了: ${skills.length}件生成・${loaded}件ロード`
            + (errors.length > 0 ? `（エラー${errors.length}件）` : '');
        countEl.textContent = '';
        renderSkillGenCategories(categoriesEl, true);
        // 生成結果を分類リストに反映（ファイル名等）
        skills.forEach(s => {
            if (state.skillGenCategories[s.cause_category]) {
                state.skillGenCategories[s.cause_category].filename = s.filename;
            }
        });
        renderSkillGenCategories(categoriesEl);
        updateSkillGenButton();
        updateReviewButton();
        if (state.chainedReviewId) {
            // チェーンモード: この新スキルセットでレビューが自動開始される
            statusText.textContent += '。この新スキルセットでレビューを自動開始します';
            showToast(`スキルを${skills.length}件生成しました。レビューを開始します`, 'success');
        } else {
            showToast(`スキルを${skills.length}件生成しました（レビュー番号 ${state.skillReviewNumber}）。AIレビューで使用されます`, 'success');
        }
    } else if (data.type === 'cancelled') {
        if (state.skillGenSource) {
            state.skillGenSource.close();
            state.skillGenSource = null;
        }
        state.skillGenTaskId = null;
        state.skillGenOwnRunning = false;
        statusText.textContent = data.message || 'スキル生成はキャンセルされました';
        countEl.textContent = '';
        updateSkillGenButton();
        updateReviewButton();
        showToast('スキル生成をキャンセルしました', 'info');
        // チェーン先のレビューもキャンセルされる（レビューSSEのcancelledでUI更新）
        if (state.chainedReviewId) {
            state.chainedReviewId = null;
        }
    } else if (data.type === 'error') {
        if (state.skillGenSource) {
            state.skillGenSource.close();
            state.skillGenSource = null;
        }
        state.skillGenTaskId = null;
        state.skillGenOwnRunning = false;
        statusText.textContent = data.message || 'スキル生成中にエラーが発生しました';
        updateSkillGenButton();
        updateReviewButton();
        showToast('スキル生成中にエラーが発生しました', 'error');
    }
}

// 生成対象カテゴリの状態リストを描画
function renderSkillGenCategories(categoriesEl, finished = false) {
    if (!categoriesEl) return;
    categoriesEl.innerHTML = '';
    Object.keys(state.skillGenCategories).forEach(cause => {
        const info = state.skillGenCategories[cause];
        const li = document.createElement('li');
        let mark, cls;
        if (info.status === 'done') {
            mark = '✓'; cls = 'sg-done';
        } else if (info.status === 'running') {
            mark = '…'; cls = 'sg-running';
        } else if (info.status === 'error') {
            mark = '×'; cls = 'sg-error';
        } else {
            mark = '・'; cls = 'sg-pending';
        }
        const fname = info.filename ? ` <small style="color:#059669">→ ${escapeHtml(info.filename)}</small>` : '';
        li.className = `skill-gen-cat ${cls}`;
        li.innerHTML = `<span class="sg-mark">${mark}</span>${escapeHtml(cause)} <small>(${info.count}件)</small>${fname}`;
        categoriesEl.appendChild(li);
    });
}

function updateFileList() {
    const fileListEl = document.getElementById('fileList');
    const fileListItems = document.getElementById('fileListItems');

    if (state.selectedFiles.length === 0) {
        fileListEl.style.display = 'none';
        return;
    }

    fileListEl.style.display = 'block';
    fileListItems.innerHTML = '';

    const hasSkillRecords = state.skillRecordFiles.length > 0;
    state.selectedFiles.forEach((file, index) => {
        const ext = file.name.substring(file.name.lastIndexOf('.')).toLowerCase();
        const icon = getExcelIcon(ext);
        const li = document.createElement('li');
        const pairingRows = [];

        /* [SWI一時無効化：現在モデルがログ解析未対応のため一時コメントアウト。将来再開時に解除]
        if (isSwiFileName(file.name)) {
            const attachedLog = state.fileLogs[index];
            const logHint = attachedLog
                ? 'このログと照合してレビューされます'
                : 'この成績書専用のログzipを選択してください（未選択時は備考記載のみでレビューされます）';
            const logBody = attachedLog
                ? `
                    <span class="log-attached-name">
                        <span class="log-file-icon">ZIP</span>${escapeHtml(attachedLog.name)}
                        <small style="color:#94a3b8">(${formatFileSize(attachedLog.size)})</small>
                    </span>
                    <button class="log-attach-btn" onclick="document.getElementById('logInput-${index}').click()">変更</button>
                    <button class="file-remove" onclick="removeFileLog(${index})" title="削除">×</button>
                `
                : `<button class="log-attach-btn" onclick="document.getElementById('logInput-${index}').click()">ログzipを選択</button>`;
            pairingRows.push(`
                <div class="log-pairing">
                    <span class="log-pairing-label">対応ログ</span>
                    ${logBody}
                    <input type="file" id="logInput-${index}" accept=".zip,.7z" style="display:none" onchange="handleFileLogSelect(event, ${index})">
                    <span class="log-pairing-hint ${attachedLog ? '' : 'warn'}">${logHint}</span>
                </div>
            `);

            const sheetList = state.fileSheets[index];
            if (sheetList && sheetList.length > 0) {
                const selectedSheets = state.fileSheetSelections[index] || sheetList.slice();
                const allSelected = selectedSheets.length === sheetList.length;
                const sheetItems = sheetList.map((s, si) => `
                    <label class="sheet-picker-item">
                        <input type="checkbox" ${selectedSheets.includes(s) ? 'checked' : ''}
                               onchange="toggleSwiSheet(${index}, ${si}, this.checked)">
                        <span>${escapeHtml(s)}</span>
                    </label>`).join('');
                pairingRows.push(`
                    <details class="sheet-picker" ${allSelected ? '' : 'open'}>
                        <summary>対象シート：${allSelected
                            ? `全${sheetList.length}件`
                            : `${selectedSheets.length}/${sheetList.length}件を選択`}</summary>
                        <div class="sheet-picker-body">
                            <label class="sheet-picker-item sheet-picker-all">
                                <input type="checkbox" ${allSelected ? 'checked' : ''}
                                       onchange="toggleAllSwiSheets(${index}, this.checked)">
                                <span>全て選択</span>
                            </label>
                            ${sheetItems}
                        </div>
                    </details>`);
            } else if (state.fileSheetLoading[index]) {
                pairingRows.push(`
                    <div class="log-pairing">
                        <span class="log-pairing-label">対象シート</span>
                        <span class="log-pairing-hint">シート一覧を取得中...</span>
                    </div>`);
            }
        } else */ if (state.availableDomains && state.availableDomains.length > 0) {
            // V2 SWRA仕様書: 業務Domain Skill マルチ選択チェックボックス
            const selectedDomains = state.fileDomains[index] || autoMatchDomainsForFile(file.name);
            state.fileDomains[index] = selectedDomains;
            const chipsHtml = state.availableDomains.map(d => {
                const isChecked = selectedDomains.includes(d.domain_id);
                return `
                    <label class="domain-chip-label ${isChecked ? 'checked' : ''}" title="${escapeHtml(d.description || '')}">
                        <input type="checkbox" ${isChecked ? 'checked' : ''}
                               onchange="toggleFileDomain(${index}, '${escapeHtml(d.domain_id)}', this.checked)">
                        <span>${escapeHtml(d.display_name)}</span>
                    </label>`;
            }).join('');
            pairingRows.push(`
                <div class="domain-picker">
                    <span class="domain-picker-label">適用Domain</span>
                    ${chipsHtml}
                </div>`);
        }

        // ReviewRecordとの対応（1帳票=1 ReviewRecord。このRecordから作ったスキルのみでレビュー）
        if (hasSkillRecords) {
            const assignedRecIdx = state.skillAssignments[index];
            const recUnassigned = assignedRecIdx === undefined;
            const recOptions = ['<option value="">（既存スキルを使用）</option>']
                .concat(state.skillRecordFiles.map((rf, ri) =>
                    `<option value="${ri}" ${assignedRecIdx === ri ? 'selected' : ''}>${ri + 1}. ${escapeHtml(rf.name)}</option>`
                ))
                .join('');
            const recHint = recUnassigned
                ? '未対応です（既存のスキルセットでレビューされます）'
                : 'このReviewRecordから作成したスキルでレビューされます';
            pairingRows.push(`
                <div class="log-pairing">
                    <span class="log-pairing-label">対応ReviewRecord</span>
                    <select class="log-pairing-select" onchange="assignSkillRecord(${index}, this.value)">
                        ${recOptions}
                    </select>
                    <span class="log-pairing-hint ${recUnassigned ? 'warn' : ''}">${recHint}</span>
                </div>
            `);
        }

        if (pairingRows.length > 0) {
            li.classList.add('with-pairing');
            li.innerHTML = `
                <div class="file-row-main">
                    <span><span class="file-icon">${icon}</span>${escapeHtml(file.name)} <small style="color:#94a3b8">(${formatFileSize(file.size)})</small></span>
                    <button class="file-remove" onclick="removeFile(${index})" title="削除">×</button>
                </div>
                ${pairingRows.join('')}
            `;
        } else {
            li.innerHTML = `
                <span><span class="file-icon">${icon}</span>${escapeHtml(file.name)} <small style="color:#94a3b8">(${formatFileSize(file.size)})</small></span>
                <button class="file-remove" onclick="removeFile(${index})" title="削除">×</button>
            `;
        }
        fileListItems.appendChild(li);
    });
}

function getExcelIcon(ext) {
    switch (ext) {
        case '.xlsx': return 'XLSX';
        case '.xlsm': return 'XLSM';
        case '.csv': return 'CSV';
        case '.tsv': return 'TSV';
        default: return 'FILE';
    }
}

function updateReviewButton() {
    const btn = document.getElementById('reviewBtn');
    if (!btn) return;
    const hint = document.getElementById('reviewBtnHint');

    // レビュー実行中はアップロード・再開始ともに不可（案内文は出さない）
    if (state.uploadsLocked) {
        btn.disabled = true;
        btn.textContent = 'レビュー中';
        if (hint) hint.style.display = 'none';
        return;
    }

    // このページで開始したスキル生成中はレビュー開始不可（新スキルセット確定前にレビューが走るのを防ぐ。
    // 履歴から他の生成タスクを閲覧中でも、他ユーザーの生成はロックしない）
    if (state.skillGenOwnRunning) {
        btn.disabled = true;
        btn.textContent = 'レビュー開始';
        if (hint) {
            hint.textContent = 'スキル作成中のためレビューを開始できません。完了後に実施してください';
            hint.style.display = 'block';
        }
        return;
    }

    const hasFiles = state.selectedFiles.length > 0;
    const hasRecords = state.skillRecordFiles.length > 0;
    btn.disabled = !hasFiles;
    if (hasFiles && hasRecords) {
        // チェーンモード: ReviewRecordから新スキルセットを作成 → そのスキルでレビュー
        btn.textContent = 'Skills作成 → レビュー開始';
        if (hint) {
            hint.textContent = 'ReviewRecordから新しいスキルセット（レビュー番号付き）を作成し、完了後にそのスキルでレビューを自動開始します';
            hint.style.display = 'block';
        }
    } else {
        btn.textContent = 'レビュー開始';
        if (hint) hint.style.display = 'none';
    }
}

function formatFileSize(bytes) {
    if (bytes < 1024) return bytes + ' B';
    if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + ' KB';
    return (bytes / (1024 * 1024)).toFixed(1) + ' MB';
}

// ================= レビュー番号表示・アップロードロック =================
// アップロードページに今回のレビュー番号を表示する
function showCurrentReviewNumber(num) {
    const el = document.getElementById('currentReviewNumber');
    if (!el) return;
    if (!num) {
        state.currentReviewNumber = null;
        el.innerHTML = '';
        el.style.display = 'none';
        return;
    }
    state.currentReviewNumber = num;
    el.innerHTML = `レビュー番号: <strong>${escapeHtml(num)}</strong>`;
    el.style.display = 'block';
}

// レビュー開始後はファイル選択・Skills作成・レビュー開始ボタンのブロックごと非表示にする
// （Skill作成の進捗 #skillGenProgress だけはレビュー中も見えるよう CSS で除外する）
function setUploadLocked(locked) {
    state.uploadsLocked = !!locked;
    const controls = document.getElementById('uploadControls');
    if (controls) controls.classList.toggle('upload-locked', state.uploadsLocked);
    ['fileInput', 'skillRecordInput'].forEach(id => {
        const el = document.getElementById(id);
        if (el) el.disabled = state.uploadsLocked;
    });
    updateReviewButton();
}

// ================= レビュー開始 =================
async function startReview() {
    if (state.selectedFiles.length === 0) return;
    if (state.uploadsLocked) {
        showToast('レビュー実行中は新たに開始できません。完了後に実施してください', 'info');
        return;
    }
    // このページで開始したスキル生成中は開始不可（新スキルセット確定前にレビューが走るのを防ぐ）
    if (state.skillGenOwnRunning) {
        showToast('スキル作成中のためレビューを開始できません。完了後に実施してください', 'info');
        return;
    }
    // ReviewRecordを選択している場合は、各帳票との対応付けが必要
    // （別途Skills作成済みのスキルセットを使う場合は対応付け不要）
    if (state.skillRecordFiles.length > 0
            && Object.keys(state.skillAssignments).length === 0
            && !state.skillReviewNumber) {
        showToast('各帳票に対応するReviewRecordを選択してください', 'error');
        return;
    }
    // SWI成績書の対象シートが0件のまま開始しないようチェック
    for (const key of Object.keys(state.fileSheets)) {
        const all = state.fileSheets[key];
        if (!all || all.length === 0) continue;
        const selected = state.fileSheetSelections[key];
        if (!selected || selected.length === 0) {
            const idx = parseInt(key, 10);
            const f = state.selectedFiles[idx];
            showToast(`「${f ? f.name : 'SWI成績書'}」の対象シートを1つ以上選択してください`, 'error');
            return;
        }
    }

    // レビュー開始後はアップロード操作をロック（完了時のみ解除。キャンセル/エラーでは解除しない）
    setUploadLocked(true);

    const loadingOverlay = document.getElementById('loadingOverlay');
    const loadingText = document.getElementById('loadingText');

    // アップロード中の表示（オーバーレイはアップロード phase のみ）
    loadingOverlay.style.display = 'flex';
    loadingText.innerHTML = 'ファイルをアップロード中...<br>お待ちください';

    const formData = new FormData();
    state.selectedFiles.forEach(file => {
        formData.append('files', file);
    });
    // SWIレビュー用：成績書ごとに個別添付されたログzip（1成績書=1ログ）
    const logFileIndexes = Object.keys(state.fileLogs)
        .map(k => parseInt(k, 10))
        .filter(i => state.fileLogs[i])
        .sort((a, b) => a - b);
    if (logFileIndexes.length > 0) {
        const logMap = {};
        logFileIndexes.forEach((fileIdx, pos) => {
            logMap[fileIdx] = pos;
            formData.append('log_files', state.fileLogs[fileIdx]);
        });
        formData.append('log_map', JSON.stringify(logMap));
    }
    // SWIレビュー対象シート（全シート選択時は送信せず、バックエンドの既定=全シートに任せる）
    const sheetMap = {};
    Object.keys(state.fileSheets).forEach(k => {
        const all = state.fileSheets[k];
        const selected = state.fileSheetSelections[k];
        if (all && all.length > 0 && selected && selected.length > 0
                && selected.length < all.length) {
            sheetMap[k] = selected;
        }
    });
    if (Object.keys(sheetMap).length > 0) {
        formData.append('sheet_map', JSON.stringify(sheetMap));
    }
    // 添加thinking模式开关参数与 V2 Domain/スケジュール設定
    formData.append('thinking_enabled', state.thinkingEnabled ? 'true' : 'false');
    formData.append('schedule_mode', state.scheduleMode || 'immediate');
    if (Object.keys(state.fileDomains || {}).length > 0) {
        formData.append('domain_map', JSON.stringify(state.fileDomains));
    }

    // チェーンモード: ReviewRecordを同時送信 → 各帳票は対応するReviewRecordから
    // 作成したスキルセットのみでレビュー（1帳票=1 ReviewRecord）
    const isChained = state.skillRecordFiles.length > 0
        && Object.keys(state.skillAssignments).length > 0;
    if (isChained) {
        state.skillRecordFiles.forEach(file => formData.append('skill_files', file));
        formData.append('skill_map', JSON.stringify(state.skillAssignments));
    } else if (state.skillReviewNumber) {
        // 直近に作成したスキルセットのレビュー番号を指定（他ユーザーの新バッチに影響されない）
        formData.append('skill_review_number', state.skillReviewNumber);
    }

    try {
        // 第一步：上传文件，获取review_id
        const uploadResponse = await fetch('/api/upload', {
            method: 'POST',
            body: formData
        });

        if (!uploadResponse.ok) {
            const errorData = await uploadResponse.json();
            throw new Error(errorData.detail || 'アップロードに失敗しました');
        }

        const uploadResult = await uploadResponse.json();
        const reviewId = uploadResult.review_id;
        const totalSteps = uploadResult.total_steps;

        // アップロードページに今回のレビュー番号を表示
        showCurrentReviewNumber(uploadResult.review_number || uploadResult.skill_review_number);

        // アップロード完了後、オーバーレイを非表示にしてマイルストーンバーに切り替え
        loadingOverlay.style.display = 'none';

        // 多ファイル情報（順次レビュー：1ファイル完了後に次のファイルへ）
        state.batchFileTotal = uploadResult.num_files || 1;
        state.currentFileIndex = 0;

        // レビュー表示を初期化（既存の指摘をクリア）
        prepareReviewView();

        if (uploadResult.chained) {
            // ===== チェーンモード: スキル作成 → 完了後にその新スキルセットでレビュー =====
            state.skillGenTaskId = uploadResult.skill_task_id;
            state.skillReviewNumber = uploadResult.review_number;
            state.chainedReviewId = reviewId;

            // スキル作成の進捗表示（skillGenProgress）+ レビュー待機表示
            openSkillGenStream(uploadResult.skill_task_id);
            document.getElementById('milestoneProgress').style.display = 'block';
            updateMilestoneStatus(`スキルセット ${uploadResult.review_number} を作成中...完了後にレビューが自動開始されます`);

            // レビューSSEにも接続（waiting_skillsの間はハートビート、開始時にreview_startが届く）
            connectReviewStream(reviewId);

            // 選択ファイルをクリア（このタスクで消費されるため）
            state.selectedFiles = [];
            state.fileLogs = {};
            state.fileSheets = {};
            state.fileSheetSelections = {};
            state.fileSheetLoading = {};
            state.skillRecordFiles = [];
            state.skillAssignments = {};
            state.fileDomains = {};
            state.reviewFormData = null;
            updateFileList();
            updateSkillRecordFileList();
            updateReviewButton();
            return;
        }

        // ===== 通常モード =====
        // マイルストーンバー初期化（先頭ファイルのchunk数で初期化、file_startで都度再初期化）
        if (totalSteps > 0) {
            const firstGroup = (uploadResult.file_groups && uploadResult.file_groups.length > 0)
                ? uploadResult.file_groups[0]
                : null;
            const firstFileChunks = firstGroup ? firstGroup.num_chunks : uploadResult.num_chunks;
            const firstFileIsSwi = firstGroup ? !!firstGroup.is_swi : false;
            const firstFileSteps = (firstGroup && firstGroup.total_steps)
                || (state.batchFileTotal === 1 ? totalSteps : 0);
            initMilestones(uploadResult.skill_names, firstFileChunks, uploadResult.parallel_workers, firstFileIsSwi, firstFileSteps);
            document.getElementById('milestoneProgress').style.display = 'block';
            updateFileLabel(0, state.batchFileTotal, uploadResult.filenames && uploadResult.filenames[0]);
        } else {
            hideMilestones();
        }

        state.reviewFormData = formData;  // SSE失敗時のフォールバック用

        // 第二步：通过SSE接收进度和结果
        connectReviewStream(reviewId);

    } catch (error) {
        showToast(`エラー: ${error.message}`, 'error');
        loadingOverlay.style.display = 'none';
        hideMilestones();
        setUploadLocked(false);
    }
}

// レビュー結果表示エリアを初期化（新規レビュー開始・履歴からの再接続共通）
function prepareReviewView() {
    // 重置流式状态：清空已有点摘，显示结果容器，禁用下载按钮
    state.currentPoints = [];
    state.currentFilter = 'all';
    state.recordExcelFilename = null;
    state.recordExcelFilenameCn = null;
    state.isReviewComplete = false;  // 标记review是否完成（未完成时禁用下载）
    state.chunkErrorCount = 0;       // 统计chunk错误数
    state.seenPointIds = new Set();  // 重连重放时的指摘去重
    // 多ファイル状態をリセット
    state.batchFileTotal = state.batchFileTotal || 0;  // startReviewで設定済みの場合は維持
    state.currentFileIndex = 0;
    state.fileSessions = {};
    state.fileExcelNames = {};
    state.fileExcelNamesCn = {};
    state.batchFiles = [];
    // 显示review结果区域（空的，等待流式追加）
    const reviewResult = document.getElementById('reviewResult');
    reviewResult.style.display = 'block';
    // 初始化统计和过滤按钮
    updateStats(state.currentPoints);
    document.querySelectorAll('.filter-btn').forEach(btn => {
        btn.classList.toggle('active', btn.dataset.filter === 'all');
    });
    // 初始化空的指摘列表，显示"レビュー中..."提示
    const pointsList = document.getElementById('pointsList');
    pointsList.innerHTML = '<p class="empty-message" id="reviewingMessage">AIレビュー中...指摘が生成されると順次表示されます</p>';
    // 禁用下载按钮（review完成前不允许下载）＋多ファイル下载領域をクリア
    const downloadBtn = document.getElementById('downloadRecordBtn');
    downloadBtn.style.display = 'none';
    downloadBtn.disabled = true;
    downloadBtn.classList.add('btn-disabled');
    const downloadBtnCn = document.getElementById('downloadRecordBtnCn');
    if (downloadBtnCn) downloadBtnCn.style.display = 'none';
    const fileDownloads = document.getElementById('fileDownloads');
    if (fileDownloads) {
        fileDownloads.innerHTML = '';
        fileDownloads.style.display = 'none';
    }
}

// ================= SSE接続（新規レビュー・履歴からの再接続共通） =================
function connectReviewStream(reviewId) {
    // 既存のSSE接続があれば閉じる
    if (state.eventSource) {
        state.eventSource.close();
        state.eventSource = null;
    }

    state.currentReviewId = reviewId;

    // キャンセルボタンを表示（レビュー中のみ）
    const cancelBtn = document.getElementById('cancelReviewBtn');
    if (cancelBtn) cancelBtn.style.display = 'inline-flex';

    const eventSource = new EventSource(`/api/review-stream/${reviewId}`);
    state.eventSource = eventSource;

    eventSource.onmessage = function(event) {
        const data = JSON.parse(event.data);

        if (data.type === 'review_start') {
            // レビュー開始メタデータ（チェーンモード/再接続時の進捗表示初期化用。
            // 通常モードはアップロード応答で初期化済みだが、同じパラメータでの
            // 再初期化のため問題ない。progressイベントより前に届く）
            state.batchFileTotal = data.num_files || 1;
            state.currentFileIndex = 0;
            if (data.skill_review_number) {
                state.skillReviewNumber = data.skill_review_number;
            }
            if (data.review_number) {
                showCurrentReviewNumber(data.review_number);
            }
            const firstSteps = data.file_total_steps || ((data.num_files || 1) === 1 ? data.total_steps : 0);
            initMilestones(data.skill_names, data.num_chunks, data.parallel_workers, data.is_swi, firstSteps);
            document.getElementById('milestoneProgress').style.display = 'block';
            updateFileLabel(0, data.num_files, (data.filenames || [])[0]);
        } else if (data.type === 'file_start') {
            // 多ファイル順次レビュー：次のファイルのレビュー開始
            // （単一ファイルの場合は初期化済みなので何もしない）
            if (data.file_total > 1) {
                state.currentFileIndex = data.file_index;
                state.batchFileTotal = data.file_total;
                // マイルストーンをこのファイルの総ステップ数で再初期化
                initMilestones(
                    (data.skill_names && data.skill_names.length > 0)
                        ? data.skill_names
                        : (milestoneState.skillNames || []),
                    data.file_chunks,
                    milestoneState.parallelWorkers,
                    data.is_swi,
                    data.file_total_steps
                );
                updateFileLabel(data.file_index, data.file_total, data.file_name);
                // 全体進捗バーはfile_start時点（前ファイル完了分）を反映
                if (data.overall_total > 0) {
                    updateOverallProgressBarRaw(data.overall_step, data.overall_total);
                }
                showToast(`ファイル ${data.file_index + 1}/${data.file_total}「${data.file_name}」のレビューを開始しました`, 'info');
            }
            // SWIレビュー時：ログzipとの照合内容をファイルラベルに表示
            if (data.is_swi) {
                const logLabel = document.getElementById('fileProgressLabel');
                if (logLabel && logLabel.style.display !== 'none' && data.log_filename) {
                    const shortLog = data.log_filename.length > 18
                        ? data.log_filename.substring(0, 15) + '...' : data.log_filename;
                    logLabel.title = `対応ログ: ${data.log_filename}`;
                    logLabel.textContent = `${logLabel.textContent} ／ログ: ${shortLog}`;
                }
                if (data.num_cases !== undefined && data.num_cases !== null
                        && !milestoneState.isCaseParallel) {
                    updateMilestoneStatus(`SWIレビュー中: テストケース ${data.num_cases}件`);
                }
            }
        } else if (data.type === 'progress') {
            // スキル進捗を更新（バックエンドのskills_progressスナップショットで並列表示）
            // 多ファイル時はファイル情報・全体進捗も合わせて渡す
            const fileCtx = (data.file_total && data.file_total > 1) ? data : null;
            updateSkillsProgress(data.skills_progress, data.step, fileCtx);
        } else if (data.type === 'heartbeat') {
            // 心跳，保持连接 - UI更新なし
        } else if (data.type === 'points') {
            // 流式接收指摘：每完成一个chunk就追加显示该chunk的指摘（ファイル名を付与）
            if (data.points && data.points.length > 0) {
                // SSE再接続時のリプレイ重複を防止（IDベースでフィルタ）
                const newPoints = data.points.filter(p => !state.seenPointIds.has(p.id));
                if (newPoints.length === 0) return;
                newPoints.forEach(p => {
                    state.seenPointIds.add(p.id);
                    // ファイル属性を付与（多ファイル表示・状態更新ルーティング用）
                    if (data.file_index !== undefined) p._fileIndex = data.file_index;
                    if (data.file_name) p._fileName = data.file_name;
                });

                // 移除"レビュー中..."提示（如果存在）
                const reviewingMsg = document.getElementById('reviewingMessage');
                if (reviewingMsg) reviewingMsg.remove();

                // 追加点摘到state
                state.currentPoints = state.currentPoints.concat(newPoints);

                // 增量渲染：只追加新的点摘卡片，不重新渲染整个列表
                appendPointsToUI(newPoints);

                // 更新统计
                updateStats(state.currentPoints);
            }
        } else if (data.type === 'chunk_error') {
            // 失敗したchunkも1タスク完了として、バックエンドから届く次のprogressイベントで
            // スナップショットが更新されるため、ここではエラーカウントとトースト表示のみ行う
            state.chunkErrorCount = (state.chunkErrorCount || 0) + 1;
            // 提取skill的日文名称
            let skillDisplayName = data.skill_name || '';
            if (skillDisplayName.includes('・')) {
                skillDisplayName = skillDisplayName.split('・')[0].trim();
            }
            const chunkLabel = data.chunk_label || '';
            // 用toast通知用户某个chunk失败（不阻断整体review）
            showToast(`[${skillDisplayName}] ${chunkLabel} のレビューに失敗しました（3回再試行済み）`, 'error');
        } else if (data.type === 'file_error') {
            // 1ファイル分のレビュー失敗（次のファイルへ継続される）
            showToast(`「${data.file_name}」のレビューに失敗しました。次のファイルへ進みます`, 'error');
        } else if (data.type === 'file_complete') {
            // 1ファイル分のレビュー完了（session・Excelが確定、履歴に個別表示される）
            if (data.file_index !== undefined) {
                if (data.session_id) state.fileSessions[data.file_index] = data.session_id;
                if (data.record_excel_filename) state.fileExcelNames[data.file_index] = data.record_excel_filename;
                if (data.record_excel_filename_cn) state.fileExcelNamesCn[data.file_index] = data.record_excel_filename_cn;
            }
            if (data.message) showToast(data.message, 'success');
        } else if (data.type === 'complete') {
            // 完成！关闭SSE连接
            eventSource.close();
            state.eventSource = null;

            // 全マイルストーン完了表示
            markAllMilestonesCompleted();
            let completeStatusText = `レビュー完了: ${data.total_count}件の指摘を生成`;
            if (state.chunkErrorCount > 0) {
                completeStatusText = `レビュー完了（${state.chunkErrorCount}件エラー）: ${data.total_count}件の指摘`;
            }
            updateMilestoneStatus(completeStatusText);

            const files = data.files || [];
            state.isReviewComplete = true;
            state.currentReviewId = null;
            state.reviewFormData = null;
            state.chainedReviewId = null;  // チェーン（スキル作成→レビュー）完了
            state.batchFiles = files;

            if (files.length === 1 && files[0].session_id) {
                // 単一ファイル：従来通り単一session・単一ダウンロードボタン
                state.currentSessionId = files[0].session_id;
                state.recordExcelFilename = data.record_excel_filename || files[0].record_excel_filename;
                state.recordExcelFilenameCn = data.record_excel_filename_cn || files[0].record_excel_filename_cn;
                if (files[0].record_excel_filename) {
                    state.fileExcelNames[files[0].file_index || 0] = files[0].record_excel_filename;
                }
                if (files[0].record_excel_filename_cn) {
                    state.fileExcelNamesCn[files[0].file_index || 0] = files[0].record_excel_filename_cn;
                }
            } else if (files.length > 1) {
                // 複数ファイル：指摘の状態更新はファイル別sessionへルーティング、
                // ダウンロードはファイル別チップで提供（履歴にも1ファイル=1セッションで表示）
                state.currentSessionId = null;
                state.recordExcelFilename = null;
                files.forEach(f => {
                    if (f.session_id && f.file_index !== undefined) {
                        state.fileSessions[f.file_index] = f.session_id;
                    }
                    if (f.record_excel_filename && f.file_index !== undefined) {
                        state.fileExcelNames[f.file_index] = f.record_excel_filename;
                    }
                    if (f.record_excel_filename_cn && f.file_index !== undefined) {
                        state.fileExcelNamesCn[f.file_index] = f.record_excel_filename_cn;
                    }
                });
                renderFileDownloads(files);
            } else {
                state.currentSessionId = data.session_id;
                state.recordExcelFilename = data.record_excel_filename;
            }

            // 启用下载按钮（単一ファイルでExcelが生成された場合のみ）
            const downloadBtn = document.getElementById('downloadRecordBtn');
            if (state.recordExcelFilename) {
                downloadBtn.style.display = 'inline-block';
                downloadBtn.dataset.filename = state.recordExcelFilename;
                downloadBtn.disabled = false;
                downloadBtn.classList.remove('btn-disabled');
            } else {
                downloadBtn.style.display = 'none';
            }
            // 中国語版ダウンロードボタン
            const downloadBtnCn = document.getElementById('downloadRecordBtnCn');
            if (downloadBtnCn) {
                if (state.recordExcelFilenameCn) {
                    downloadBtnCn.style.display = 'inline-block';
                    downloadBtnCn.dataset.filename = state.recordExcelFilenameCn;
                    downloadBtnCn.disabled = false;
                } else {
                    downloadBtnCn.style.display = 'none';
                }
            }

            // 如果review过程中没有生成任何指摘，显示空消息
            if (state.currentPoints.length === 0) {
                const pointsList = document.getElementById('pointsList');
                let emptyMsg = '指摘は生成されませんでした';
                if (state.chunkErrorCount > 0) {
                    emptyMsg = `全てのチャンクのレビューに失敗しました（${state.chunkErrorCount}件のエラー）。AIモデルにアクセスできない可能性があります。`;
                }
                pointsList.innerHTML = `<p class="empty-message">${emptyMsg}</p>`;
            }

            // 最终渲染一次（确保过滤状态正确）
            renderPoints(state.currentPoints);

            // 根据是否有错误调整完成消息
            let message = data.message;
            if (state.chunkErrorCount > 0) {
                message += `（${state.chunkErrorCount}件のチャンクでエラーが発生しました）`;
            }
            showToast(message, state.chunkErrorCount > 0 ? 'info' : 'success');

            // ファイル選択をリセット（ログzip・紐付けもリセット）
            state.selectedFiles = [];
            state.fileLogs = {};
            state.fileSheets = {};
            state.fileSheetSelections = {};
            state.fileSheetLoading = {};
            state.skillRecordFiles = [];
            state.skillAssignments = {};
            state.fileDomains = {};
            state.skillReviewNumber = null;
            updateFileList();
            updateSkillRecordFileList();
            // レビュー完了：アップロードロックを解除
            setUploadLocked(false);
            updateReviewButton();

            // キャンセルボタンを非表示
            hideCancelReviewBtn();

            // 履歴タブが開いている場合は更新（レビュー完了を反映）
            refreshHistoryIfVisible();

        } else if (data.type === 'paused_window') {
            // V2 夜間ウィンドウ待機 / 朝08:00一時停止（断点保存済み）
            eventSource.close();
            state.eventSource = null;
            state.currentReviewId = null;
            state.reviewFormData = null;
            hideCancelReviewBtn();
            setUploadLocked(false);
            updateMilestoneStatus(data.message || '夜間ウィンドウ外のため一時停止しました（断点保存済み）');
            const mp = document.getElementById('milestoneProgress');
            if (mp) {
                const sp = mp.querySelector('.milestone-spinner');
                if (sp) sp.style.display = 'none';
            }
            showToast(data.message || '一時停止しました。履歴タブの「今すぐ再開」から続行できます', 'info');
            refreshHistoryIfVisible();
        } else if (data.type === 'cancelled') {
            // レビューがキャンセルされた（完了済みファイルのsession・Excelは履歴から参照可能）
            handleReviewCancelled(true);
        } else if (data.type === 'error') {
            // 整体错误
            eventSource.close();
            state.eventSource = null;
            state.currentReviewId = null;
            state.reviewFormData = null;
            hideCancelReviewBtn();
            setUploadLocked(false);
            showToast(`エラー: ${data.message}`, 'error');
            updateMilestoneStatus(`エラーが発生しました`);
            refreshHistoryIfVisible();
        }
    };

    eventSource.onerror = function(event) {
        eventSource.close();
        state.eventSource = null;
        // SSE接続エラー時：新規レビュー開始直後のみ旧同期インターフェースにフォールバック
        // （履歴からの再接続時はレビューが既にバックエンドで実行中のため再アップロードしない）
        if (state.currentReviewId && state.reviewFormData) {
            console.error('SSE连接错误，尝试同步接口回退');
            // フォールバック時はマイルストーン非表示（同期モードでは進捗表示不可）
            hideMilestones();
            hideCancelReviewBtn();
            const loadingOverlay = document.getElementById('loadingOverlay');
            fallbackSyncReview(state.reviewFormData, loadingOverlay);
        } else if (state.currentReviewId) {
            // 再接続時のエラー：キャンセルボタンを隠してエラー通知のみ
            hideCancelReviewBtn();
            showToast('レビュー進捗の接続が切断されました。履歴から再度開いてください', 'error');
            state.currentReviewId = null;
        }
    };
}

// ================= レビューキャンセル =================
async function cancelCurrentReview() {
    if (!state.currentReviewId) return;
    await cancelTask(state.currentReviewId);
}

async function cancelTask(reviewId) {
    if (!reviewId) return;
    try {
        const response = await fetch(`/api/review-tasks/${reviewId}/cancel`, { method: 'POST' });
        const data = await response.json();
        if (!response.ok) {
            throw new Error(data.detail || 'キャンセルに失敗しました');
        }

        // UIをキャンセル状態に更新（SSEのcancelledメッセージが届かない場合にも備える）
        handleReviewCancelled(true);

        // 履歴タブが開いている場合は更新（キャンセル状態を反映）
        refreshHistoryIfVisible();
    } catch (error) {
        showToast(`エラー: ${error.message}`, 'error');
    }
}

// キャンセル時のUI処理（SSE経由・キャンセルAPI経由の両方から呼ばれる。冪等）
function handleReviewCancelled(showToastMsg) {
    if (state.eventSource) {
        state.eventSource.close();
        state.eventSource = null;
    }
    state.currentReviewId = null;
    state.reviewFormData = null;
    // チェーン（スキル作成→レビュー）のキャンセル時は対応関係をクリア
    if (state.chainedReviewId) {
        state.chainedReviewId = null;
    }

    // キャンセルボタンを非表示にし、新しいレビューを開始できるようロック解除
    hideCancelReviewBtn();
    setUploadLocked(false);

    // 進捗表示をキャンセル状態に更新
    updateMilestoneStatus('レビューはキャンセルされました');

    const milestoneProgress = document.getElementById('milestoneProgress');
    if (milestoneProgress) {
        milestoneProgress.classList.add('cancelled');
        const spinner = milestoneProgress.querySelector('.milestone-spinner');
        if (spinner) spinner.style.display = 'none';
    }

    if (showToastMsg) {
        showToast('レビューをキャンセルしました', 'info');
    }
}

function hideCancelReviewBtn() {
    const cancelBtn = document.getElementById('cancelReviewBtn');
    if (cancelBtn) cancelBtn.style.display = 'none';
}

// ================= 流式追加指摘到UI =================
function appendPointsToUI(newPoints) {
    const pointsList = document.getElementById('pointsList');

    // 如果当前过滤不是"全て"，则不直接追加（用户可能在看某个特定状态）
    // 这种情况下，等review完成后最终渲染会处理
    if (state.currentFilter !== 'all') {
        return;
    }

    // 逐个追加新点摘卡片（带淡入动画）
    newPoints.forEach(point => {
        const card = createPointCard(point);
        card.classList.add('point-card-new');  // 添加新卡片动画类
        pointsList.appendChild(card);
    });
}

// 旧版同步接口回退（SSE不可用时）
async function fallbackSyncReview(formData, loadingOverlay) {
    const loadingText = document.getElementById('loadingText');
    loadingText.innerHTML = 'AIレビュー中...（同期モード）<br>お待ちください';
    loadingOverlay.style.display = 'flex';

    try {
        const response = await fetch('/api/upload-and-review', {
            method: 'POST',
            body: formData
        });

        if (!response.ok) {
            const errorData = await response.json();
            throw new Error(errorData.detail || 'レビューに失敗しました');
        }

        const result = await response.json();
        state.currentSessionId = result.session_id;
        state.currentPoints = result.points;
        state.currentFilter = 'all';
        state.recordExcelFilename = result.record_excel_filename;
        state.isReviewComplete = true;  // 同步模式下完成时启用下载

        displayReviewResult(result);
        showToast(result.message, 'success');

        state.selectedFiles = [];
        updateFileList();
        updateReviewButton();

    } catch (error) {
        showToast(`エラー: ${error.message}`, 'error');
    } finally {
        loadingOverlay.style.display = 'none';
    }
}

// ================= レビュー結果表示 =================
function displayReviewResult(result) {
    // 履歴セッション表示時はマイルストーン進捗バーを非表示
    hideMilestones();

    const reviewResult = document.getElementById('reviewResult');
    reviewResult.style.display = 'block';

    updateStats(result.points);

    document.querySelectorAll('.filter-btn').forEach(btn => {
        btn.classList.toggle('active', btn.dataset.filter === 'all');
    });
    state.currentFilter = 'all';

    renderPoints(result.points);

    // 単一sessionの表示なのでファイル別ダウンロード領域はクリア
    const fileDownloads = document.getElementById('fileDownloads');
    if (fileDownloads) {
        fileDownloads.innerHTML = '';
        fileDownloads.style.display = 'none';
    }

    // 显示下载AIReviewRecord按钮
    const downloadBtn = document.getElementById('downloadRecordBtn');
    if (result.record_excel_filename) {
        downloadBtn.style.display = 'inline-block';
        downloadBtn.dataset.filename = result.record_excel_filename;
        downloadBtn.disabled = false;
        downloadBtn.classList.remove('btn-disabled');
    } else {
        downloadBtn.style.display = 'none';
    }
    // 中国語版ダウンロードボタン
    const downloadBtnCn = document.getElementById('downloadRecordBtnCn');
    if (downloadBtnCn) {
        if (result.record_excel_filename_cn) {
            downloadBtnCn.style.display = 'inline-block';
            downloadBtnCn.dataset.filename = result.record_excel_filename_cn;
            downloadBtnCn.disabled = false;
        } else {
            downloadBtnCn.style.display = 'none';
        }
    }
}

// ================= 多ファイルreview完了時：ファイル別AIReviewRecordダウンロード =================
function renderFileDownloads(files) {
    const container = document.getElementById('fileDownloads');
    if (!container) return;

    container.innerHTML = '';
    const downloadable = files.filter(f => f.record_excel_filename);
    if (downloadable.length === 0) {
        container.style.display = 'none';
        return;
    }

    const title = document.createElement('div');
    title.className = 'file-downloads-title';
    title.textContent = 'ファイル別AIReviewRecordダウンロード';
    container.appendChild(title);

    const chips = document.createElement('div');
    chips.className = 'file-downloads-list';
    downloadable.forEach(f => {
        const chip = document.createElement('button');
        chip.className = 'file-download-chip';
        chip.title = f.record_excel_filename;
        const shortName = f.filename && f.filename.length > 30
            ? f.filename.substring(0, 27) + '...' : (f.filename || f.record_excel_filename);
        chip.innerHTML = `<span class="file-download-chip-name">${escapeHtml(shortName)}</span>
            <span class="file-download-chip-count">${f.points_count || 0}件</span>
            <span class="file-download-chip-icon">⬇</span>`;
        chip.onclick = () => downloadFileExcel(f.file_index, f.record_excel_filename);
        chips.appendChild(chip);

        // 中国語版（RecordListの指摘本文のみ中国語）
        if (f.record_excel_filename_cn) {
            const chipCn = document.createElement('button');
            chipCn.className = 'file-download-chip cn';
            chipCn.title = f.record_excel_filename_cn;
            chipCn.innerHTML = `<span class="file-download-chip-name">${escapeHtml(shortName)}</span>
                <span class="file-download-chip-count">中文</span>
                <span class="file-download-chip-icon">⬇</span>`;
            chipCn.onclick = () => downloadFileExcel(f.file_index, f.record_excel_filename_cn);
            chips.appendChild(chipCn);
        }
    });
    container.appendChild(chips);
    container.style.display = 'block';
}

function _buildRecordDownloadUrl(filename) {
    return '/api/download-record/' + String(filename).split('/').map(encodeURIComponent).join('/');
}

function _downloadBaseName(filename) {
    return String(filename).split('/').pop() || filename;
}

function downloadFileExcel(fileIndex, filename) {
    if (!filename) {
        // file_indexからstateのマッピングを参照
        filename = state.fileExcelNames && state.fileExcelNames[fileIndex];
    }
    if (!filename) {
        showToast('このファイルのAIReviewRecordは生成されていません', 'error');
        return;
    }
    const downloadUrl = _buildRecordDownloadUrl(filename);
    const a = document.createElement('a');
    a.href = downloadUrl;
    a.download = _downloadBaseName(filename);
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);

    showToast('AIReviewRecord Excelをダウンロードしました', 'success');
}

// ================= AIReviewRecord Excel下载 =================
function downloadRecordExcel() {
    // review未完成时禁止下载
    if (state.isReviewComplete === false) {
        showToast('レビューが完了するまでダウンロードできません。少々お待ちください。', 'info');
        return;
    }
    const filename = document.getElementById('downloadRecordBtn').dataset.filename;
    if (!filename) {
        showToast('AIReviewRecordファイルが生成されていません', 'error');
        return;
    }

    // 直接通过URL下载
    const downloadUrl = _buildRecordDownloadUrl(filename);
    const a = document.createElement('a');
    a.href = downloadUrl;
    a.download = _downloadBaseName(filename);
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);

    showToast('AIReviewRecord Excelをダウンロードしました', 'success');
}

// 中国語版AIReviewRecordのダウンロード
function downloadRecordExcelCn() {
    if (state.isReviewComplete === false) {
        showToast('レビューが完了するまでダウンロードできません。少々お待ちください。', 'info');
        return;
    }
    const btn = document.getElementById('downloadRecordBtnCn');
    const filename = btn && btn.dataset.filename;
    if (!filename) {
        showToast('中国語版AIReviewRecordが生成されていません', 'error');
        return;
    }
    const downloadUrl = _buildRecordDownloadUrl(filename);
    const a = document.createElement('a');
    a.href = downloadUrl;
    a.download = _downloadBaseName(filename);
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);

    showToast('AIReviewRecord 中国語版をダウンロードしました', 'success');
}

function updateStats(points) {
    const statsEl = document.getElementById('resultStats');
    const counts = {
        '未対応': 0,
        '対応完了': 0,
        '修正不要': 0,
        '誤指摘': 0
    };
    points.forEach(p => counts[p.status]++);

    statsEl.innerHTML = `
        <span class="stat-badge pending">未対応 ${counts['未対応']}</span>
        <span class="stat-badge completed">対応完了 ${counts['対応完了']}</span>
        <span class="stat-badge unnecessary">修正不要 ${counts['修正不要']}</span>
        <span class="stat-badge incorrect">誤指摘 ${counts['誤指摘']}</span>
    `;
}

function renderPoints(points) {
    const pointsList = document.getElementById('pointsList');
    pointsList.innerHTML = '';

    const filteredPoints = state.currentFilter === 'all' 
        ? points 
        : points.filter(p => p.status === state.currentFilter);

    if (filteredPoints.length === 0) {
        pointsList.innerHTML = '<p class="empty-message">該当する指摘がありません</p>';
        return;
    }

    filteredPoints.forEach(point => {
        const card = createPointCard(point);
        pointsList.appendChild(card);
    });
}

function _escapeJsSingleQuoted(val) {
    return escapeHtml(String(val == null ? '' : val).replace(/\\/g, '\\\\').replace(/'/g, "\\'"));
}

function createPointCard(point) {
    const safeStatusClass = ['未対応', '対応完了', '修正不要', '誤指摘'].includes(point.status)
        ? point.status
        : '未対応';
    const safeSeverityClass = ['高', '中', '低'].includes(point.severity)
        ? point.severity
        : '中';

    const card = document.createElement('div');
    card.className = `point-card status-${safeStatusClass}`;
    card.id = `point-${String(point.id || '').replace(/[^A-Za-z0-9_-]/g, '_')}`;

    const isPending = point.status === '未対応';

    // 多ファイルreview時：指摘が属するファイルのバッジを表示
    // （_fileName=SSE受信時に付与、file_name=履歴タスクの部分出力に含まれる）
    const fileLabel = point._fileName || point.file_name;
    const fileBadge = (fileLabel && state.batchFileTotal > 1)
        ? `<span class="point-file-badge" title="${escapeHtml(fileLabel)}">${escapeHtml(fileLabel)}</span>`
        : '';
    const voteBadge = (point.vote_count && point.vote_count > 1)
        ? `<span class="point-vote-badge">信頼度 ${Math.round((point.confidence || 0) * 100)}% (${Number(point.vote_count)}票)</span>`
        : '';
    const rejectReasonHtml = point.reject_reason
        ? `<div class="point-reject-reason"><strong>誤指摘理由：</strong>${escapeHtml(point.reject_reason)}</div>`
        : '';

    const safeDescHtml = escapeHtml(point.description).replace(/\n/g, '<br>');
    const safeSugHtml = point.suggestion ? escapeHtml(point.suggestion).replace(/\n/g, '<br>') : '';
    const safePidJs = _escapeJsSingleQuoted(point.id);

    card.innerHTML = `
        <div class="point-header">
            <span class="point-severity severity-${safeSeverityClass}">${escapeHtml(point.severity)}</span>
            <span class="point-category">${escapeHtml(point.category)}</span>
            ${fileBadge}
            ${voteBadge}
            <span class="point-location">${escapeHtml(point.location)}</span>
            <span class="point-status-badge status-${safeStatusClass}">${escapeHtml(point.status)}</span>
        </div>
        <div class="point-body">
            <div class="point-description">${safeDescHtml}</div>
            ${safeSugHtml ? `
                <div class="point-suggestion">
                    <div class="point-suggestion-label">修正提案</div>
                    ${safeSugHtml}
                </div>
            ` : ''}
            ${rejectReasonHtml}
        </div>
        <div class="point-actions">
            ${isPending ? `
                <button class="btn btn-success btn-small" onclick="updateStatus('${safePidJs}', '対応完了')">対応完了</button>
                <button class="btn btn-neutral btn-small" onclick="updateStatus('${safePidJs}', '修正不要')">修正不要</button>
                <button class="btn btn-danger btn-small" onclick="updateStatus('${safePidJs}', '誤指摘')">誤指摘</button>
            ` : `
                <button class="btn btn-secondary btn-small" onclick="updateStatus('${safePidJs}', '未対応')">未対応に戻す</button>
            `}
        </div>
    `;

    return card;
}

// ================= 指摘状態更新 =================
async function updateStatus(pointId, newStatus) {
    // 指摘が属するファイルのsessionを特定（多ファイルreview時はファイル別sessionへルーティング）
    const point = state.currentPoints.find(p => p.id === pointId);
    let sessionId = state.currentSessionId;
    if (!sessionId && point) {
        const fileIndex = point._fileIndex !== undefined ? point._fileIndex
            : (point.file_index !== undefined ? point.file_index : null);
        if (fileIndex !== null && state.fileSessions && state.fileSessions[fileIndex]) {
            sessionId = state.fileSessions[fileIndex];
        }
    }
    if (!sessionId) {
        showToast('この指摘のレビューセッションはまだ確定していません（ファイルのレビュー完了までお待ちください）', 'info');
        return;
    }

    let rejectReason = null;
    if (newStatus === '誤指摘') {
        const input = window.prompt(
            '誤指摘の理由を入力してください（任意・Domain Skillの改善に反映されます）:',
            (point && point.reject_reason) ? point.reject_reason : ''
        );
        if (input === null) {
            return; // キャンセル時は状態変更を中止
        }
        rejectReason = input.trim() || null;
    }

    try {
        const response = await fetch(`/api/sessions/${sessionId}/points/${pointId}/status`, {
            method: 'PUT',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
                point_id: pointId,
                status: newStatus,
                reject_reason: rejectReason
            })
        });

        if (!response.ok) {
            throw new Error('状態更新に失敗しました');
        }

        if (point) {
            point.status = newStatus;
            point.reject_reason = (newStatus === '誤指摘') ? rejectReason : null;
        }

        updateStats(state.currentPoints);
        renderPoints(state.currentPoints);

        showToast(`指摘の状態を「${newStatus}」に更新しました`, 'success');

    } catch (error) {
        showToast(`エラー: ${error.message}`, 'error');
    }
}

// ================= フィルター =================
function filterPoints(filter) {
    state.currentFilter = filter;
    
    document.querySelectorAll('.filter-btn').forEach(btn => {
        btn.classList.toggle('active', btn.dataset.filter === filter);
    });

    renderPoints(state.currentPoints);
}

// ================= 履歴 =================
async function loadHistory() {
    try {
        // 完了済みsession・実行中reviewタスク・skill生成タスクを並行取得
        const [sessionsResponse, tasksResponse, skillTasksResponse] = await Promise.all([
            fetch('/api/sessions'),
            fetch('/api/review-tasks'),
            fetch('/api/skills/tasks')
        ]);
        if (!sessionsResponse.ok) throw new Error('履歴の読み込みに失敗しました');

        state.sessions = await sessionsResponse.json();
        state.reviewTasks = tasksResponse.ok ? await tasksResponse.json() : [];
        state.skillTasks = skillTasksResponse.ok ? await skillTasksResponse.json() : [];

        renderHistory();
        scheduleHistoryAutoRefresh();
    } catch (error) {
        showToast(`エラー: ${error.message}`, 'error');
    }
}

function renderHistory() {
    const historyList = document.getElementById('historyList');

    // 完了済みsession・実行中/キャンセル/エラーのreviewタスク・単体skill生成タスクをマージ
    // （status=completedのreviewタスクはsessionとして履歴に表示されるため除外。
    //   チェーン付きskillタスクは紐づくreviewタスク/sessionカードで表現されるため除外）
    const items = [];
    state.sessions.forEach(session => items.push({ kind: 'session', data: session }));
    (state.reviewTasks || [])
        .filter(task => task.status !== 'completed')
        .forEach(task => items.push({ kind: 'task', data: task }));
    (state.skillTasks || [])
        .filter(t => !t.chained_review_id)
        .forEach(t => items.push({ kind: 'skill_task', data: t }));

    if (items.length === 0) {
        historyList.innerHTML = '<p class="empty-message">履歴がありません</p>';
        return;
    }

    historyList.innerHTML = '';

    const sorted = [...items].sort((a, b) =>
        new Date(b.data.created_at) - new Date(a.data.created_at)
    );

    // レビュー番号の重複排除：同じ番号が複数カードに出ないよう一意な表示IDを割り当てる
    const usedIds = new Set();
    const uniqueDisplayId = (primary, fallback) => {
        const base = primary || fallback;
        if (!base) return null;
        if (!usedIds.has(base)) {
            usedIds.add(base);
            return base;
        }
        let n = 2;
        while (usedIds.has(`${base}-${n}`)) n++;
        const v = `${base}-${n}`;
        usedIds.add(v);
        return v;
    };

    sorted.forEach(item => {
        item.data._displayId = uniqueDisplayId(item.data.review_number, item.data.skill_review_number);
        const card = item.kind === 'session'
            ? createSessionCard(item.data)
            : item.kind === 'skill_task'
                ? createSkillTaskCard(item.data)
                : createTaskCard(item.data);
        historyList.appendChild(card);
    });
}

// 完了済みsessionの履歴カード
function createSessionCard(session) {
    const card = document.createElement('div');
    card.className = 'history-card';
    card.onclick = () => loadSessionDetail(session.id);

    const filesText = session.files.join(', ');
    // スキルセット使用レビューはレビュー番号（R...）を識別子として表示
    const titleId = session._displayId
        ? `<span class="skill-review-number-text">${escapeHtml(session._displayId)}</span>`
        : `#${session.id.substring(0, 8)}`;

    card.innerHTML = `
        <div class="history-card-header">
            <strong>レビュー ${titleId}</strong>
            <span class="history-card-date">${formatDateTime(session.created_at)}</span>
        </div>
        <div class="history-card-files">${escapeHtml(filesText)}</div>
        <div class="history-card-stats">
            <span class="stat-badge pending">未対応 ${session.status_counts['未対応'] || 0}</span>
            <span class="stat-badge completed">完了 ${session.status_counts['対応完了'] || 0}</span>
            <span class="stat-badge unnecessary">不要 ${session.status_counts['修正不要'] || 0}</span>
            <span class="stat-badge incorrect">誤指摘 ${session.status_counts['誤指摘'] || 0}</span>
        </div>
    `;

    return card;
}

// 実行中/キャンセル/エラーのreviewタスクの履歴カード
function createTaskCard(task) {
    const card = document.createElement('div');
    card.className = 'history-card task-card';

    const statusLabels = {
        pending: '準備中',
        running: 'レビュー中',
        waiting_skills: 'スキル作成中',
        scheduled_night: '夜間待機中',
        paused_window: '一時停止（断点保存済み）',
        cancelled: 'キャンセル済み',
        error: 'エラー'
    };
    const statusLabel = statusLabels[task.status] || task.status;
    const isRunning = task.status === 'running' || task.status === 'pending'
        || task.status === 'waiting_skills';
    const isPausedOrNight = task.status === 'paused_window' || task.status === 'scheduled_night';
    if (isRunning) {
        card.classList.add('task-running');
    }

    const filesText = (task.filenames || []).join(', ');
    const titlePrefix = isRunning ? 'レビュー中' : 'レビュー';
    const numFiles = task.num_files || (task.filenames || []).length || 1;
    // スキルセット使用レビューはレビュー番号（R...）を識別子として表示
    const titleId = task._displayId
        ? `<span class="skill-review-number-text">${escapeHtml(task._displayId)}</span>`
        : `#${task.id.substring(0, 8)}`;

    // 進捗・指摘情報
    const pointsText = `指摘 ${task.points_count} 件`;
    let infoText = pointsText;
    let progressBarHtml = '';
    if (task.status === 'waiting_skills') {
        // チェーンモード待機中: スキルセット作成後に自動開始
        infoText = `スキルセット ${task.skill_review_number || ''} 作成中...完了後にレビュー自動開始`;
    } else if (isRunning) {
        const totalSteps = task.total_steps || 0;
        const completedSteps = task.completed_steps || 0;
        const percent = totalSteps > 0 ? Math.min(100, Math.round((completedSteps / totalSteps) * 100)) : 0;
        // 多ファイル順次レビュー時：現在のファイル番号も表示
        if (numFiles > 1) {
            const fileNo = (task.current_file_index || 0) + 1;
            infoText = `ファイル ${fileNo}/${numFiles}・${completedSteps}/${totalSteps} ステップ（${percent}%）・${pointsText}`;
        } else {
            infoText = `${completedSteps}/${totalSteps} ステップ完了（${percent}%）・${pointsText}`;
        }
        progressBarHtml = `
            <div class="task-progress-mini">
                <div class="task-progress-mini-fill" style="width:${percent}%"></div>
            </div>`;
    } else if (task.status === 'cancelled') {
        if (numFiles > 1) {
            infoText = `${task.completed_files || 0}/${numFiles} ファイル完了・${pointsText}`;
        }
    } else if (task.status === 'error' && task.error_message) {
        infoText = `${pointsText}・${escapeHtml(task.error_message).substring(0, 100)}`;
    }

    // 点击卡片：查看review输出（运行中→重连进度显示；取消/错误→部分指摘の参照）
    card.onclick = () => openReviewTask(task.id);

    // 运行中任务：右上にキャンセルボタン（X）；夜間待機・一時停止タスクには「今すぐ再開」ボタン
    const safeTaskIdJs = _escapeJsSingleQuoted(task.id);
    const resumeButton = isPausedOrNight
        ? `<button class="btn btn-primary btn-xs task-resume-btn" onclick="event.stopPropagation(); resumeTask('${safeTaskIdJs}')">今すぐ再開</button>`
        : '';
    const cancelButton = (isRunning || isPausedOrNight)
        ? `<button class="task-cancel-btn" title="レビューをキャンセル" onclick="event.stopPropagation(); cancelTask('${safeTaskIdJs}')">×</button>`
        : '';

    card.innerHTML = `
        <div class="history-card-header">
            <strong>${titlePrefix} ${titleId}
                <span class="task-status-badge ${task.status}">${statusLabel}</span>
            </strong>
            <span class="history-card-header-right">
                <span class="history-card-date">${formatDateTime(task.created_at)}</span>
                ${resumeButton}
                ${cancelButton}
            </span>
        </div>
        <div class="history-card-files">${escapeHtml(filesText)}</div>
        <div class="task-info">
            <span class="task-info-text">${infoText}</span>
            ${progressBarHtml}
        </div>
    `;

    return card;
}

// 単体skill生成タスク（ReviewRecord → スキルセット作成）の履歴カード
// チェーン付き（作成後レビュー）のタスクはreviewタスクカードで表示されるため対象外
function createSkillTaskCard(task) {
    const card = document.createElement('div');
    card.className = 'history-card task-card skill-task-card';

    const statusLabels = {
        pending: '準備中',
        running: '作成中',
        completed: '完了',
        cancelled: 'キャンセル済み',
        error: 'エラー'
    };
    const statusLabel = statusLabels[task.status] || task.status;
    const isRunning = task.status === 'running' || task.status === 'pending';
    if (isRunning) {
        card.classList.add('task-running');
    }

    const filesText = (task.filenames || []).join(', ');
    const titleId = task._displayId
        ? `<span class="skill-review-number-text">${escapeHtml(task._displayId)}</span>`
        : `#${task.task_id.substring(0, 8)}`;

    // 進捗・結果情報（一覧APIは統計のみ返す）
    let infoText = 'ReviewRecordからスキルを生成中...';
    const result = task.result;
    if (task.status === 'completed' && result && result.type === 'complete') {
        infoText = `スキル ${result.skills_count || 0}件生成・${result.loaded_skills || 0}件ロード`
            + ((result.errors_count || 0) > 0 ? `（エラー${result.errors_count}件）` : '');
    } else if (task.status === 'error' && result && result.message) {
        infoText = escapeHtml(result.message).substring(0, 100);
    } else if (task.status === 'cancelled') {
        infoText = 'スキル生成はキャンセルされました';
    }

    // 点击卡片：スキル生成進捗を表示（イベントが最初から再生される）
    card.onclick = () => openSkillTask(task.task_id);

    const cancelButton = isRunning
        ? `<button class="task-cancel-btn" title="スキル生成をキャンセル" onclick="event.stopPropagation(); cancelSkillTaskById('${task.task_id}')">×</button>`
        : '';

    card.innerHTML = `
        <div class="history-card-header">
            <strong>スキル作成 ${titleId}
                <span class="task-status-badge ${task.status}">${statusLabel}</span>
            </strong>
            <span class="history-card-header-right">
                <span class="history-card-date">${formatDateTime(task.created_at)}</span>
                ${cancelButton}
            </span>
        </div>
        <div class="history-card-files">${escapeHtml(filesText)}</div>
        <div class="task-info">
            <span class="task-info-text">${infoText}</span>
        </div>
    `;

    return card;
}

// 履歴からskill生成タスクを開く（進捗イベントが最初から再生されるため、
// 実行中は進捗の再接続、完了/キャンセル/エラー時は結果の確認になる）
async function openSkillTask(taskId) {
    try {
        const response = await fetch(`/api/skills/tasks/${taskId}`);
        if (response.status === 404) {
            showToast('スキル生成タスクが見つかりません', 'error');
            loadHistory();
            return;
        }
        if (!response.ok) throw new Error('タスクの読み込みに失敗しました');

        const task = await response.json();
        switchTab('upload');

        // スキル生成進捗を閲覧（イベントが最初から再生される）。
        // 閲覧はロックしない: 他ユーザーの生成中でも自分の操作（レビュー/スキル作成）は可能。
        // このレビュー番号をAIレビューで使用するスキルセットに設定
        state.skillGenTaskId = task.task_id;
        state.chainedReviewId = null;
        openSkillGenStream(task.task_id);
    } catch (error) {
        showToast(`エラー: ${error.message}`, 'error');
    }
}

// 履歴からreviewタスクを開く（実行中→再接続、キャンセル/エラー→部分指摘の参照、完了→session表示）
async function openReviewTask(reviewId) {
    try {
        const response = await fetch(`/api/review-tasks/${reviewId}`);
        if (response.status === 404) {
            showToast('レビューが見つかりません', 'error');
            loadHistory();
            return;
        }
        if (!response.ok) throw new Error('レビューの読み込みに失敗しました');

        const task = await response.json();

        // 完了済みの場合はsession詳細を表示
        if (task.status === 'completed') {
            if (task.session_id) {
                await loadSessionDetail(task.session_id);
            } else {
                showToast('このレビューの結果は既に削除されています', 'error');
            }
            loadHistory();
            return;
        }

        // 一時停止/夜間待機中: 「今すぐ再開」案内
        if (task.status === 'paused_window' || task.status === 'scheduled_night') {
            showToast('このタスクは夜間ウィンドウ待機／一時停止中です。「今すぐ再開」ボタンで続行できます', 'info');
            return;
        }

        // キャンセル済み/エラーの場合は部分指摘を読み取り専用で表示
        if (task.status === 'cancelled' || task.status === 'error') {
            switchTab('upload');
            state.currentSessionId = null;
            state.currentReviewId = null;
            state.currentPoints = task.points || [];
            state.currentFilter = 'all';
            state.recordExcelFilename = null;
            state.isReviewComplete = false;
            // 表示のみ（部分指摘の参照）。アップロードロック状態は変更しない
            // 多ファイル情報（指摘カードのファイルバッジ表示用）
            state.batchFileTotal = task.num_files || (task.filenames || []).length || 1;
            state.currentFileIndex = task.current_file_index || 0;
            state.fileSessions = {};
            state.fileExcelNames = {};
            state.batchFiles = [];
            // 完了済みファイルのsession/Excelマッピングを復元（状態更新・ダウンロード可能にする）
            (task.file_results || []).forEach(r => {
                if (r.session_id && r.file_index !== undefined) state.fileSessions[r.file_index] = r.session_id;
                if (r.record_excel_filename && r.file_index !== undefined) state.fileExcelNames[r.file_index] = r.record_excel_filename;
            });

            const statusMessage = task.status === 'cancelled'
                ? 'キャンセルされたレビュー（部分出力）'
                : `エラーが発生したレビュー${task.error_message ? `: ${escapeHtml(task.error_message).substring(0, 120)}` : ''}`;
            showToast(statusMessage, 'info');

            displayReviewResult({
                points: task.points || [],
                record_excel_filename: null
            });
            // 完了済みファイルのExcelがある場合はファイル別ダウンロードを表示
            if ((task.file_results || []).some(r => r.record_excel_filename)) {
                renderFileDownloads(task.file_results || []);
            }
            return;
        }

        // 実行中（pending/running）：レビュー表示を復元してSSEに再接続
        switchTab('upload');
        reconnectToReview(task);

    } catch (error) {
        showToast(`エラー: ${error.message}`, 'error');
    }
}

// 実行中タスクへの再接続：進捗表示と部分指摘を復元し、SSEを再接続
function reconnectToReview(task) {
    // レビュー表示を初期化
    prepareReviewView();
    state.currentSessionId = null;

    // 今回のレビュー番号を表示し、実行中はアップロードをロック
    showCurrentReviewNumber(task.review_number || task.skill_review_number);
    setUploadLocked(true);

    // 多ファイル情報を復元（file_start受信時に都度再初期化される）
    state.batchFileTotal = task.num_files || (task.filenames || []).length || 1;
    state.currentFileIndex = task.current_file_index || 0;
    // 完了済みファイルのsession/Excelマッピングを復元
    (task.file_results || []).forEach(r => {
        if (r.session_id && r.file_index !== undefined) state.fileSessions[r.file_index] = r.session_id;
        if (r.record_excel_filename && r.file_index !== undefined) state.fileExcelNames[r.file_index] = r.record_excel_filename;
    });

    // マイルストーン進捗をタスク情報から復元（現在レビュー中ファイルのchunk数で初期化）
    if (task.status === 'waiting_skills' || (task.total_steps === 0 && task.skill_task_id)) {
        // チェーンモード待機中: スキル作成の進捗を表示し、review_startでレビュー表示が初期化される
        state.chainedReviewId = task.id;
        state.skillReviewNumber = task.skill_review_number || state.skillReviewNumber;
        state.skillGenTaskId = task.skill_task_id || state.skillGenTaskId;
        document.getElementById('milestoneProgress').style.display = 'block';
        updateMilestoneStatus(`スキルセット ${task.skill_review_number || ''} を作成中...完了後にレビューが自動開始されます`);
        // スキル作成進捗も復元（実行中ならイベントが再生される）
        if (state.skillGenTaskId && !state.skillGenSource) {
            openSkillGenStream(state.skillGenTaskId);
        }
    } else if (task.total_steps > 0) {
        initMilestones(
            task.current_file_skill_names || task.skill_names,
            task.num_chunks,
            task.parallel_workers,
            task.is_swi,
            task.file_total_steps
        );
        document.getElementById('milestoneProgress').style.display = 'block';
        // ファイル進捗ラベルを復元
        const currentFileName = (task.filenames || [])[state.currentFileIndex];
        updateFileLabel(state.currentFileIndex, state.batchFileTotal, currentFileName);
        // 全体進捗バーを復元
        if (task.total_steps > 0) {
            updateOverallProgressBarRaw(task.completed_steps, task.total_steps);
        }
        if (task.skills_progress && task.skills_progress.length > 0) {
            const fileCtx = state.batchFileTotal > 1 ? {
                file_index: state.currentFileIndex,
                file_name: currentFileName,
                file_total: state.batchFileTotal,
                overall_step: task.completed_steps,
                overall_total: task.total_steps
            } : null;
            updateSkillsProgress(task.skills_progress, task.file_completed_steps, fileCtx);
        }
    } else {
        hideMilestones();
    }

    // これまでに生成された部分指摘を復元（IDで重複排除）
    if (task.points && task.points.length > 0) {
        const restoredPoints = task.points.filter(p => !state.seenPointIds.has(p.id));
        restoredPoints.forEach(p => state.seenPointIds.add(p.id));
        state.currentPoints = state.currentPoints.concat(restoredPoints);

        const reviewingMsg = document.getElementById('reviewingMessage');
        if (reviewingMsg) reviewingMsg.remove();
        renderPoints(state.currentPoints);
        updateStats(state.currentPoints);
    }

    // chunkエラーカウントを復元
    state.chunkErrorCount = task.chunk_errors || 0;

    // SSE再接続（キューにバッファされたメッセージが順次再生される）
    connectReviewStream(task.id);

    showToast('レビューに再接続しました（バックグラウンドで実行中）', 'info');
}

// 履歴タブが表示中の場合のみ履歴を再読み込み
function refreshHistoryIfVisible() {
    const historyTab = document.getElementById('tab-history');
    if (historyTab && historyTab.classList.contains('active')) {
        loadHistory();
    }
}

// 実行中タスクがある間、履歴タブ表示中は定期更新（完了/キャンセルの反映用）
let historyRefreshTimer = null;

function scheduleHistoryAutoRefresh() {
    if (historyRefreshTimer) {
        clearInterval(historyRefreshTimer);
        historyRefreshTimer = null;
    }

    const hasRunning = (state.reviewTasks || []).some(
        t => t.status === 'running' || t.status === 'pending' || t.status === 'waiting_skills'
    ) || (state.skillTasks || []).some(
        t => t.status === 'running' || t.status === 'pending'
    );
    const historyTabActive = document.getElementById('tab-history').classList.contains('active');

    if (hasRunning && historyTabActive) {
        historyRefreshTimer = setInterval(() => {
            const tabActive = document.getElementById('tab-history').classList.contains('active');
            if (!tabActive) {
                clearInterval(historyRefreshTimer);
                historyRefreshTimer = null;
                return;
            }
            loadHistory();
        }, 5000);
    }
}

// HTMLエスケープ（エラーメッセージ等の表示用）
function escapeHtml(text) {
    if (text === null || text === undefined) return '';
    return String(text)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#039;');
}

async function loadSessionDetail(sessionId) {
    try {
        const response = await fetch(`/api/sessions/${sessionId}`);
        if (!response.ok) throw new Error('セッションの読み込みに失敗しました');

        const session = await response.json();
        state.currentSessionId = session.id;
        state.currentPoints = session.points;
        state.currentFilter = 'all';
        state.isReviewComplete = true;  // 历史session都是已完成的，允许下载
        state.currentReviewId = null;

        switchTab('upload');
        displayReviewResult(session);

    } catch (error) {
        showToast(`エラー: ${error.message}`, 'error');
    }
}

function formatDateTime(isoString) {
    try {
        if (!isoString) return '';
        // タイムゾーン指定が無い旧データはサーバー(GMT)時刻として扱い、東八区に変換して表示
        const hasTimeZone = /(Z|[+-]\d{2}:?\d{2})$/.test(isoString);
        const date = new Date(hasTimeZone ? isoString : `${isoString}Z`);
        return date.toLocaleString('ja-JP', {
            timeZone: 'Asia/Shanghai',
            year: 'numeric',
            month: '2-digit',
            day: '2-digit',
            hour: '2-digit',
            minute: '2-digit'
        });
    } catch {
        return isoString;
    }
}

// ================= トースト通知 =================
function showToast(message, type = 'info') {
    const container = document.getElementById('toastContainer');
    const toast = document.createElement('div');
    toast.className = `toast ${type}`;

    toast.textContent = message;

    container.appendChild(toast);

    setTimeout(() => {
        toast.style.animation = 'slideOut 0.3s ease forwards';
        setTimeout(() => toast.remove(), 300);
    }, 3000);
}

// ================= 初期化 =================
updateReviewButton();
loadAvailableDomains();

// 注: スキル生成・チェーンレビューはページを閉じてもバックグラウンドで継続する。
// 進捗・結果はレビュー履歴のカード（レビュー番号付き）からいつでも閲覧できるため、
// ページ読み込み時の自動復元は行わない（他ユーザーの操作をロックしないため）。
