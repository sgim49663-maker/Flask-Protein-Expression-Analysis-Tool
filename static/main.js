/* ===================================================================
   🔑 Core SPA State & Interactivity Engine (Vanilla JS)
   =================================================================== */

document.addEventListener('DOMContentLoaded', () => {
    // Current application state
    const state = {
        activeMode: 'mode-single',
        singleFileId: null,
        singleFileName: null,
        singleColumnGrouping: {},
        metaFiles: [],
        masterCleanupSource: 'default',
        masterMatchSource: 'default',
        matchKwFile: null,
        matchMasterFile: null
    };

    // UI Cache Elements
    const spinner = document.getElementById('global-spinner');
    const spinnerText = document.getElementById('spinner-text');
    const toast = document.getElementById('toast');
    const toastMsg = document.getElementById('toast-message');

    // -------------------------------------------------------------------
    // 0. 공통 유틸리티 함수 (Toast & Loading)
    // -------------------------------------------------------------------
    function showLoading(msg = '데이터 연산 중...') {
        spinnerText.textContent = msg;
        spinner.classList.remove('hidden');
    }

    function hideLoading() {
        spinner.classList.add('hidden');
    }

    function showToast(message, type = 'success') {
        toast.className = `toast toast-${type}`;
        toastMsg.textContent = message;
        
        const icon = toast.querySelector('i');
        icon.className = 'fa-solid ';
        if (type === 'success') icon.classList.add('fa-circle-check');
        else if (type === 'error') icon.classList.add('fa-circle-xmark');
        else icon.classList.add('fa-circle-info');
        
        toast.classList.remove('hidden');
        setTimeout(() => {
            toast.classList.add('hidden');
        }, 3500);
    }

    // Default Cosmetic Master Load
    function loadDefaultMasters(selectElementIds) {
        fetch('/api/default-masters')
            .then(res => res.json())
            .then(data => {
                selectElementIds.forEach(id => {
                    const el = document.getElementById(id);
                    if (!el) return;
                    el.innerHTML = '';
                    if (data.masters && data.masters.length > 0) {
                        data.masters.forEach(m => {
                            const opt = document.createElement('option');
                            opt.value = m;
                            opt.textContent = m;
                            el.appendChild(opt);
                        });
                    } else {
                        const opt = document.createElement('option');
                        opt.value = '';
                        opt.textContent = '프로젝트 내 기본 마스터 없음 (업로드를 사용하세요)';
                        el.appendChild(opt);
                    }
                });
            })
            .catch(err => {
                console.error('기본 원료 목록 로드 에러:', err);
            });
    }
    loadDefaultMasters(['cleanup-default-select', 'match-master-default-select']);

    // -------------------------------------------------------------------
    // 1. 네비게이션 제어 (Sidebar Switching)
    // -------------------------------------------------------------------
    const navButtons = document.querySelectorAll('.nav-btn');
    const contentSections = document.querySelectorAll('.content-section');
    const modeTitle = document.getElementById('current-mode-title');
    const modeDesc = document.getElementById('current-mode-desc');

    const modeMeta = {
        'mode-single': {
            title: '단일 데이터 정밀 분석 (Single-Experiment Analysis)',
            desc: '생명정보학 단백질 발현량 데이터를 전처리하고 대조군과 실험군 간의 발현 증감 및 GO 기능을 정교하게 분석합니다.'
        },
        'mode-meta': {
            title: '다중 데이터 통합 메타 분석 (Cross-Experiment Meta-Analysis)',
            desc: '여러 단일 분석 모드에서 내보낸 결과 엑셀(*.xlsx) 파일들을 다중 매칭하여 공통 반복 마커 및 통합 유사 키워드 빈도를 비교합니다.'
        },
        'mode-cleanup': {
            title: '기사용 원료 마스터 정리 (Cosmetic Master Sanitizer)',
            desc: '원료 목록 파일에서 최고 역사 사용량이나 중문명 등 불필요 열을 제거하고 INCI 영문명 정규화와 원료분류 추정을 자동화합니다.'
        },
        'mode-extract': {
            title: 'short 기반 일반화 키워드 추출 (description Protein Keyword Extract)',
            desc: '단백질 분석 결과에서 short/Description 컬럼에 들어있는 Protein Name을 파싱하고, 화장품 원료 등재를 위한 일반화 키워드 및 파생 후보명을 추출합니다.'
        },
        'mode-match': {
            title: '기사용 원료 2차 매칭 (5-Stage Cosmetic Master Matching)',
            desc: '기사용 화장품 원료 마스터 목록과 추출된 키워드 목록을 계층적으로 정교하게 매칭하여 즉각 사용 가능한 원료와 검토 필요한 원료를 탐지합니다.'
        }
    };

    navButtons.forEach(btn => {
        btn.addEventListener('click', () => {
            const target = btn.getAttribute('data-target');
            
            navButtons.forEach(b => b.classList.remove('active'));
            contentSections.forEach(s => s.classList.add('hidden'));
            
            btn.classList.add('active');
            document.getElementById(target).classList.remove('hidden');
            
            state.activeMode = target;
            
            // Header text update
            const meta = modeMeta[target];
            if (meta) {
                modeTitle.textContent = meta.title;
                modeDesc.textContent = meta.desc;
            }

            // Plotly size refresh (if switching back to loaded graphs)
            window.dispatchEvent(new Event('resize'));
        });
    });

    // -------------------------------------------------------------------
    // 2. Drag & Drop 공용 모듈
    // -------------------------------------------------------------------
    function setupDragAndDrop(zoneId, inputId, callback) {
        const zone = document.getElementById(zoneId);
        const input = document.getElementById(inputId);
        const nameDisplay = zone.querySelector('.file-name-display');

        zone.addEventListener('click', () => input.click());

        zone.addEventListener('dragover', (e) => {
            e.preventDefault();
            zone.classList.add('dragover');
        });

        zone.addEventListener('dragleave', () => {
            zone.classList.remove('dragover');
        });

        zone.addEventListener('drop', (e) => {
            e.preventDefault();
            zone.classList.remove('dragover');
            if (e.dataTransfer.files.length > 0) {
                input.files = e.dataTransfer.files;
                handleFileSelection(input.files);
            }
        });

        input.addEventListener('change', () => {
            if (input.files.length > 0) {
                handleFileSelection(input.files);
            }
        });

        function handleFileSelection(files) {
            if (files.length === 1) {
                nameDisplay.textContent = files[0].name;
                nameDisplay.classList.remove('hidden');
            } else if (files.length > 1) {
                nameDisplay.textContent = `${files.length}개 파일 선택됨`;
                nameDisplay.classList.remove('hidden');
            } else {
                nameDisplay.classList.add('hidden');
            }
            callback(files);
        }
    }

    // -------------------------------------------------------------------
    // 3. Mode 1: 단일 데이터 정밀 분석 엔진
    // -------------------------------------------------------------------
    const singleOptions = document.getElementById('single-options');
    const singleSheetGroup = document.getElementById('single-sheet-group');
    const singleSheetSelect = document.getElementById('single-sheet-select');
    const datatypeSelect = document.getElementById('single-datatype-select');
    const controlSelect = document.getElementById('single-control-select');
    const expSelect = document.getElementById('single-exp-select');
    const normContainer = document.getElementById('norm-container');
    const btnRunSingle = document.getElementById('btn-run-single');
    const singleResultCard = document.getElementById('single-result-card');
    const rawIntegrityAlert = document.getElementById('raw-integrity-alert');
    const rawIntegrityText = document.getElementById('raw-integrity-text');
    const normIntegrityAlert = document.getElementById('norm-integrity-alert');
    const normIntegrityText = document.getElementById('norm-integrity-text');

    setupDragAndDrop('single-upload-zone', 'single-file-input', (files) => {
        const file = files[0];
        const formData = new FormData();
        formData.append('file', file);
        
        showLoading('엑셀/CSV 데이터 구조 및 컬럼 식별 중...');
        
        fetch('/api/upload', {
            method: 'POST',
            body: formData
        })
        .then(res => res.json())
        .then(data => {
            hideLoading();
            if (data.error) {
                showToast(data.error, 'error');
                return;
            }
            
            showToast('파일 업로드 및 구조 분석 성공');
            
            state.singleFileId = data.file_id;
            state.singleFileName = data.filename;
            state.singleColumnGrouping = data.column_grouping;
            
            // 엑셀 시트 렌더링
            if (data.sheet_names && data.sheet_names.length > 0) {
                singleSheetSelect.innerHTML = '';
                data.sheet_names.forEach(sheet => {
                    const opt = document.createElement('option');
                    opt.value = sheet;
                    opt.textContent = sheet;
                    singleSheetSelect.appendChild(opt);
                });
                singleSheetGroup.classList.remove('hidden');
            } else {
                singleSheetGroup.classList.add('hidden');
            }
            
            // 데이터 타입 렌더링
            populateDataTypes();
            
            // 미리보기 테이블 렌더링
            renderPreviewTable('single-raw-preview', data.preview_columns, data.preview_data);
            
            // 옵션 영역 활성화
            singleOptions.classList.remove('disabled-opacity');
            singleOptions.classList.add('enabled-opacity');
        })
        .catch(err => {
            hideLoading();
            showToast('서버 업로드 에러가 발생했습니다.', 'error');
            console.error(err);
        });
    });

    // 엑셀 시트 변경 리스너
    singleSheetSelect.addEventListener('change', () => {
        const sheet = singleSheetSelect.value;
        const fileInput = document.getElementById('single-file-input');
        if (!fileInput.files.length) return;
        
        const formData = new FormData();
        formData.append('file', fileInput.files[0]);
        
        showLoading('새 시트 파싱 중...');
        
        fetch('/api/upload', {
            method: 'POST',
            body: formData
        })
        .then(res => res.json())
        .then(data => {
            hideLoading();
            if (data.error) {
                showToast(data.error, 'error');
                return;
            }
            state.singleColumnGrouping = data.column_grouping;
            populateDataTypes();
            renderPreviewTable('single-raw-preview', data.preview_columns, data.preview_data);
        })
        .catch(err => {
            hideLoading();
            console.error(err);
        });
    });

    function populateDataTypes() {
        datatypeSelect.innerHTML = '';
        const types = Object.keys(state.singleColumnGrouping);
        types.forEach(t => {
            const opt = document.createElement('option');
            opt.value = t;
            opt.textContent = t;
            datatypeSelect.appendChild(opt);
        });
        if (types.length > 0) {
            populateGroups();
        }
    }

    datatypeSelect.addEventListener('change', populateGroups);

    function populateGroups() {
        const type = datatypeSelect.value;
        const conditionMap = state.singleColumnGrouping[type] || {};
        const conditions = Object.keys(conditionMap);
        
        controlSelect.innerHTML = '';
        expSelect.innerHTML = '';
        
        conditions.forEach((c, idx) => {
            const opt1 = document.createElement('option');
            opt1.value = c;
            opt1.textContent = c.replace('~', '-');
            controlSelect.appendChild(opt1);
            
            const opt2 = document.createElement('option');
            opt2.value = c;
            opt2.textContent = c.replace('~', '-');
            // 기본값은 첫번째 제외하고 선택
            if (idx > 0 && idx <= 2) {
                opt2.selected = true;
            }
            expSelect.appendChild(opt2);
        });
        
        renderNormalizationInputs();
    }

    controlSelect.addEventListener('change', () => {
        // 대조군이 실험군 목록에서 빠지도록 UX 처리 가능
        renderNormalizationInputs();
    });

    expSelect.addEventListener('change', renderNormalizationInputs);

    // 정규화 세포 수 인풋 렌더링
    function renderNormalizationInputs() {
        normContainer.innerHTML = '';
        
        const control = controlSelect.value;
        const experimental = Array.from(expSelect.selectedOptions).map(opt => opt.value);
        const activeGroups = [];
        
        if (control) activeGroups.push(control);
        experimental.forEach(g => {
            if (g && !activeGroups.includes(g)) activeGroups.push(g);
        });
        
        if (activeGroups.length === 0) {
            normContainer.innerHTML = '<p class="text-xs text-gray">대조군 및 실험군을 선택하면 설정 목록이 나타납니다.</p>';
            return;
        }
        
        activeGroups.forEach(g => {
            const safeId = g.replace('~', '-');
            const row = document.createElement('div');
            row.className = 'norm-item';
            row.innerHTML = `
                <span class="norm-label-text" title="${safeId}">${safeId}</span>
                <label class="norm-check-wrapper">
                    <input type="checkbox" class="norm-chk" data-group="${g}">
                    <span>정규화 ON</span>
                </label>
                <input type="number" class="norm-input-cell" data-group="${g}" step="0.1" value="1.0" disabled placeholder="세포 수">
            `;
            
            const chk = row.querySelector('.norm-chk');
            const num = row.querySelector('.norm-input-cell');
            
            chk.addEventListener('change', () => {
                num.disabled = !chk.checked;
                if (chk.checked && num.value === '0') num.value = '1.0';
            });
            
            normContainer.appendChild(row);
        });
    }

    // Up/Down 분리 지정 라디오 버튼 제어
    const hmModes = document.getElementsByName('heatmap_mode');
    const hmAbsGroup = document.getElementById('hm-abs-group');
    const hmUpGroup = document.getElementById('hm-up-group');
    const hmDnGroup = document.getElementById('hm-dn-group');

    hmModes.forEach(r => {
        r.addEventListener('change', () => {
            if (r.value === 'Up/Down 분리 선택') {
                hmAbsGroup.classList.add('hidden');
                hmUpGroup.classList.remove('hidden');
                hmDnGroup.classList.remove('hidden');
            } else {
                hmAbsGroup.classList.remove('hidden');
                hmUpGroup.classList.add('hidden');
                hmDnGroup.classList.add('hidden');
            }
        });
    });

    // 🔬 분석 실행 실행
    btnRunSingle.addEventListener('click', () => {
        if (!state.singleFileId) {
            showToast('먼저 분석할 파일을 업로드해주세요.', 'error');
            return;
        }
        
        const control = controlSelect.value;
        const experimental = Array.from(expSelect.selectedOptions).map(opt => opt.value);
        
        if (!control) {
            showToast('대조군을 선택해주세요.', 'error');
            return;
        }
        if (experimental.length === 0) {
            showToast('최소 1개 이상의 실험군을 선택해주세요.', 'error');
            return;
        }
        
        // 정규화 구성 수집
        const cell_normalization = {};
        const normItems = normContainer.querySelectorAll('.norm-item');
        normItems.forEach(item => {
            const chk = item.querySelector('.norm-chk');
            const num = item.querySelector('.norm-input-cell');
            const g = chk.getAttribute('data-group');
            
            cell_normalization[g] = {
                use_norm: chk.checked,
                cell_count: chk.checked ? parseFloat(num.value || 0) : 1.0
            };
        });

        // 분할 제외어 파싱
        const stopwordText = document.getElementById('single-stopwords').value;
        const stopwords = stopwordText.split(',').map(s => s.trim()).filter(s => s.length > 0);

        const requestBody = {
            file_id: state.singleFileId,
            sheet_name: singleSheetSelect.value || null,
            data_type: datatypeSelect.value,
            control_group: control,
            experimental_groups: experimental,
            cell_normalization: cell_normalization,
            heatmap_mode: document.querySelector('input[name="heatmap_mode"]:checked').value,
            abs_n: document.getElementById('hm-abs-n').value,
            up_n: document.getElementById('hm-up-n').value,
            down_n: document.getElementById('hm-dn-n').value,
            search_kw: document.getElementById('single-search-kw').value,
            top_n: document.getElementById('single-top-n')?.value || 10,
            up_stopwords: stopwords,
            down_stopwords: stopwords
        };

        showLoading('정밀 통계 모델 계산 및 다중 시트 통합 서식 구성 중...');

        fetch('/api/single-analysis', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(requestBody)
        })
        .then(res => res.json())
        .then(data => {
            hideLoading();
            if (data.error) {
                showToast(data.error, 'error');
                return;
            }

            showToast('정밀 단백질 발현 분석 성공!');
            
            // 결과 카드 활성화
            singleResultCard.classList.remove('hidden');
            
            // RAW 탭 차트 및 인사이트 렌더링
            renderSingleResultTab('raw', data.raw);
            
            // NORMALIZED 탭 차트 및 인사이트 렌더링
            renderSingleResultTab('norm', data.normalized);
            
            // 다운로드 버튼 활성화
            const dlBtn = document.getElementById('btn-download-single');
            dlBtn.href = data.excel_download_url;
            
            // Plotly 리사이즈
            setTimeout(() => window.dispatchEvent(new Event('resize')), 200);
        })
        .catch(err => {
            hideLoading();
            showToast('분석 중 에러가 발생했습니다.', 'error');
            console.error(err);
        });
    });

    function renderSingleResultTab(prefix, tabData) {
        // 히트맵 그리기
        const heatmapDiv = document.getElementById(`${prefix}-heatmap`);
        if (tabData.heatmap_chart) {
            const hData = JSON.parse(tabData.heatmap_chart);
            // 배경 제거 투명 레이아웃
            hData.layout.paper_bgcolor = 'transparent';
            hData.layout.plot_bgcolor = 'transparent';
            hData.layout.font = { color: 'hsl(215, 20%, 75%)', family: 'Inter' };
            Plotly.newPlot(heatmapDiv, hData.data, hData.layout, { responsive: true });
        }

        // 검색 바 차트
        const searchDiv = document.getElementById(`${prefix}-search-chart`);
        if (tabData.search_bar_chart) {
            searchDiv.innerHTML = ''; // Empty state 제거
            const sData = JSON.parse(tabData.search_bar_chart);
            sData.layout.paper_bgcolor = 'transparent';
            sData.layout.plot_bgcolor = 'transparent';
            sData.layout.font = { color: 'hsl(215, 20%, 75%)', family: 'Inter' };
            Plotly.newPlot(searchDiv, sData.data, sData.layout, { responsive: true });
        } else {
            searchDiv.innerHTML = `
                <div class="empty-state">
                    <i class="fa-solid fa-chart-column"></i>
                    <p>검색 키워드에 해당하는 단백질을 찾을 수 없거나 지정하지 않았습니다.</p>
                </div>
            `;
        }

        // 실험군별 탭 헤더 및 콘텐츠 동적 빌드
        const subtabsHeader = document.getElementById(`${prefix}-treatment-subtabs`);
        const subtabsContents = document.getElementById(`${prefix}-treatment-contents`);
        
        subtabsHeader.innerHTML = '';
        subtabsContents.innerHTML = '';

        if (tabData.experiments && tabData.experiments.length > 0) {
            tabData.experiments.forEach((exp, idx) => {
                // 서브 탭 버튼 생성
                const btn = document.createElement('button');
                btn.className = `subtab-btn ${idx === 0 ? 'active' : ''}`;
                btn.textContent = `${exp.experiment_name} vs ${controlSelect.value.replace('~', '-')}`;
                btn.setAttribute('data-subtab', `${prefix}-sub-${exp.experiment_name}`);
                
                btn.addEventListener('click', () => {
                    subtabsHeader.querySelectorAll('.subtab-btn').forEach(b => b.classList.remove('active'));
                    subtabsContents.querySelectorAll('.subtab-panel').forEach(p => p.classList.remove('active'));
                    btn.classList.add('active');
                    document.getElementById(`${prefix}-sub-${exp.experiment_name}`).classList.add('active');
                    // Plotly 리사이즈 Trigger
                    window.dispatchEvent(new Event('resize'));
                });
                
                subtabsHeader.appendChild(btn);

                // 서브 탭 패널 생성
                const panel = document.createElement('div');
                panel.id = `${prefix}-sub-${exp.experiment_name}`;
                panel.className = `subtab-panel ${idx === 0 ? 'active' : ''}`;
                
                // 테이블 및 차트 HTML
                panel.innerHTML = `
                    <div class="grid-col-2 gap-4">
                        <div class="glass-card p-3 flex-col gap-2">
                            <h4 class="font-semibold text-emerald text-sm"><i class="fa-solid fa-arrow-trend-up"></i> Up-regulated 발현 증가 (Top N)</h4>
                            <div class="table-scroll-container">
                                <table class="data-table text-xs" id="${prefix}-table-up-${exp.experiment_name}">
                                    <thead></thead>
                                    <tbody></tbody>
                                </table>
                            </div>
                        </div>
                        <div class="glass-card p-3 flex-col gap-2">
                            <h4 class="font-semibold text-rose text-sm"><i class="fa-solid fa-arrow-trend-down"></i> Down-regulated 발현 감소 (Top N)</h4>
                            <div class="table-scroll-container">
                                <table class="data-table text-xs" id="${prefix}-table-dn-${exp.experiment_name}">
                                    <thead></thead>
                                    <tbody></tbody>
                                </table>
                            </div>
                        </div>
                    </div>

                    ${exp.up_go_chart || exp.down_go_chart ? `
                    <div class="grid-col-2 gap-4 mt-2">
                        <div class="chart-wrapper">
                            <div id="${prefix}-goup-${exp.experiment_name}" class="plotly-chart"></div>
                        </div>
                        <div class="chart-wrapper">
                            <div id="${prefix}-godn-${exp.experiment_name}" class="plotly-chart"></div>
                        </div>
                    </div>` : `
                    <div class="info-alert mt-2">
                        <i class="fa-solid fa-dna"></i>
                        <span>기능분석(Function) 컬럼이 존재하지 않아 키워드 농축 분석이 생략되었습니다.</span>
                    </div>`}
                `;
                
                subtabsContents.appendChild(panel);

                // 테이블 내부 데이터 채우기
                fillSubTable(`${prefix}-table-up-${exp.experiment_name}`, exp.up_regulated_table);
                fillSubTable(`${prefix}-table-dn-${exp.experiment_name}`, exp.down_regulated_table);

                // GO Enrichment Plotly 렌더링
                if (exp.up_go_chart) {
                    const upGo = JSON.parse(exp.up_go_chart);
                    upGo.layout.paper_bgcolor = 'transparent';
                    upGo.layout.plot_bgcolor = 'transparent';
                    upGo.layout.font = { color: 'hsl(215, 20%, 75%)', family: 'Inter' };
                    Plotly.newPlot(`${prefix}-goup-${exp.experiment_name}`, upGo.data, upGo.layout, { responsive: true });
                }
                if (exp.down_go_chart) {
                    const dnGo = JSON.parse(exp.down_go_chart);
                    dnGo.layout.paper_bgcolor = 'transparent';
                    dnGo.layout.plot_bgcolor = 'transparent';
                    dnGo.layout.font = { color: 'hsl(215, 20%, 75%)', family: 'Inter' };
                    Plotly.newPlot(`${prefix}-godn-${exp.experiment_name}`, dnGo.data, dnGo.layout, { responsive: true });
                }
            });
        }
    }

    function fillSubTable(tableId, dataList) {
        const table = document.getElementById(tableId);
        const thead = table.querySelector('thead');
        const tbody = table.querySelector('tbody');
        
        thead.innerHTML = '';
        tbody.innerHTML = '';
        
        if (!dataList || dataList.length === 0) {
            tbody.innerHTML = '<tr><td colspan="6" class="text-center">데이터가 없습니다.</td></tr>';
            return;
        }

        // 헤더 렌더링
        const keys = Object.keys(dataList[0]);
        const trH = document.createElement('tr');
        keys.forEach(k => {
            const th = document.createElement('th');
            th.textContent = k;
            trH.appendChild(th);
        });
        thead.appendChild(trH);

        // 로우 데이터 렌더링
        dataList.forEach(row => {
            const trD = document.createElement('tr');
            keys.forEach(k => {
                const td = document.createElement('td');
                const val = row[k];
                // 숫자형 포맷팅
                if (typeof val === 'number') {
                    td.textContent = val.toFixed(5);
                } else {
                    td.textContent = val;
                }
                td.title = val;
                trD.appendChild(td);
            });
            tbody.appendChild(trD);
        });
    }

    // -------------------------------------------------------------------
    // 4. Mode 2: 다중 데이터 통합 메타 분석 엔진
    // -------------------------------------------------------------------
    const btnRunMeta = document.getElementById('btn-run-meta');
    const metaResultsContainer = document.getElementById('meta-results-container');
    const metaSummaryText = document.getElementById('meta-summary-text');
    const btnDownloadMetaExcel = document.getElementById('btn-download-meta-excel');
    const btnDownloadMetaPptx = document.getElementById('btn-download-meta-pptx');

    setupDragAndDrop('meta-upload-zone', 'meta-file-input', (files) => {
        state.metaFiles = files;
    });

    btnRunMeta.addEventListener('click', () => {
        if (!state.metaFiles || state.metaFiles.length === 0) {
            showToast('비교 분석할 결과 엑셀 파일들을 먼저 올려주세요.', 'error');
            return;
        }

        const formData = new FormData();
        for (let i = 0; i < state.metaFiles.length; i++) {
            formData.append('files', state.metaFiles[i]);
        }

        showLoading('실험 데이터 병합, 교집합 유전자 대통합 통계 및 파워포인트 native 차트 생성 중...');

        fetch('/api/meta-analysis', {
            method: 'POST',
            body: formData
        })
        .then(res => res.json())
        .then(data => {
            hideLoading();
            if (data.error) {
                showToast(data.error, 'error');
                return;
            }

            showToast('다중 엑셀 교차 분석 완료');
            metaResultsContainer.classList.remove('hidden');

            // Insight Charts
            if (data.chart_macro) {
                const cMacro = JSON.parse(data.chart_macro);
                cMacro.layout.paper_bgcolor = 'transparent';
                cMacro.layout.plot_bgcolor = 'transparent';
                cMacro.layout.font = { color: 'hsl(215, 20%, 75%)', family: 'Inter' };
                Plotly.newPlot('meta-macro-chart', cMacro.data, cMacro.layout, { responsive: true });
            }
            if (data.chart_extreme) {
                const cExtreme = JSON.parse(data.chart_extreme);
                cExtreme.layout.paper_bgcolor = 'transparent';
                cExtreme.layout.plot_bgcolor = 'transparent';
                cExtreme.layout.font = { color: 'hsl(215, 20%, 75%)', family: 'Inter' };
                Plotly.newPlot('meta-extreme-chart', cExtreme.data, cExtreme.layout, { responsive: true });
            }
            if (data.chart_go_up) {
                const cGoUp = JSON.parse(data.chart_go_up);
                cGoUp.layout.paper_bgcolor = 'transparent';
                cGoUp.layout.plot_bgcolor = 'transparent';
                cGoUp.layout.font = { color: 'hsl(215, 20%, 75%)', family: 'Inter' };
                Plotly.newPlot('meta-go-up-chart', cGoUp.data, cGoUp.layout, { responsive: true });
            }
            if (data.chart_go_down) {
                const cGoDn = JSON.parse(data.chart_go_down);
                cGoDn.layout.paper_bgcolor = 'transparent';
                cGoDn.layout.plot_bgcolor = 'transparent';
                cGoDn.layout.font = { color: 'hsl(215, 20%, 75%)', family: 'Inter' };
                Plotly.newPlot('meta-go-dn-chart', cGoDn.data, cGoDn.layout, { responsive: true });
            }

            // Summary Text
            metaSummaryText.innerHTML = `
                <i class="fa-solid fa-lightbulb text-lg"></i>
                <span>💡 전체 종합: Treat 후 <b>Up-regulated(${data.summary.total_up}건)</b> 변화 집단과 <b>Down-regulated(${data.summary.total_down}건)</b> 변화 집단이 탐지되었습니다.<br>
                📌 <b>통합 기능 요약</b>: 처리 이후 발현이 크게 증가한 단백질 군집은 주로 <b>'${data.summary.rep_up_top}'</b> 관련 기능과 높은 연관성을 띠며, 감소한 군집은 주로 <b>'${data.summary.rep_dn_top}'</b> 관련 기능과 높은 구조적 연관성을 띱니다.</span>
            `;

            // Common Genes Table
            fillCommonGenesTable('meta-common-up-table', data.common_up_table, '공통 상승 유전자 없음');
            fillCommonGenesTable('meta-common-dn-table', data.common_dn_table, '공통 하락 유전자 없음');

            // Download links
            btnDownloadMetaExcel.href = data.excel_download_url;
            btnDownloadMetaPptx.href = data.pptx_download_url;

            setTimeout(() => window.dispatchEvent(new Event('resize')), 200);
        })
        .catch(err => {
            hideLoading();
            showToast('메타 분석 처리 실패', 'error');
            console.error(err);
        });
    });

    function fillCommonGenesTable(tableId, listData, emptyMsg) {
        const tbody = document.getElementById(tableId).querySelector('tbody');
        tbody.innerHTML = '';
        if (!listData || listData.length === 0) {
            tbody.innerHTML = `<tr><td colspan="2" class="text-center">${emptyMsg}</td></tr>`;
            return;
        }
        listData.forEach(row => {
            const tr = document.createElement('tr');
            tr.innerHTML = `
                <td title="${row.Gene}">${row.Gene}</td>
                <td><span class="badge badge-indigo">${row.Occurrences}회</span></td>
            `;
            tbody.appendChild(tr);
        });
    }

    // -------------------------------------------------------------------
    // 5. Mode 3: 기사용 원료 마스터 정리 엔진
    // -------------------------------------------------------------------
    const cleanupRadios = document.getElementsByName('cleanup_source');
    const cleanupDefaultGroup = document.getElementById('cleanup-default-group');
    const cleanupUploadGroup = document.getElementById('cleanup-upload-group');
    const btnRunCleanup = document.getElementById('btn-run-cleanup');
    const cleanupResultsCard = document.getElementById('cleanup-results-card');
    const cleanupSummaryTable = document.getElementById('cleanup-summary-table');
    const btnDownloadCleanup = document.getElementById('btn-download-cleanup');

    cleanupRadios.forEach(r => {
        r.addEventListener('change', () => {
            if (r.value === 'custom') {
                cleanupDefaultGroup.classList.add('hidden');
                cleanupUploadGroup.classList.remove('hidden');
                state.masterCleanupSource = 'custom';
            } else {
                cleanupDefaultGroup.classList.remove('hidden');
                cleanupUploadGroup.classList.add('hidden');
                state.masterCleanupSource = 'default';
            }
        });
    });

    setupDragAndDrop('cleanup-upload-zone', 'cleanup-file-input', (files) => {
        state.cleanupFile = files[0];
    });

    btnRunCleanup.addEventListener('click', () => {
        const formData = new FormData();
        formData.append('use_default', state.masterCleanupSource === 'default');
        
        if (state.masterCleanupSource === 'default') {
            const defaultName = document.getElementById('cleanup-default-select').value;
            formData.append('default_name', defaultName);
        } else {
            if (!state.cleanupFile) {
                showToast('정리할 마스터 원료 파일을 먼저 업로드하세요.', 'error');
                return;
            }
            formData.append('file', state.cleanupFile);
        }

        showLoading('원료 마스터 불필요 열 제거 및 INCI 영문명 기반 6분류 자동 추정 작업 중...');

        fetch('/api/master-cleanup', {
            method: 'POST',
            body: formData
        })
        .then(res => res.json())
        .then(data => {
            hideLoading();
            if (data.error) {
                showToast(data.error, 'error');
                return;
            }

            showToast('원료 마스터 클린업 완료');
            cleanupResultsCard.classList.remove('hidden');

            // Summary Table
            const tbody = cleanupSummaryTable.querySelector('tbody');
            tbody.innerHTML = '';
            data.classification_summary.forEach(row => {
                const tr = document.createElement('tr');
                tr.innerHTML = `
                    <td>${row.category}</td>
                    <td><b>${row.count}건</b></td>
                `;
                tbody.appendChild(tr);
            });

            // Pie chart
            if (data.chart_pie) {
                const cPie = JSON.parse(data.chart_pie);
                cPie.layout.paper_bgcolor = 'transparent';
                cPie.layout.plot_bgcolor = 'transparent';
                cPie.layout.font = { color: 'hsl(215, 20%, 75%)', family: 'Inter' };
                Plotly.newPlot('cleanup-pie-chart', cPie.data, cPie.layout, { responsive: true });
            }

            // Render Preview Table
            renderPreviewTable('cleanup-preview-table', data.preview_columns, data.preview_data);

            // Download link
            btnDownloadCleanup.href = data.excel_download_url;

            setTimeout(() => window.dispatchEvent(new Event('resize')), 200);
        })
        .catch(err => {
            hideLoading();
            showToast('원료 마스터 정리 중 오류가 발생했습니다.', 'error');
            console.error(err);
        });
    });

    // -------------------------------------------------------------------
    // 6. Mode 4: short 기반 일반화 키워드 추출 엔진
    // -------------------------------------------------------------------
    const btnRunExtract = document.getElementById('btn-run-extract');
    const extractResultsCard = document.getElementById('extract-results-card');
    const btnDownloadExtract = document.getElementById('btn-download-extract');

    setupDragAndDrop('extract-upload-zone', 'extract-file-input', (files) => {
        state.extractFile = files[0];
    });

    btnRunExtract.addEventListener('click', () => {
        if (!state.extractFile) {
            showToast('먼저 정밀 분석 결과 엑셀 XLSX 파일을 올려주세요.', 'error');
            return;
        }

        const formData = new FormData();
        formData.append('file', state.extractFile);

        showLoading('단백질 Description 래핑 해제 및 파생 화장품 후보물질 명칭 자동 조합 중...');

        fetch('/api/keyword-extraction', {
            method: 'POST',
            body: formData
        })
        .then(res => res.json())
        .then(data => {
            hideLoading();
            if (data.error) {
                showToast(data.error, 'error');
                return;
            }

            showToast('단백질 일반화 키워드 추출 성공!');
            extractResultsCard.classList.remove('hidden');

            // Candidates Bar Chart
            if (data.chart_candidates) {
                const cCands = JSON.parse(data.chart_candidates);
                cCands.layout.paper_bgcolor = 'transparent';
                cCands.layout.plot_bgcolor = 'transparent';
                cCands.layout.font = { color: 'hsl(215, 20%, 75%)', family: 'Inter' };
                Plotly.newPlot('extract-cands-chart', cCands.data, cCands.layout, { responsive: true });
            }

            // Preview Table
            renderPreviewTable('extract-preview-table', data.preview_columns, data.preview_data);

            // Download Link
            btnDownloadExtract.href = data.excel_download_url;

            setTimeout(() => window.dispatchEvent(new Event('resize')), 200);
        })
        .catch(err => {
            hideLoading();
            showToast('키워드 추출 연산 에러가 발생했습니다.', 'error');
            console.error(err);
        });
    });

    // -------------------------------------------------------------------
    // 7. Mode 5: 기사용 원료 2차 매칭 엔진
    // -------------------------------------------------------------------
    const matchMasterRadios = document.getElementsByName('match_master_source');
    const matchMasterDefaultGroup = document.getElementById('match-master-default-group');
    const matchMasterUploadGroup = document.getElementById('match-master-upload-group');
    const matchKwSheetGroup = document.getElementById('match-kw-sheet-group');
    const matchKwSheetSelect = document.getElementById('match-kw-sheet-select');
    const btnRunMatch = document.getElementById('btn-run-match');
    const matchResultsCard = document.getElementById('match-results-card');
    const btnDownloadMatch = document.getElementById('btn-download-match');

    matchMasterRadios.forEach(r => {
        r.addEventListener('change', () => {
            if (r.value === 'custom') {
                matchMasterDefaultGroup.classList.add('hidden');
                matchMasterUploadGroup.classList.remove('hidden');
                state.masterMatchSource = 'custom';
            } else {
                matchMasterDefaultGroup.classList.remove('hidden');
                matchMasterUploadGroup.classList.add('hidden');
                state.masterMatchSource = 'default';
            }
        });
    });

    setupDragAndDrop('match-master-upload-zone', 'match-master-file-input', (files) => {
        state.matchMasterFile = files[0];
    });

    setupDragAndDrop('match-kw-upload-zone', 'match-kw-file-input', (files) => {
        state.matchKwFile = files[0];
        
        // 키워드 엑셀의 시트 파싱
        const formData = new FormData();
        formData.append('file', state.matchKwFile);
        
        showLoading('시트 구조 파악 중...');
        fetch('/api/upload', {
            method: 'POST',
            body: formData
        })
        .then(res => res.json())
        .then(data => {
            hideLoading();
            if (data.sheet_names && data.sheet_names.length > 0) {
                matchKwSheetSelect.innerHTML = '';
                data.sheet_names.forEach(sheet => {
                    const opt = document.createElement('option');
                    opt.value = sheet;
                    opt.textContent = sheet;
                    matchKwSheetSelect.appendChild(opt);
                });
                matchKwSheetGroup.classList.remove('hidden');
            } else {
                matchKwSheetGroup.classList.add('hidden');
            }
        })
        .catch(err => {
            hideLoading();
            console.error(err);
        });
    });

    btnRunMatch.addEventListener('click', () => {
        if (!state.matchKwFile) {
            showToast('키워드 추출 완료 결과 파일을 올려주세요.', 'error');
            return;
        }

        const formData = new FormData();
        formData.append('use_default', state.masterMatchSource === 'default');
        
        if (state.masterMatchSource === 'default') {
            const defaultName = document.getElementById('match-master-default-select').value;
            formData.append('default_name', defaultName);
        } else {
            if (!state.matchMasterFile) {
                showToast('비교 매칭할 마스터 원료 파일을 선택해주세요.', 'error');
                return;
            }
            formData.append('master_file', state.matchMasterFile);
        }
        
        formData.append('kw_file', state.matchKwFile);
        formData.append('kw_sheet_select', matchKwSheetSelect.value || '');

        showLoading('5단계 계층 매칭 통계 엔진 가동 중 (정확명, Base명, 파생후보, 유사성 연산)...');

        fetch('/api/second-match', {
            method: 'POST',
            body: formData
        })
        .then(res => res.json())
        .then(data => {
            hideLoading();
            if (data.error) {
                showToast(data.error, 'error');
                return;
            }

            showToast('계층 매칭 통계 처리 성공!');
            matchResultsCard.classList.remove('hidden');

            // Metrics
            document.getElementById('match-rate-val').textContent = `${data.match_rate}%`;
            document.getElementById('match-ratio-desc').textContent = `${data.matched_count}/${data.total_count}건 매칭`;

            // Breakdown
            const bdown = document.getElementById('match-type-breakdown');
            bdown.innerHTML = '';
            
            const typeLabels = {
                'exact_simplified_match': '🎯 Simplified 정확',
                'exact_base_match': '✅ Base 정확',
                'derivative_candidate_match': '🧪 파생 후보',
                'broad_contains_match': '🔍 부분 포함',
                'no_match': '❌ 미매칭'
            };
            
            Object.keys(data.type_summary).forEach(key => {
                const lbl = typeLabels[key] || key;
                const count = data.type_summary[key];
                const pct = (count / data.total_count * 100).toFixed(1);
                
                const pill = document.createElement('span');
                pill.className = 'metric-pill';
                pill.textContent = `${lbl}: ${count}건 (${pct}%)`;
                bdown.appendChild(pill);
            });

            // Cache data in window for front filtering
            window._matchPreviewData = {
                columns: data.preview_columns,
                records: data.preview_data
            };

            // Preview Table
            applyMatchPreviewFilter('전체');

            // Download link
            btnDownloadMatch.href = data.excel_download_url;
        })
        .catch(err => {
            hideLoading();
            showToast('매칭 처리 중 오류 발생', 'error');
            console.error(err);
        });
    });

    // Preview table filtering for Match Results
    const matchFilters = document.getElementsByName('match_preview_filter');
    matchFilters.forEach(f => {
        f.addEventListener('change', () => {
            applyMatchPreviewFilter(f.value);
        });
    });

    function applyMatchPreviewFilter(filterVal) {
        if (!window._matchPreviewData) return;
        
        let filteredRecords = window._matchPreviewData.records;
        
        if (filterVal === '매칭됨만') {
            filteredRecords = window._matchPreviewData.records.filter(r => r.Match_Type !== 'no_match');
        } else if (filterVal === '미매칭만') {
            filteredRecords = window._matchPreviewData.records.filter(r => r.Match_Type === 'no_match');
        }

        renderPreviewTable('match-preview-table', window._matchPreviewData.columns, filteredRecords);
    }

    // -------------------------------------------------------------------
    // 8. 공통 미리보기 테이블 렌더러 (with Usable Flag highlighters)
    // -------------------------------------------------------------------
    function renderPreviewTable(targetId, columns, dataList) {
        const container = document.getElementById(targetId);
        container.innerHTML = '';
        
        if (!dataList || dataList.length === 0) {
            container.innerHTML = `
                <div class="empty-state">
                    <i class="fa-solid fa-info-circle"></i>
                    <p>테이블에 표시할 데이터가 없습니다.</p>
                </div>
            `;
            return;
        }

        const table = document.createElement('table');
        table.className = 'data-table';
        
        // Thead
        const thead = document.createElement('thead');
        const trH = document.createElement('tr');
        columns.forEach(col => {
            const th = document.createElement('th');
            th.textContent = col;
            trH.appendChild(th);
        });
        thead.appendChild(trH);
        table.appendChild(thead);

        // Tbody
        const tbody = document.createElement('tbody');
        dataList.forEach(row => {
            const trD = document.createElement('tr');
            columns.forEach(col => {
                const td = document.createElement('td');
                const val = row[col];
                
                if (col === 'Usable_Flag') {
                    if (val === 'Y') {
                        td.innerHTML = `<span class="usable-flag-y">Y</span>`;
                    } else if (val === 'N') {
                        td.innerHTML = `<span class="usable-flag-n">N</span>`;
                    } else {
                        td.innerHTML = `<span class="usable-flag-y" style="background-color: var(--accent-orange-glow); color: var(--accent-orange)">${val}</span>`;
                    }
                } else if (typeof val === 'number') {
                    td.textContent = val.toFixed(5);
                } else {
                    td.textContent = val;
                }
                td.title = val;
                trD.appendChild(td);
            });
            tbody.appendChild(trD);
        });
        table.appendChild(tbody);
        container.appendChild(table);
    }

    // Main Tab controller inside Single Precision result card
    const singleTabBtns = singleResultCard.querySelectorAll('.tab-btn');
    const singleTabContents = singleResultCard.querySelectorAll('.tab-content');

    singleTabBtns.forEach(btn => {
        btn.addEventListener('click', () => {
            const targetTab = btn.getAttribute('data-tab');
            
            singleTabBtns.forEach(b => b.classList.remove('active'));
            singleTabContents.forEach(c => c.classList.remove('active'));
            
            btn.classList.add('active');
            document.getElementById(targetTab).classList.add('active');
            
            // Plotly size refresh
            window.dispatchEvent(new Event('resize'));
        });
    });
});
