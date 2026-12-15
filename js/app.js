/**
 * 動支及黏存單自動產生系統 - 主程式
 */

document.addEventListener('DOMContentLoaded', () => {
    // ===== DOM 元素 =====
    const uploadArea = document.getElementById('uploadArea');
    const pdfInput = document.getElementById('pdfInput');
    const fileInfo = document.getElementById('fileInfo');
    const fileName = document.getElementById('fileName');
    const removeFileBtn = document.getElementById('removeFile');
    const step2 = document.getElementById('step2');
    const step3 = document.getElementById('step3');
    const step4 = document.getElementById('step4');
    const parsedBody = document.getElementById('parsedBody');
    const addItemBtn = document.getElementById('addItemBtn');
    const generateBtn = document.getElementById('generateBtn');
    const loadingOverlay = document.getElementById('loadingOverlay');
    const loadingText = document.getElementById('loadingText');
    const templateType = document.getElementById('templateType');
    const purposeInput = document.getElementById('purposeInput');

    // 預算科目選單資料（從 Excel 擷取）
    const budgetCategories = {
        '預算內': {
            '用人費用': ['113職員薪金','114工員工資','121聘用人員薪金','122約僱職員薪金','124兼職人員酬金','131加班費','151考績獎金','152年終獎金','15Y 其他獎金','161職員退休及離職金','162工員退休及離職金','181分擔員工保險費','183傷病醫藥費','18Y其他福利費'],
            '服務費用': ['212工作場所電費','214工作場所水費','221郵費','222電話費','224數據通信費','231國內旅費','235貨物運費','241印刷及裝訂費','252一般房屋修護費','254其他建築修護費','255機械及設備修護費','257什項設備修護費','26Y其他保險費','276佣金、匯費、經理費及手續費','279外包費','27D計時與計件人員酬金','27F體育活動費','285講課鐘點稿費出席審查及查詢費','287委託檢驗(定)試驗認證費','288委託考選訓練費','28A電子計算機軟體服務費','291公共關係費'],
            '材料及用品費': ['315設備零件','321辦公(事務)用品','322報章什誌','323農業與園藝用品及環境美化費','328醫療用品','32Y其他'],
            '租金、償債與利息': ['451機器租賃'],
            '稅捐及規費': ['612一般土地地價稅'],
            '會費、捐助、補助、分攤、照護、救濟與交流活動費': ['713職業團體會費','726獎助學員生給與','73Y分擔其他費用','743獎勵費用','751技能競賽'],
            '其他': ['91Y其他'],
            '營建及修建工程': ['513擴充改良房屋建築及設備'],
            '交通及運輸設備': ['515購置交通及運輸設備'],
            '其他設備': ['514購置機械及設備','516購置什項設備'],
            '無形資產': ['521購置電腦軟體']
        },
        // 代收代辦子目：來自 js/agency-items.js（由 tools/update_agency_items.py 從會計室子目表產生）
        '代收代辦': window.AGENCY_CATEGORIES || {}
    };

    // 狀態
    let parsedData = null;
    let currentFile = null;

    // ===== 初始化 =====
    initDate();
    initLocalStorage();   // A4：含 updateCategorySelects()
    initModeDetection();

    // ===== 事件綁定 =====

    // 拖放上傳
    uploadArea.addEventListener('dragover', (e) => {
        e.preventDefault();
        uploadArea.classList.add('drag-over');
    });

    uploadArea.addEventListener('dragleave', () => {
        uploadArea.classList.remove('drag-over');
    });

    uploadArea.addEventListener('drop', (e) => {
        e.preventDefault();
        uploadArea.classList.remove('drag-over');
        const files = e.dataTransfer.files;
        if (files.length > 0 && files[0].type === 'application/pdf') {
            handleFile(files[0]);
        } else {
            showToast('請上傳 PDF 格式的檔案', 'error');
        }
    });

    // 點擊上傳區域
    uploadArea.addEventListener('click', (e) => {
        if (e.target.tagName !== 'LABEL' && e.target.tagName !== 'INPUT') {
            pdfInput.click();
        }
    });

    pdfInput.addEventListener('change', (e) => {
        if (e.target.files.length > 0) {
            handleFile(e.target.files[0]);
        }
    });

    // 移除檔案
    removeFileBtn.addEventListener('click', () => {
        resetAll();
    });

    let receiptMode = false;
    // 手動輸入模式（不上傳報價單）
    document.getElementById('manualModeBtn')?.addEventListener('click', () => {
        receiptMode = false;
        document.getElementById('qtyHeader').textContent = '數量';
        document.getElementById('payerGroup').style.display = 'none';
        parsedData = { vendorName: '', quoteDate: '', totalAmount: 0, items: [] };
        displayParsedData(parsedData);
        showSteps();
        updateCategorySelects();
        addItemRow({ name: '', quantity: 0, unitPrice: 0, subtotal: 0 }, 1);
        updatePreview();
        showToast('手動輸入模式：直接填品名、數量、單價', 'success');
    });

    // 領據模式（講師／社團老師鐘點費）：科目 285、數時、付代墊人
    document.getElementById('receiptModeBtn')?.addEventListener('click', () => {
        receiptMode = true;
        parsedData = { vendorName: '', quoteDate: '', totalAmount: 0, items: [] };
        displayParsedData(parsedData);
        showSteps();
        updateCategorySelects();
        document.getElementById('qtyHeader').textContent = '數時';
        document.getElementById('payerGroup').style.display = 'block';
        const payer = document.getElementById('payerInput');
        payer.value = localStorage.getItem('haihu-budget-payer') || '';
        document.getElementById('budgetCategory').value = '285';
        purposeInput.placeholder = '例：B3數位教學指引培力工作坊講師費。';
        addItemRow({ name: '研習講師費', quantity: 0, unitPrice: 0, subtotal: 0 }, 1);
        updatePreview();
        showToast('領據模式：填時數與每小時單價，科目已預填 285', 'success');
    });
    // 薪資模式（約僱人員）：科目 122、用途自動、品項自動、清冊存本機
    let salaryMode = false;
    const SAL_FIELDS = ['salTitle','salName','salPeriod','salPoint','salGross','salSelfHealth','salSelfLabor','salSelfPension','salOrgHealth','salOrgLabor','salOrgPension'];
    function salNum(id) { return Number(String(document.getElementById(id)?.value || '').replace(/,/g, '')) || 0; }
    function updateSalary() {
        const gross = salNum('salGross');
        const self = salNum('salSelfHealth') + salNum('salSelfLabor') + salNum('salSelfPension');
        const org = salNum('salOrgHealth') + salNum('salOrgLabor') + salNum('salOrgPension');
        const net = gross - self, total = gross + org;
        const info = document.getElementById('salaryInfo');
        if (info) info.textContent = `自付合計 ${self.toLocaleString()}／實領 ${net.toLocaleString()}／機關補助合計 ${org.toLocaleString()}／動支總額 ${total.toLocaleString()} 元`;
        const data = {}; SAL_FIELDS.forEach(id => data[id] = document.getElementById(id)?.value || '');
        localStorage.setItem('haihu-budget-salary', JSON.stringify(data));
        const row = parsedBody.querySelector('tr');
        if (row && salaryMode) {
            const month = parseInt(document.getElementById('dateMonth').value, 10) || '';
            row.querySelector('[data-field="name"]').textContent = `約僱人員${month}月薪資`;
            row.querySelector('[data-field="quantity"]').textContent = 1;
            row.querySelector('[data-field="unitPrice"]').textContent = total ? total.toLocaleString() : '';
            updateRowSubtotal(row);
        }
        updatePreview();
    }
    SAL_FIELDS.forEach(id => document.getElementById(id)?.addEventListener('input', updateSalary));
    document.getElementById('salaryModeBtn')?.addEventListener('click', () => {
        salaryMode = true; receiptMode = false;
        parsedData = { vendorName: '', quoteDate: '', totalAmount: 0, items: [] };
        displayParsedData(parsedData); showSteps(); updateCategorySelects();
        document.getElementById('salaryGroup').style.display = 'block';
        document.getElementById('payerGroup').style.display = 'none';
        document.getElementById('budgetCategory').value = '122充實行政人力經費';
        const month = parseInt(document.getElementById('dateMonth').value, 10) || '';
        purposeInput.value = `約僱人員${month}月薪資`;
        document.getElementById('payeeType').value = 'salaryAccount';
        const defaults = { salName: '黃啟瑞', salPoint: '310', salGross: '45121', salSelfHealth: '2130', salSelfLabor: '1191', salOrgHealth: '2216', salOrgLabor: '4223', salOrgPension: '2748' };
        try {
            const saved = JSON.parse(localStorage.getItem('haihu-budget-salary')) || {};
            SAL_FIELDS.forEach(id => { document.getElementById(id).value = saved[id] || defaults[id] || document.getElementById(id).value; });
        } catch { SAL_FIELDS.forEach(id => { if (defaults[id]) document.getElementById(id).value = defaults[id]; }); }
        const salMonth = document.getElementById('salMonth');
        if (salMonth && salMonth.options.length <= 1) {
            for (let m = 1; m <= 12; m++) { const o = document.createElement('option'); o.value = m; o.textContent = m + '月'; salMonth.appendChild(o); }
        }
        if (salMonth) {
            salMonth.value = month || '';
            const setPeriod = () => {
                const m = parseInt(salMonth.value, 10); if (!m) return;
                const y = parseInt(document.getElementById('dateYear').value, 10) || 115;
                const last = new Date(y + 1911, m, 0).getDate();
                document.getElementById('salPeriod').value = `${y}/${m}/1-${y}/${m}/${last}`;
                document.getElementById('dateMonth').value = m;
                purposeInput.value = `約僱人員${m}月薪資`;
                updateSalary();
            };
            salMonth.onchange = setPeriod; setPeriod();
        }
        document.getElementById('payeeName').value = document.getElementById('salName').value || '';
        addItemRow({ name: `約僱人員${month}月薪資`, quantity: 1, unitPrice: 0, subtotal: 0 }, 1);
        updateSalary();
        showToast('薪資模式：填應領與保險金額，實領與總額自動算', 'success');
    });
    document.getElementById('payerInput')?.addEventListener('input', (e) => {
        localStorage.setItem('haihu-budget-payer', e.target.value.trim());
    });

    // 新增品項
    addItemBtn.addEventListener('click', () => {
        const currentCount = parsedBody.querySelectorAll('tr').length;
        if (currentCount >= 8) {
            showToast('最多只能填入 8 筆品項', 'error');
            return;
        }
        addItemRow({ name: '', quantity: 0, unitPrice: 0, subtotal: 0 }, currentCount + 1);
        updatePreview();
    });

    // 表單類型切換
    templateType.addEventListener('change', () => {
        updateCategorySelects();
        updatePreview();
        saveSettings();
    });

    // 產生 Excel
    generateBtn.addEventListener('click', () => {
        generateExcel();
    });

    // 監聽表單變更以更新預覽
    document.getElementById('unitSelect').addEventListener('change', () => { updatePreview(); saveSettings(); });
    purposeInput.addEventListener('input', updatePreview);

    // 用途說明常用內容（存在這台電腦的瀏覽器）
    const PURPOSE_KEY = 'haihu-budget-purposes';
    function loadPurposes() {
        try { return JSON.parse(localStorage.getItem(PURPOSE_KEY)) || []; } catch { return []; }
    }
    function renderPurposes() {
        const sel = document.getElementById('purposeSelect');
        if (!sel) return;
        const arr = loadPurposes();
        sel.innerHTML = arr.length
            ? '<option value="">★ 選擇常用用途說明</option>' + arr.map((p, i) => `<option value="${i}">${escapeHtml(p)}</option>`).join('')
            : '<option value="">★ 常用用途說明（尚未儲存）</option>';
    }
    renderPurposes();
    document.getElementById('purposeSelect')?.addEventListener('change', (e) => {
        const v = loadPurposes()[Number(e.target.value)];
        if (v) { purposeInput.value = v; updatePreview(); }
    });
    document.getElementById('savePurposeBtn')?.addEventListener('click', () => {
        const v = purposeInput.value.trim();
        if (!v) { showToast('先輸入用途說明再存為常用', 'error'); return; }
        const arr = loadPurposes();
        if (!arr.includes(v)) { arr.unshift(v); localStorage.setItem(PURPOSE_KEY, JSON.stringify(arr.slice(0, 50))); renderPurposes(); }
        showToast('已存為常用用途說明', 'success');
    });
    document.getElementById('deletePurposeBtn')?.addEventListener('click', () => {
        const v = purposeInput.value.trim();
        const arr = loadPurposes().filter(p => p !== v);
        localStorage.setItem(PURPOSE_KEY, JSON.stringify(arr));
        renderPurposes();
        showToast('已刪除此常用用途說明', 'success');
    });
    // 常用品項（含單價，存在這台電腦的瀏覽器）
    const ITEM_KEY = 'haihu-budget-common-items';
    function loadCommonItems() {
        try { return JSON.parse(localStorage.getItem(ITEM_KEY)) || []; } catch { return []; }
    }
    function renderCommonItems() {
        const sel = document.getElementById('commonItemSelect');
        if (!sel) return;
        const arr = loadCommonItems();
        sel.innerHTML = arr.length
            ? '<option value="">★ 選擇常用品項</option>' + arr.map((it, i) =>
                `<option value="${i}">${escapeHtml(it.name)}${it.unitPrice ? `（單價 ${Number(it.unitPrice).toLocaleString()}）` : ''}</option>`).join('')
            : '<option value="">★ 常用品項（尚未儲存）</option>';
    }
    renderCommonItems();
    document.getElementById('saveCommonItemsBtn')?.addEventListener('click', () => {
        const items = getItemsFromTable();
        if (!items.length) { showToast('先輸入品項再存為常用', 'error'); return; }
        const arr = loadCommonItems();
        items.forEach(it => {
            const found = arr.find(a => a.name === it.name);
            if (found) found.unitPrice = it.unitPrice;
            else arr.unshift({ name: it.name, unitPrice: it.unitPrice });
        });
        localStorage.setItem(ITEM_KEY, JSON.stringify(arr.slice(0, 100)));
        renderCommonItems();
        showToast(`已存 ${items.length} 筆常用品項`, 'success');
    });
    document.getElementById('addCommonItemBtn')?.addEventListener('click', () => {
        const sel = document.getElementById('commonItemSelect');
        const it = loadCommonItems()[Number(sel.value)];
        if (!it) { showToast('先從下拉選一個常用品項', 'error'); return; }
        const rows = parsedBody.querySelectorAll('tr');
        const emptyRow = [...rows].find(tr => !tr.querySelector('[data-field="name"]').textContent.trim());
        if (emptyRow) {
            emptyRow.querySelector('[data-field="name"]').textContent = it.name;
            emptyRow.querySelector('[data-field="quantity"]').textContent = 1;
            emptyRow.querySelector('[data-field="unitPrice"]').textContent = it.unitPrice ? Number(it.unitPrice).toLocaleString() : '';
            updateRowSubtotal(emptyRow);
        } else {
            if (rows.length >= 8) { showToast('最多只能填入 8 筆品項', 'error'); return; }
            addItemRow({ name: it.name, quantity: 1, unitPrice: it.unitPrice, subtotal: it.unitPrice }, rows.length + 1);
        }
        updatePreview();
        showToast(`已加入常用品項：${it.name}`, 'success');
    });
    document.getElementById('deleteCommonItemBtn')?.addEventListener('click', () => {
        const sel = document.getElementById('commonItemSelect');
        const arr = loadCommonItems();
        const it = arr[Number(sel.value)];
        if (!it) { showToast('先從下拉選一個常用品項', 'error'); return; }
        arr.splice(Number(sel.value), 1);
        localStorage.setItem(ITEM_KEY, JSON.stringify(arr));
        renderCommonItems();
        showToast(`已刪除常用品項：${it.name}`, 'success');
    });
    document.getElementById('dateYear').addEventListener('input', updatePreview);
    document.getElementById('dateMonth').addEventListener('input', updatePreview);
    document.getElementById('dateDay').addEventListener('input', updatePreview);
    // 預算科目：手動輸入＋常用科目（存在這台電腦的瀏覽器）
    const SUBJECT_KEY = 'haihu-budget-common-subjects';
    const subjectInput = document.getElementById('budgetCategory');
    function loadSubjects() {
        try { return JSON.parse(localStorage.getItem(SUBJECT_KEY)) || []; } catch { return []; }
    }
    function renderSubjects() {
        const sel = document.getElementById('subjectSelect');
        if (!sel) return;
        const arr = loadSubjects();
        sel.innerHTML = arr.length
            ? '<option value="">★ 選擇常用科目</option>' + arr.map((v, i) => `<option value="${i}">${escapeHtml(v)}</option>`).join('')
            : '<option value="">★ 常用科目（尚未儲存）</option>';
    }
    renderSubjects();
    document.getElementById('subjectSelect')?.addEventListener('change', (e) => {
        const v = loadSubjects()[Number(e.target.value)];
        if (v) { subjectInput.value = v; updatePreview(); saveSettings(); }
    });
    subjectInput.addEventListener('input', () => { updatePreview(); saveSettings(); });
    document.getElementById('saveSubjectBtn')?.addEventListener('click', () => {
        const v = subjectInput.value.trim();
        if (!v) { showToast('先輸入預算科目再存為常用', 'error'); return; }
        const arr = loadSubjects();
        if (!arr.includes(v)) { arr.unshift(v); localStorage.setItem(SUBJECT_KEY, JSON.stringify(arr.slice(0, 50))); renderSubjects(); }
        showToast('已存為常用科目', 'success');
    });
    document.getElementById('deleteSubjectBtn')?.addEventListener('click', () => {
        const v = subjectInput.value.trim();
        localStorage.setItem(SUBJECT_KEY, JSON.stringify(loadSubjects().filter(x => x !== v)));
        renderSubjects();
        showToast('已刪除此常用科目', 'success');
    });

    // 支出科目分攤表（欄位與常用組合存在這台電腦的瀏覽器）
    const SPLIT_KEY = 'haihu-budget-split-rows';
    const SPLIT_COMMON_KEY = 'haihu-budget-split-common';
    const splitBody = document.getElementById('splitBody');
    function addSplitRow(r = {}) {
        if (!splitBody || splitBody.rows.length >= 8) return;
        const tr = document.createElement('tr');
        tr.innerHTML = ['code','plan','subject','amount','desc','note'].map(f =>
            `<td><input data-split="${f}" value="${escapeHtml(r[f] ?? '')}" style="width:100%;box-sizing:border-box;" ${f==='amount'?'inputmode="numeric"':''}></td>`).join('')
            + '<td><button type="button" class="btn btn-outline" data-split-del style="padding:2px 8px;">✕</button></td>';
        tr.querySelector('[data-split-del]').addEventListener('click', () => { tr.remove(); saveSplitRows(); });
        tr.querySelectorAll('input').forEach(inp => inp.addEventListener('input', saveSplitRows));
        splitBody.appendChild(tr);
    }
    function getSplitRows() {
        if (!splitBody) return [];
        return [...splitBody.rows].map(tr => {
            const o = {};
            tr.querySelectorAll('[data-split]').forEach(inp => o[inp.dataset.split] = inp.value.trim());
            o.amount = Number(String(o.amount).replace(/,/g, '')) || 0;
            return o;
        }).filter(r => r.code || r.plan || r.subject || r.amount);
    }
    function saveSplitRows() {
        localStorage.setItem(SPLIT_KEY, JSON.stringify(getSplitRows()));
        const total = getSplitRows().reduce((s, r) => s + r.amount, 0);
        const itemsTotal = getItemsFromTable().reduce((s, it) => s + (Number(it.quantity)||0) * (Number(it.unitPrice)||0), 0);
        const info = document.getElementById('splitTotalInfo');
        if (info) info.textContent = `分攤合計 ${total.toLocaleString()} 元／品項總金額 ${itemsTotal.toLocaleString()} 元` + (total === itemsTotal && total > 0 ? ' ✓ 相符' : '（不相符請檢查）');
    }
    function loadSplitCommon() {
        try { return JSON.parse(localStorage.getItem(SPLIT_COMMON_KEY)) || []; } catch { return []; }
    }
    function renderSplitCommon() {
        const sel = document.getElementById('splitCommonSelect');
        if (!sel) return;
        const arr = loadSplitCommon();
        sel.innerHTML = arr.length
            ? '<option value="">★ 選擇常用分攤組合</option>' + arr.map((c, i) => `<option value="${i}">${escapeHtml(c.name)}</option>`).join('')
            : '<option value="">★ 常用分攤組合（尚未儲存）</option>';
    }
    document.getElementById('splitToggle')?.addEventListener('change', (e) => {
        document.getElementById('splitArea').style.display = e.target.checked ? '' : 'none';
        localStorage.setItem('haihu-budget-split-on', e.target.checked ? '1' : '');
        if (e.target.checked && splitBody && !splitBody.rows.length) {
            let saved = [];
            try { saved = JSON.parse(localStorage.getItem(SPLIT_KEY)) || []; } catch {}
            (saved.length ? saved : [{}, {}]).forEach(addSplitRow);
            saveSplitRows();
        }
    });
    document.getElementById('splitAddRowBtn')?.addEventListener('click', () => addSplitRow());
    document.getElementById('splitSaveCommonBtn')?.addEventListener('click', () => {
        const rows = getSplitRows();
        if (!rows.length) { showToast('先填分攤列再存常用', 'error'); return; }
        const name = rows.map(r => r.subject || r.plan).filter(Boolean).join('＋') || '分攤組合';
        const arr = loadSplitCommon().filter(c => c.name !== name);
        arr.unshift({ name, rows: rows.map(r => ({ ...r, amount: '' })) });
        localStorage.setItem(SPLIT_COMMON_KEY, JSON.stringify(arr.slice(0, 30)));
        renderSplitCommon();
        showToast('已存為常用分攤組合（金額下次再填）', 'success');
    });
    document.getElementById('splitLoadCommonBtn')?.addEventListener('click', () => {
        const sel = document.getElementById('splitCommonSelect');
        const c = loadSplitCommon()[Number(sel.value)];
        if (!c) { showToast('先選一個常用組合', 'error'); return; }
        splitBody.innerHTML = '';
        c.rows.forEach(addSplitRow);
        saveSplitRows();
    });
    document.getElementById('splitDeleteCommonBtn')?.addEventListener('click', () => {
        const sel = document.getElementById('splitCommonSelect');
        const arr = loadSplitCommon();
        if (!arr[Number(sel.value)]) { showToast('先選一個常用組合', 'error'); return; }
        arr.splice(Number(sel.value), 1);
        localStorage.setItem(SPLIT_COMMON_KEY, JSON.stringify(arr));
        renderSplitCommon();
        showToast('已刪除常用組合', 'success');
    });
    renderSplitCommon();
    if (localStorage.getItem('haihu-budget-split-on')) {
        const t = document.getElementById('splitToggle');
        if (t) { t.checked = true; t.dispatchEvent(new Event('change')); }
    }

    // ===== 核心函式 =====

    async function handleFile(file) {
        currentFile = file;
        fileName.textContent = file.name;
        fileInfo.style.display = 'block';
        uploadArea.style.display = 'none';

        showLoading('正在解析 PDF 報價單...');

        try {
            parsedData = await PDFParser.parse(file, (msg) => showLoading(msg));
            if (parsedData.items.length === 0 && window.AIParse) {
                const sess = await AIParse.session().catch(() => null);
                if (sess) {
                    showLoading('規則解析不到，正在用 AI 辨識報價單...');
                    try {
                        const ai = await AIParse.parse(file);
                        if (ai && ai.items && ai.items.length) parsedData = ai;
                    } catch (e) { console.warn('AI 辨識失敗', e); }
                } else {
                    showToast('解析不到品項：登入學校帳號可用 AI 辨識', 'error');
                    if (confirm('這份報價單規則解析不到品項。要登入學校 Google 帳號，用 AI 辨識嗎？')) {
                        await AIParse.login();
                        return;
                    }
                }
            }
            hideLoading();

            const count = parsedData.items.length;
            if (count === 0) {
                showToast('未能從 PDF 中解析出品項資料，請手動新增', 'error');
            } else {
                showToast(`成功解析 ${count} 筆品項`, 'success');
            }

            // A3：超過 8 筆品項警告
            const warningBox = document.getElementById('overLimitWarning');
            if (count > 8) {
                document.getElementById('totalItemCount').textContent = count;
                warningBox.style.display = 'flex';
            } else {
                warningBox.style.display = 'none';
            }

            displayParsedData(parsedData);
            showSteps();
            updateCategorySelects();
            updatePreview();
        } catch (err) {
            hideLoading();
            showToast('PDF 解析失敗：' + err.message, 'error');
            console.error(err);
        }
    }

    function displayParsedData(data) {
        // 報價單資訊
        document.getElementById('vendorName').textContent = data.vendorName || '-';
        document.getElementById('quoteDate').textContent = data.quoteDate || '-';
        document.getElementById('totalAmount').textContent = data.totalAmount
            ? `NT$ ${data.totalAmount.toLocaleString()}`
            : '-';

        // 品項表格
        parsedBody.innerHTML = '';
        data.items.forEach((item, idx) => {
            addItemRow(item, idx + 1);
        });
    }

    function addItemRow(item, seq) {
        const tr = document.createElement('tr');
        tr.innerHTML = `
            <td class="col-seq">${seq}</td>
            <td class="col-name" contenteditable="true" data-field="name">${escapeHtml(item.name)}</td>
            <td class="col-qty"><span contenteditable="true" data-field="quantity">${item.quantity || ''}</span> <button type="button" class="btn-yishi" title="數量改一式">一式</button></td>
            <td class="col-price" contenteditable="true" data-field="unitPrice">${item.unitPrice ? item.unitPrice.toLocaleString() : ''}</td>
            <td class="col-subtotal">${item.subtotal ? item.subtotal.toLocaleString() : ''}</td>
            <td class="col-action">
                <button class="btn-delete-row" title="刪除此品項">
                    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
                        <polyline points="3 6 5 6 21 6"/><path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6m3 0V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"/>
                    </svg>
                </button>
            </td>
        `;

        tr.querySelector('.btn-yishi').addEventListener('click', () => {
            tr.querySelector('[data-field="quantity"]').textContent = '一式';
            updateRowSubtotal(tr); updatePreview();
        });
        // 刪除按鈕
        tr.querySelector('.btn-delete-row').addEventListener('click', () => {
            tr.remove();
            reindexRows();
            updatePreview();
        });

        // 編輯事件：更新小計
        const editableCells = tr.querySelectorAll('[contenteditable]');
        editableCells.forEach(cell => {
            cell.addEventListener('blur', () => {
                updateRowSubtotal(tr);
                updatePreview();
            });
            cell.addEventListener('keydown', (e) => {
                if (e.key === 'Enter') {
                    e.preventDefault();
                    cell.blur();
                }
            });
        });

        parsedBody.appendChild(tr);
    }

    function updateRowSubtotal(tr) {
        const qtyText = tr.querySelector('[data-field="quantity"]').textContent.trim();
        const qty = qtyText.includes('一式') ? 1 : parseNumber(qtyText);
        const price = parseNumber(tr.querySelector('[data-field="unitPrice"]').textContent);
        const subtotal = Math.round(qty * price);
        tr.querySelector('.col-subtotal').textContent = subtotal ? subtotal.toLocaleString() : '';
    }

    function reindexRows() {
        const rows = parsedBody.querySelectorAll('tr');
        rows.forEach((tr, idx) => {
            tr.querySelector('.col-seq').textContent = idx + 1;
        });
    }

    function getItemsFromTable() {
        const rows = parsedBody.querySelectorAll('tr');
        const items = [];
        rows.forEach(tr => {
            const name = tr.querySelector('[data-field="name"]').textContent.trim();
            const qtyText = tr.querySelector('[data-field="quantity"]').textContent.trim();
            const qty = qtyText.includes('一式') ? '一式' : parseNumber(qtyText);
            const price = parseNumber(tr.querySelector('[data-field="unitPrice"]').textContent);
            if (name) {
                items.push({
                    name: name,
                    quantity: qty,
                    unitPrice: price,
                    subtotal: Math.round((qty === '一式' ? 1 : qty) * price)
                });
            }
        });
        return items;
    }

    function showSteps() {
        step2.style.display = 'block';
        step3.style.display = 'block';
        step4.style.display = 'block';
        // 滾動到解析結果
        step2.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }

    function resetAll() {
        currentFile = null;
        parsedData = null;
        pdfInput.value = '';
        fileInfo.style.display = 'none';
        uploadArea.style.display = 'block';
        step2.style.display = 'none';
        step3.style.display = 'none';
        step4.style.display = 'none';
        parsedBody.innerHTML = '';
    }

    // ===== 預算科目選單 =====

    function updateCategorySelects() { /* 科目已改手動輸入 */ }

    function populateCategories(type) { /* 科目已改手動輸入 */ }

    function updateSubCategory(type) { /* 科目已改手動輸入 */ }

    // ===== A4：LocalStorage 記憶設定 =====

    const LS_PREFIX = 'smes_budget_';
    const LS_FIELDS = ['templateType', 'unitSelect', 'budgetCategory'];

    function saveSettings() {
        try {
            LS_FIELDS.forEach(id => {
                const el = document.getElementById(id);
                if (el) localStorage.setItem(LS_PREFIX + id, el.value);
            });
        } catch {}
    }

    function initLocalStorage() {
        try {
            // 還原表單類型（需先還原才能初始化科目選單）
            const savedType = localStorage.getItem(LS_PREFIX + 'templateType');
            if (savedType) {
                const el = document.getElementById('templateType');
                if (el) el.value = savedType;
            }

            // 還原單位別
            const savedUnit = localStorage.getItem(LS_PREFIX + 'unitSelect');
            if (savedUnit) {
                const el = document.getElementById('unitSelect');
                if (el) el.value = savedUnit;
            }

            // 初始化科目選單（基於已還原的表單類型）
            updateCategorySelects();

            // 還原預算科目（手動輸入值）
            const savedSubject = localStorage.getItem(LS_PREFIX + 'budgetCategory');
            if (savedSubject) document.getElementById('budgetCategory').value = savedSubject;
        } catch {}
    }

    // ===== 日期初始化 =====

    function initDate() {
        const now = new Date();
        const rocYear = now.getFullYear() - 1911;
        document.getElementById('dateYear').value = rocYear;
        document.getElementById('dateMonth').value = now.getMonth() + 1;
        document.getElementById('dateDay').value = now.getDate();
    }

    // ===== 預覽 =====

    function updatePreview() {
        const items = getItemsFromTable();
        const summary = document.getElementById('previewSummary');

        if (items.length === 0) {
            summary.innerHTML = '<p style="color:var(--gray-400);text-align:center;">尚無品項資料</p>';
            return;
        }

        const type = templateType.value;
        const unit = document.getElementById('unitSelect').value;
        const purpose = purposeInput.value;
        const year = document.getElementById('dateYear').value;
        const month = document.getElementById('dateMonth').value;
        const day = document.getElementById('dateDay').value;

        let total = 0;
        let itemsHtml = '';
        items.forEach((item, i) => {
            total += item.subtotal;
            itemsHtml += `
                <div class="preview-row">
                    <span class="preview-label">${i + 1}. ${escapeHtml(item.name)}</span>
                    <span class="preview-value">NT$ ${item.subtotal.toLocaleString()}</span>
                </div>`;
        });

        summary.innerHTML = `
            <div class="preview-row">
                <span class="preview-label">表單類型</span>
                <span class="preview-value">${type}</span>
            </div>
            <div class="preview-row">
                <span class="preview-label">單位別</span>
                <span class="preview-value">${unit.trim()}</span>
            </div>
            <div class="preview-row">
                <span class="preview-label">日期</span>
                <span class="preview-value">${year || '?'}年${month || '?'}月${day || '?'}日</span>
            </div>
            <div class="preview-row">
                <span class="preview-label">用途說明</span>
                <span class="preview-value">${purpose || '(未填寫)'}</span>
            </div>
            <hr style="border:none;border-top:1px solid var(--gray-200);margin:8px 0;">
            ${itemsHtml}
            <div class="preview-row preview-total">
                <span class="preview-label">合計金額</span>
                <span class="preview-value">NT$ ${total.toLocaleString()}</span>
            </div>
        `;
    }

    // ===== 產生 Excel =====

    async function generateExcel() {
        const items = getItemsFromTable();
        if (items.length === 0) {
            showToast('請至少填入一筆品項', 'error');
            return;
        }

        const purpose = purposeInput.value.trim();
        if (!purpose) {
            showToast('請填寫用途說明', 'error');
            purposeInput.focus();
            return;
        }

        const type = templateType.value;
        const unit = document.getElementById('unitSelect').value;
        const year = parseInt(document.getElementById('dateYear').value, 10);
        const month = parseInt(document.getElementById('dateMonth').value, 10);
        const day = parseInt(document.getElementById('dateDay').value, 10);

        let budgetCat = '';
        let budgetSub = '';
        budgetCat = document.getElementById('budgetCategory').value;
        budgetSub = '';

        showLoading('正在產生動支及黏存單...');

        try {
            const data = await ExcelGenerator.generate({
                items: items,
                templateType: type,
                unit: unit,
                purpose: purpose,
                year: year,
                month: month,
                day: day,
                budgetCategory: budgetCat,
                budgetSubCategory: budgetSub,
                receiptMode: receiptMode,
                payerName: document.getElementById('payerInput')?.value.trim() || '',
                splitRows: document.getElementById('splitToggle')?.checked ? getSplitRows() : [],
                payeeType: document.getElementById('payeeType')?.value || 'vendor',
                payeeName: document.getElementById('payeeName')?.value.trim() || '',
                salary: salaryMode ? Object.fromEntries(SAL_FIELDS.map(id => [id, document.getElementById(id)?.value.trim() || ''])) : null
            });

            const dateStr = `${year}${String(month).padStart(2, '0')}${String(day).padStart(2, '0')}`;
            // 檔名含用途說明，例如：高年級電腦主機汰舊替換新(動支及黏存單_預算內)_1150616.xlsx
            // 過濾檔名不合法字元（\ / : * ? " < > |）避免下載失敗
            const safePurpose = purpose.replace(/[\\/:*?"<>|]/g, '').trim();
            const filename = `${safePurpose}(${receiptMode ? '領據動支及黏存單' : '動支及黏存單'}_${type})_${dateStr}.xlsx`;
            ExcelGenerator.downloadFile(data, filename);

            hideLoading();
            showToast('Excel 檔案已產生並開始下載', 'success');
        } catch (err) {
            hideLoading();
            showToast('產生失敗：' + err.message, 'error');
            console.error(err);
        }
    }

    // ===== 工具函式 =====

    function parseNumber(text) {
        if (!text) return 0;
        const cleaned = text.replace(/,/g, '').trim();
        const num = parseFloat(cleaned);
        return isNaN(num) ? 0 : num;
    }

    function escapeHtml(text) {
        const div = document.createElement('div');
        div.textContent = text;
        return div.innerHTML;
    }

    function showLoading(text) {
        loadingText.textContent = text;
        loadingOverlay.style.display = 'flex';
    }

    function hideLoading() {
        loadingOverlay.style.display = 'none';
    }

    function showToast(message, type = 'info') {
        const container = document.getElementById('toastContainer');
        const toast = document.createElement('div');
        toast.className = `toast ${type}`;
        toast.textContent = message;
        container.appendChild(toast);

        setTimeout(() => {
            toast.classList.add('fade-out');
            setTimeout(() => toast.remove(), 300);
        }, 3000);
    }

    // ===== 模式偵測 =====

    async function initModeDetection() {
        const badge = document.getElementById('modeBadge');
        try {
            const mode = await ExcelGenerator.getMode();
            badge.style.display = 'inline-flex';
            if (mode === 'python') {
                badge.className = 'mode-badge mode-python';
                badge.innerHTML = `
                    <svg width="12" height="12" viewBox="0 0 24 24" fill="currentColor">
                        <circle cx="12" cy="12" r="10"/>
                    </svg>
                    本地模式｜格式完整保留`;
            } else {
                badge.className = 'mode-badge mode-static';
                badge.innerHTML = `
                    <svg width="12" height="12" viewBox="0 0 24 24" fill="currentColor">
                        <circle cx="12" cy="12" r="10"/>
                    </svg>
                    靜態模式｜格式完整保留`;
            }
        } catch {
            // 靜默失敗
        }
    }
});
