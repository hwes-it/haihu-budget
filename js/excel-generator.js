/**
 * Excel 動支及黏存單產生模組
 *
 * 雙模式運作：
 *  1. 本地模式（run.py）：呼叫 /api/generate，由 Python openpyxl 填寫
 *     → 完整保留原始格式（欄寬、列高、框線、合併儲存格）
 *  2. 靜態模式（GitHub Pages）：使用 JSZip 直接修補工作表 XML
 *     → 完整保留原始格式（不重新生成 XML，只替換特定儲存格值）
 *
 * 公式欄位（兩種模式皆不修改）：
 *   代收代辦: P4, H5-O5, F13, G15/G17/.../G29, G31, L31
 *   預算內:   O4, G5-N5, F13, G15/G19/.../G29, G31, K31
 *
 * 品項列（row 15,17,19,21,23,25,27,29）：
 *   A欄=名稱及規格, C欄=數量, E欄=單價
 *   代收代辦用途說明=J15, 預算內用途說明=I15
 *   代收代辦月=J13 日=L13, 預算內月=I13 日=K13
 */

const ExcelGenerator = (() => {

    const ITEM_ROWS = [15, 17, 19, 21, 23, 25, 27, 29];

    // sheet 檔案對應（由 workbook.xml 確認）
    const SHEET_FILES = {
        '代收代辦': 'xl/worksheets/sheet1.xml',
        '預算內':   'xl/worksheets/sheet2.xml'
    };

    // 各 sheet 的目標儲存格設定
    const SHEET_CELLS = {
        '預算內': {
            purposeCell: 'I15',
            monthCell:   'I13',
            dayCell:     'K13'
        },
        '代收代辦': {
            purposeCell: 'J15',
            monthCell:   'J13',
            dayCell:     'L13'
        }
    };

    // 黏存單（黏貼憑證用紙）用途說明格：以公式帶入動支區用途說明。
    // 範本原樣式無 wrapText，長字串不會自動換行，需改指向新增的換行樣式。
    //   代收代辦(sheet1) = P4，原樣式 s=147（fontId 6）
    //   預算內  (sheet2) = O4，原樣式 s=231（fontId 27）
    const VOUCHER_CELL = {
        '代收代辦': { cell: 'P4', from: 147 },
        '預算內':   { cell: 'O4', from: 231 }
    };

    // ===== 模式偵測 =====

    let _modeCache = null;

    async function isPythonMode() {
        if (_modeCache !== null) return _modeCache;
        try {
            const controller = new AbortController();
            const timer = setTimeout(() => controller.abort(), 3000);
            const resp = await fetch('/api/ping', {
                method: 'GET',
                signal: controller.signal
            });
            clearTimeout(timer);
            _modeCache = resp.ok;
            return _modeCache;
        } catch {
            _modeCache = false;
            return false;
        }
    }

    // ===== 本地 Python 模式 =====

    async function generateViaPython(params) {
        const resp = await fetch('/api/generate', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(params)
        });

        if (!resp.ok) {
            const msg = await resp.text().catch(() => '');
            throw new Error(`伺服器錯誤 ${resp.status}：${msg}`);
        }

        const buffer = await resp.arrayBuffer();
        return new Uint8Array(buffer);
    }

    // ===== 靜態 JSZip XML 修補模式 =====

    let _templateCache = null;

    async function loadTemplate() {
        if (_templateCache) return _templateCache;
        const response = await fetch('template/template.xlsx');
        if (!response.ok) throw new Error('無法載入範本檔案');
        _templateCache = await response.arrayBuffer();
        return _templateCache;
    }

    /** XML 特殊字元跳脫 */
    function escXml(str) {
        if (str === null || str === undefined) return '';
        return String(str)
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;');
    }

    /**
     * 設定 inlineStr 型儲存格的文字值。
     * 支援：
     *  (a) 原本就是 inlineStr → 替換文字
     *  (b) 原本是空的 numeric (t="n") → 改為 inlineStr
     */
    function patchStr(xml, cellRef, value) {
        // 用函式當替換內容：使用者文字中的「$」（如 NT$、$1,200）不會被當成 $1/$2 群組代號而破壞 XML
        const esc = escXml(value);
        // (a) 已是 inlineStr
        const rxInline = new RegExp(
            `(<c r="${cellRef}"[^>]*t="inlineStr"[^>]*><is><t[^>]*>)[^<]*(</t></is></c>)`
        );
        if (rxInline.test(xml)) {
            return xml.replace(rxInline, (m, a, b) => a + esc + b);
        }
        // (b) 空的 numeric 儲存格 <c r="..." s="..." t="n"></c>
        const rxEmptyN = new RegExp(
            `(<c r="${cellRef}")([^>]*)t="n"([^>]*>)(</c>)`
        );
        if (rxEmptyN.test(xml)) {
            return xml.replace(
                rxEmptyN,
                (m, a, b, c) => `${a}${b}t="inlineStr"${c}<is><t xml:space="preserve">` + esc + '</t></is></c>'
            );
        }
        // (c0) sharedStrings 儲存格 t="s"（海湖範本）→ 改 inlineStr
        const rxShared = new RegExp(
            `(<c r="${cellRef}")([^>]*)t="s"([^>]*>)<v>[^<]*</v>(</c>)`
        );
        if (rxShared.test(xml)) {
            return xml.replace(rxShared, (m, a, b, c) => `${a}${b}t="inlineStr"${c}<is><t xml:space="preserve">` + esc + '</t></is></c>');
        }
        // (c) numeric 有值的儲存格 <c ...><v>...</v></c>
        const rxNumV = new RegExp(
            `(<c r="${cellRef}")([^>]*)t="n"([^>]*>)<v>[^<]*</v>(</c>)`
        );
        return xml.replace(
            rxNumV,
            (m, a, b, c) => `${a}${b}t="inlineStr"${c}<is><t xml:space="preserve">` + esc + '</t></is></c>'
        );
    }

    /**
     * 清除 inlineStr 或 numeric 儲存格的值（保留樣式與型別）。
     */
    function clearStr(xml, cellRef) {
        // inlineStr → 清空文字
        const rxInline = new RegExp(
            `(<c r="${cellRef}"[^>]*t="inlineStr"[^>]*><is><t[^>]*>)[^<]*(</t></is></c>)`
        );
        if (rxInline.test(xml)) {
            return xml.replace(rxInline, '$1$2');
        }
        // numeric 有 <v> → 移除 <v>
        return xml.replace(
            new RegExp(`(<c r="${cellRef}"[^>]*>)<v>[^<]*</v>(</c>)`),
            '$1$2'
        );
    }

    /**
     * 設定數值型儲存格的值。
     * 支援：有 <v> 的儲存格（替換）與空儲存格（插入）。
     */
    function patchNum(xml, cellRef, value) {
        // 有 <v> → 替換
        const rxHas = new RegExp(`(<c r="${cellRef}"[^>]*>)<v>[^<]*</v>(</c>)`);
        if (rxHas.test(xml)) {
            return xml.replace(rxHas, `$1<v>${value}</v>$2`);
        }
        // 空儲存格 → 插入 <v>
        return xml.replace(
            new RegExp(`(<c r="${cellRef}"[^>]*>)(</c>)`),
            `$1<v>${value}</v>$2`
        );
    }

    /** 清除數值型儲存格的值 */
    function clearNum(xml, cellRef) {
        return xml.replace(
            new RegExp(`(<c r="${cellRef}"[^>]*>)<v>[^<]*</v>(</c>)`),
            '$1$2'
        );
    }

    /**
     * 設定工作表的選取狀態（tabSelected）。
     * 解除「工作表群組」的關鍵：確保只有作用中工作表被選取，
     * 否則 active 與 selected 不一致時 Excel 會把多張表湊成群組，
     * 一按列印就全部一起印出。
     */
    function setTabSelected(xml, selected) {
        const val = selected ? '1' : '0';
        if (/<sheetView\b[^>]*\btabSelected="[01]"/.test(xml)) {
            return xml.replace(
                /(<sheetView\b[^>]*\b)tabSelected="[01]"/,
                `$1tabSelected="${val}"`
            );
        }
        // 範本若無 tabSelected 屬性 → 補上
        return xml.replace(/(<sheetView\b)/, `$1 tabSelected="${val}"`);
    }

    /**
     * 讓黏存單用途說明格自動換行：
     *  (1) 把該格樣式指向新增的「同屬性 + wrapText」樣式
     *  (2) 移除 row 4 固定列高，讓內容依換行自動撐高
     */
    function applyVoucherWrap(sheetXml, sheetName, wrapStyleIdx) {
        const v = VOUCHER_CELL[sheetName];
        if (!v) return sheetXml;
        sheetXml = sheetXml.replace(
            new RegExp(`(<c r="${v.cell}") s="${v.from}"`),
            `$1 s="${wrapStyleIdx}"`
        );
        sheetXml = sheetXml.replace(/(<row r="4"[^>]*)\bcustomHeight="1"\b/, '$1');
        return sheetXml;
    }

    async function generateViaJSZip(params) {
        // 海湖格式：單一工作表「請示單」，左動支請示、右黏貼憑證
        const templateData = await loadTemplate();
        const zip = await JSZip.loadAsync(templateData);
        let xml = await zip.file('xl/worksheets/sheet1.xml').async('string');
        const ITEM_ROWS_H = [20,21,22,23,24,25,26,27];
        for (const row of ITEM_ROWS_H) {
            xml = clearStr(xml, `C${row}`);
            xml = clearNum(xml, `H${row}`);
            xml = clearNum(xml, `I${row}`);
        }
        const items = params.items.slice(0, 8);
        items.forEach((item, i) => {
            const row = ITEM_ROWS_H[i];
            if (item.name) xml = patchStr(xml, `C${row}`, item.name);
            if (item.quantity === '一式') xml = patchStr(xml, `H${row}`, '一式'); else if (item.quantity) xml = patchNum(xml, `H${row}`, Number(item.quantity));
            if (item.unitPrice) xml = patchNum(xml, `I${row}`, Number(item.unitPrice));
        });
        if (params.unit) xml = patchStr(xml, 'A3', '單位別：' + params.unit.trim());
        if (params.year && params.month && params.day)
            xml = patchStr(xml, 'H3', `中華民國 ${params.year}年${params.month}月${params.day}日`);
        const CHECKS = { '國民小學教育':'F4', '一般建築及設備':'F5', '應付代收款':'F6', '保證金':'F7' };
        const LABELS = { F4:'國民小學教育(基金預算)', F5:'一般建築及設備(基金預算)', F6:'應付代收款(計畫申請、専款支用)', F7:'保證(固)金' };
        for (const [cell, label] of Object.entries(LABELS))
            xml = patchStr(xml, cell, (CHECKS[params.templateType] === cell ? '■' : '□') + label);
        if (params.year) xml = patchNum(xml, 'A8', Number(params.year));
        const subject = params.budgetSubCategory || params.budgetCategory;
        if (subject) xml = patchStr(xml, 'F8', subject);
        if (params.purpose) xml = patchStr(xml, 'D10', params.purpose);
        // 支付對象選擇
        const payee = params.receiptMode ? 'payer' : (params.payeeType || 'vendor');
        xml = patchStr(xml, 'C14', (payee === 'vendor' ? '■' : '□') + '付廠商');
        xml = patchStr(xml, 'C15', (payee === 'petty' ? '■' : '□') + '零用金支付');
        xml = patchStr(xml, 'C16', (payee === 'payer' ? '■' : '□') + '付代墊人：' + (payee === 'payer' ? (params.payerName || params.payeeName || '') : ''));
        xml = patchStr(xml, 'C17', ((payee === 'other' || payee === 'salaryAccount') ? '■' : '□') + '其他：' + (payee === 'other' ? (params.payeeName || '') : payee === 'salaryAccount' ? '入薪資帳戶' + (params.payeeName ? '：' + params.payeeName : '') : '______________'));
        if (params.receiptMode) {
            // 領據（鐘點費）版：數量欄改「數時」、付款方式勾付代墊人
            xml = patchStr(xml, 'H19', '數時');
            xml = patchStr(xml, 'C14', '□付廠商');
            xml = patchStr(xml, 'C16', '■付代墊人：' + (params.payerName || ''));
        }
        // 薪資清冊直接印在黏貼憑證處（不用再黏）
        if (params.salary) {
            const s = params.salary;
            const n = v => Number(String(v || '').replace(/,/g, '')) || 0;
            const gross = n(s.salGross);
            const self = n(s.salSelfHealth) + n(s.salSelfLabor) + n(s.salSelfPension);
            const org = n(s.salOrgHealth) + n(s.salOrgLabor) + n(s.salOrgPension);
            xml = patchStr(xml, 'T19', `${(s.salTitle || '桃園市海湖國小約僱人員薪資印領清冊').replace('桃園市海湖國小', `桃園市海湖國小 ${params.year}年${params.month}月份`)}`);
            xml = patchStr(xml, 'T22', s.salName || '');
            xml = patchStr(xml, 'U22', s.salPeriod || '');
            xml = patchStr(xml, 'V22', s.salPoint || '');
            const cells = { W22: gross, X22: gross - self, Y22: n(s.salSelfHealth), Z22: n(s.salSelfLabor), AA22: n(s.salSelfPension), AB22: self, AC22: n(s.salOrgHealth), AD22: n(s.salOrgLabor), AE22: n(s.salOrgPension), AF22: org };
            for (const [cell, v] of Object.entries(cells)) xml = patchNum(xml, cell, v);
        }
        zip.file('xl/worksheets/sheet1.xml', xml);
        // 支出科目分攤表（sheet2）：有填分攤列才寫入，否則保持空白範本
        const splitRows = (params.splitRows || []).filter(r => r && (r.plan || r.subject || r.amount));
        if (splitRows.length && zip.file('xl/worksheets/sheet2.xml')) {
            let sxml = await zip.file('xl/worksheets/sheet2.xml').async('string');
            const total = splitRows.reduce((s, r) => s + (Number(r.amount) || 0), 0);
            for (const r0 of [1, 22]) {
                sxml = patchStr(sxml, `A${r0 + 2}`, `${params.year} 年 ${params.month} 月 ${params.day} 日`);
                sxml = patchStr(sxml, `A${r0 + 3}`, `所屬年度月份：${params.year} 年度　${params.month} 月份`);
                sxml = patchStr(sxml, `F${r0 + 3}`, `總金額：${total.toLocaleString()}元`);
                splitRows.slice(0, 8).forEach((r, i) => {
                    const row = r0 + 5 + i;
                    sxml = patchStr(sxml, `A${row}`, r.code || '');
                    sxml = patchStr(sxml, `B${row}`, r.plan || '');
                    sxml = patchStr(sxml, `D${row}`, r.subject || '');
                    sxml = patchNum(sxml, `F${row}`, Number(r.amount) || 0);
                    sxml = patchStr(sxml, `G${row}`, r.desc || '');
                    sxml = patchStr(sxml, `H${row}`, r.note || '');
                });
                for (let i = splitRows.length; i < 8; i++) sxml = clearNum(sxml, `F${r0 + 5 + i}`);
                sxml = patchNum(sxml, `F${r0 + 13}`, total);
            }
            zip.file('xl/worksheets/sheet2.xml', sxml);
        }
        // 薪資印領清冊（sheet3）
        if (params.salary && zip.file('xl/worksheets/sheet3.xml')) {
            let sxml = await zip.file('xl/worksheets/sheet3.xml').async('string');
            const s = params.salary;
            const n = v => Number(String(v || '').replace(/,/g, '')) || 0;
            const gross = n(s.salGross);
            const self = n(s.salSelfHealth) + n(s.salSelfLabor) + n(s.salSelfPension);
            const org = n(s.salOrgHealth) + n(s.salOrgLabor) + n(s.salOrgPension);
            sxml = patchStr(sxml, 'A1', `${(s.salTitle || '桃園市海湖國小約僱人員薪資印領清冊').replace('桃園市海湖國小', `桃園市海湖國小 ${params.year}年${params.month}月份`)}`);
            sxml = patchStr(sxml, 'A3', s.salName || '');
            sxml = patchStr(sxml, 'B3', s.salPeriod || '');
            sxml = patchStr(sxml, 'C3', s.salPoint || '');
            const vals = { D3: gross, E3: gross - self, F3: n(s.salSelfHealth), G3: n(s.salSelfLabor), H3: n(s.salSelfPension), I3: self, J3: n(s.salOrgHealth), K3: n(s.salOrgLabor), L3: n(s.salOrgPension), M3: org };
            for (const [cell, v] of Object.entries(vals)) sxml = patchNum(sxml, cell, v);
            sxml = patchStr(sxml, 'A7', `動支總額：${(gross + org).toLocaleString()} 元（應領薪資＋機關補助合計）`);
            zip.file('xl/worksheets/sheet3.xml', sxml);
        }
        return await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 6 } });
    }

    // ===== 主要入口 =====

    async function generate(params) {
        const pythonAvailable = await isPythonMode();
        if (pythonAvailable) {
            return await generateViaPython(params);
        } else {
            return await generateViaJSZip(params);
        }
    }

    function downloadFile(data, filename) {
        const blob = new Blob([data], {
            type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = filename;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        URL.revokeObjectURL(url);
    }

    async function getMode() {
        return (await isPythonMode()) ? 'python' : 'static';
    }

    return { generate, downloadFile, getMode };
})();
