/**
 * ExcelClone — Módulo de Inteligência Artificial Frontend (100% Gratuito via IA Local)
 * 1. Prompt-to-Formula: Assistente de Fórmulas Inteligentes
 * 2. Prompt-to-Sheet: Gerador de Planilhas Completas
 * 3. Data Analyst Copilot: Insights, Auditoria e Recomendação de Gráficos
 */

const ExcelAi = {
    isProcessing: false,

    getCore() {
        return window.OfficeLocalAICore;
    },

    getMode() {
        return this.getCore()?.getEngineMode() || 'local-fast';
    },

    getLangSafe() {
        return typeof currentLang !== 'undefined' ? currentLang : 'pt';
    },

    getAuthToken() {
        if (window.GoogleAuth && window.GoogleAuth.token) {
            return window.GoogleAuth.token;
        }
        if (window.GoogleAuth && window.GoogleAuth.currentUser && window.GoogleAuth.currentUser.token) {
            return window.GoogleAuth.currentUser.token;
        }
        const storedToken = localStorage.getItem('user_token');
        if (storedToken && !storedToken.startsWith('{')) {
            return storedToken;
        }
        try {
            const stored = localStorage.getItem('user_profile') || localStorage.getItem('excelclone_user_profile');
            if (stored) {
                const u = JSON.parse(stored);
                if (u.token) return u.token;
            }
        } catch (e) {}
        return '';
    },

    mountModalBar(modalId) {
        const c = this.getCore();
        if (!c) return;
        const modal = document.getElementById(modalId);
        const body = modal ? modal.querySelector('.p-6') : null;
        if (body) c.mountEngineBar(body, this.getLangSafe(), true, 'prepend');
    },

    // ──────────────────────────────────────────────────────────────────────────
    // 1. PROMPT-TO-FORMULA
    // ──────────────────────────────────────────────────────────────────────────
    openFormulaModal() {
        const cellId = selectedCell ? selectedCell.dataset.id : 'A1';
        const modal = document.getElementById('aiFormulaModal');
        if (!modal) return;

        this.mountModalBar('aiFormulaModal');
        document.getElementById('aiFormulaTargetCell').textContent = cellId;
        const input = document.getElementById('aiFormulaPromptInput');
        if (input) {
            input.value = '';
            setTimeout(() => input.focus(), 150);
        }

        const resultBox = document.getElementById('aiFormulaResultBox');
        if (resultBox) resultBox.classList.add('hidden');

        modal.classList.remove('hidden');
        modal.classList.add('flex');
    },

    closeFormulaModal() {
        const modal = document.getElementById('aiFormulaModal');
        if (modal) {
            modal.classList.add('hidden');
            modal.classList.remove('flex');
        }
    },

    async runGenerateFormula() {
        const promptInput = document.getElementById('aiFormulaPromptInput');
        const promptText = promptInput ? promptInput.value.trim() : '';
        const lang = this.getLangSafe();
        if (!promptText) {
            alert(lang === 'en' ? 'Please describe the formula you want.' : 'Descreva o que deseja calcular.');
            return;
        }

        const cellId = selectedCell ? selectedCell.dataset.id : 'A1';
        const sheet = sheets[currentSheet];
        const headers = [];
        for (let c = 0; c < 10; c++) {
            const cId = `${getColName(c)}1`;
            const val = sheet.data[cId]?.value || sheet.data[cId]?.display;
            if (val) headers.push(`${getColName(c)}: ${val}`);
        }

        this.setLoader('aiFormulaLoader', true);
        const resultBox = document.getElementById('aiFormulaResultBox');
        if (resultBox) resultBox.classList.add('hidden');

        const mode = this.getMode();
        let res = null;
        let usedFallback = false;

        try {
            if (mode === 'cloud') {
                try {
                    const token = this.getAuthToken();
                    const reqHeaders = { 'Content-Type': 'application/json' };
                    if (token) reqHeaders['Authorization'] = 'Bearer ' + token;
                    const resp = await fetch('api/ai.php', {
                        method: 'POST',
                        headers: reqHeaders,
                        body: JSON.stringify({
                            action: 'formula',
                            prompt: promptText,
                            targetCell: cellId,
                            context: { activeHeaders: headers },
                            lang
                        })
                    });
                    const apiRes = await this.getCore().parseApiJsonSafe(resp);
                    if (!apiRes.success || !apiRes.formula) {
                        throw new Error(apiRes.error || 'Erro ao gerar fórmula na nuvem');
                    }
                    res = apiRes;
                } catch (_) {
                    usedFallback = true;
                    res = window.ExcelLocalAI.generateFormula(promptText, cellId, headers, lang);
                }
            } else {
                res = window.ExcelLocalAI.generateFormula(promptText, cellId, headers, lang);
            }

            document.getElementById('aiFormulaOutput').textContent = res.formula;
            document.getElementById('aiFormulaExplanation').textContent =
                (usedFallback ? '⚡ (IA Local Gratuita) ' : '') + (res.explanation || '');
            if (resultBox) resultBox.classList.remove('hidden');
        } catch (err) {
            alert('Erro: ' + err.message);
        } finally {
            this.setLoader('aiFormulaLoader', false);
        }
    },

    applyFormulaToCell() {
        const formulaEl = document.getElementById('aiFormulaOutput');
        const formula = formulaEl ? formulaEl.textContent.trim() : '';
        if (!formula) return;

        if (selectedCell) {
            selectedCell.textContent = formula;
            saveCell(selectedCell);
            const formulaBar = document.getElementById('formulaBar');
            if (formulaBar) formulaBar.value = formula;
        }

        this.closeFormulaModal();
        updateStatus(this.getLangSafe() === 'en' ? `✓ Formula ${formula} applied!` : `✓ Fórmula ${formula} inserida com sucesso!`);
    },

    setFormulaChip(text) {
        const input = document.getElementById('aiFormulaPromptInput');
        if (input) {
            input.value = text;
            input.focus();
        }
    },

    // ──────────────────────────────────────────────────────────────────────────
    // 2. PROMPT-TO-SHEET (GERADOR DE PLANILHAS COMPLETAS)
    // ──────────────────────────────────────────────────────────────────────────
    openGenerateSheetModal() {
        const modal = document.getElementById('aiSheetModal');
        if (!modal) return;

        this.mountModalBar('aiSheetModal');
        const input = document.getElementById('aiSheetPromptInput');
        if (input) {
            input.value = '';
            setTimeout(() => input.focus(), 150);
        }

        modal.classList.remove('hidden');
        modal.classList.add('flex');
    },

    closeGenerateSheetModal() {
        const modal = document.getElementById('aiSheetModal');
        if (modal) {
            modal.classList.add('hidden');
            modal.classList.remove('flex');
        }
    },

    setSheetChip(text) {
        const input = document.getElementById('aiSheetPromptInput');
        if (input) {
            input.value = text;
            input.focus();
        }
    },

    async runGenerateSheet() {
        const promptInput = document.getElementById('aiSheetPromptInput');
        const promptText = promptInput ? promptInput.value.trim() : '';
        const lang = this.getLangSafe();
        if (!promptText) {
            alert(lang === 'en' ? 'Please describe the spreadsheet you want.' : 'Descreva a planilha que deseja criar.');
            return;
        }

        const targetMode = document.getElementById('aiSheetTargetMode')?.value || 'new';
        const mode = this.getMode();
        this.setLoader('aiSheetLoader', true);

        let sheetObj = null;
        try {
            if (mode === 'cloud') {
                try {
                    const token = this.getAuthToken();
                    const headers = { 'Content-Type': 'application/json' };
                    if (token) headers['Authorization'] = 'Bearer ' + token;
                    const resp = await fetch('api/ai.php', {
                        method: 'POST',
                        headers,
                        body: JSON.stringify({ action: 'generate_sheet', prompt: promptText, numRows: 8, lang })
                    });
                    const res = await this.getCore().parseApiJsonSafe(resp);
                    if (!res.success || !res.sheet) throw new Error(res.error || 'Erro ao gerar planilha na nuvem.');
                    sheetObj = res.sheet;
                } catch (_) {
                    sheetObj = window.ExcelLocalAI.generateSheet(promptText, 8, lang);
                }
            } else {
                sheetObj = window.ExcelLocalAI.generateSheet(promptText, 8, lang);
            }

            this.applyGeneratedSheet(sheetObj, targetMode);
            this.closeGenerateSheetModal();
        } catch (err) {
            alert('Erro: ' + err.message);
        } finally {
            this.setLoader('aiSheetLoader', false);
        }
    },

    applyGeneratedSheet(sheetData, mode = 'new') {
        let sheetIndex = currentSheet;

        if (mode === 'new') {
            addSheet();
            sheetIndex = sheets.length - 1;
            switchSheet(sheetIndex);
        }

        const sheet = sheets[sheetIndex];
        if (sheetData.sheetName) {
            sheet.name = (typeof getUniqueSheetName === 'function')
                ? getUniqueSheetName(sheetData.sheetName, sheetIndex)
                : sheetData.sheetName.substring(0, 25);
            renderSheetTabs();
        }

        saveUndo();

        const headerColor = sheetData.headerColor || '#107c41';
        const columns = sheetData.columns || [];
        const rows = sheetData.data || [];
        const totals = sheetData.totals || [];

        columns.forEach((colObj, cIdx) => {
            const colLetter = colObj.col || colObj.colLetter || getColName(cIdx);
            const cellId = `${colLetter}1`;
            const cNumber = getColIndex(colLetter);

            sheet.data[cellId] = {
                value: colObj.header,
                display: colObj.header
            };
            sheet.formats[cellId] = {
                bold: true,
                color: '#ffffff',
                backgroundColor: headerColor,
                textAlign: (colObj.type === 'currency' || colObj.type === 'number' || colObj.format === 'currency' || colObj.format === 'number') ? 'right' : 'left'
            };

            if (colObj.width) {
                sheet.colWidths[cNumber] = Math.max(80, Math.min(260, colObj.width));
            }
        });

        rows.forEach((rowArr, rIdx) => {
            const rowNumber = rIdx + 2;
            rowArr.forEach((val, cIdx) => {
                if (cIdx >= columns.length) return;
                const colObj = columns[cIdx];
                const colLetter = colObj?.col || colObj?.colLetter || getColName(cIdx);
                const cellId = `${colLetter}${rowNumber}`;
                const colType = colObj?.type || colObj?.format || 'text';

                let numFormat = null;
                if (colType === 'currency') numFormat = 'currency';
                else if (colType === 'percent') numFormat = 'percent';
                else if (colType === 'number') numFormat = 'number';

                const strVal = String(val);
                if (strVal.startsWith('=')) {
                    const result = evaluateFormula(strVal, cellId);
                    sheet.data[cellId] = {
                        formula: strVal,
                        value: result,
                        display: formatValue(result, numFormat)
                    };
                } else {
                    const cleanNum = (typeof parseNumericValue === 'function') ? parseNumericValue(val) : NaN;
                    const finalVal = (!isNaN(cleanNum) && (colType === 'currency' || colType === 'number' || colType === 'percent'))
                        ? cleanNum
                        : val;
                    sheet.data[cellId] = {
                        value: finalVal,
                        display: numFormat ? formatValue(finalVal, numFormat) : String(val)
                    };
                }

                sheet.formats[cellId] = {
                    numberFormat: numFormat,
                    textAlign: colType === 'currency' || colType === 'number' || colType === 'percent' ? 'right' : 'left',
                    backgroundColor: rIdx % 2 === 1 ? 'rgba(0,0,0,0.03)' : ''
                };
            });
        });

        if (totals.length > 0) {
            const totalRowNum = rows.length + 2;
            totals.forEach((totVal, cIdx) => {
                if (cIdx >= columns.length) return;
                const colObj = columns[cIdx];
                const colLetter = colObj?.col || colObj?.colLetter || getColName(cIdx);
                const cellId = `${colLetter}${totalRowNum}`;
                const colType = colObj?.type || colObj?.format || 'text';

                const strTot = String(totVal);
                let numFormat = colType === 'currency' ? 'currency' : (colType === 'percent' ? 'percent' : (colType === 'number' ? 'number' : null));
                if (strTot.startsWith('=')) {
                    const result = evaluateFormula(strTot, cellId);
                    sheet.data[cellId] = {
                        formula: strTot,
                        value: result,
                        display: formatValue(result, numFormat)
                    };
                } else if (strTot !== '-' && strTot !== '') {
                    const cleanNum = (typeof parseNumericValue === 'function') ? parseNumericValue(totVal) : NaN;
                    const finalVal = (!isNaN(cleanNum) && (colType === 'currency' || colType === 'number' || colType === 'percent'))
                        ? cleanNum
                        : totVal;
                    sheet.data[cellId] = {
                        value: finalVal,
                        display: numFormat ? formatValue(finalVal, numFormat) : String(totVal)
                    };
                }

                sheet.formats[cellId] = {
                    bold: true,
                    border: true,
                    numberFormat: numFormat,
                    textAlign: colType === 'currency' || colType === 'number' || colType === 'percent' ? 'right' : 'left',
                    backgroundColor: 'rgba(16, 124, 65, 0.12)'
                };
            });
        }

        if (typeof updateDependentCells === 'function') {
            updateDependentCells();
        }

        createHeaders();
        createCells();
        saveToLocalStorage();

        updateStatus(this.getLangSafe() === 'en'
            ? `🚀 Spreadsheet "${sheet.name}" generated with Free Local AI!`
            : `🚀 Planilha "${sheet.name}" criada grátis com IA Local!`
        );
    },

    // ──────────────────────────────────────────────────────────────────────────
    // 3. DATA ANALYST COPILOT (ANÁLISE & INSIGHTS)
    // ──────────────────────────────────────────────────────────────────────────
    openAnalyzeModal() {
        const modal = document.getElementById('aiAnalyzeModal');
        if (!modal) return;

        this.mountModalBar('aiAnalyzeModal');
        const sheet = sheets[currentSheet];
        let filledCount = 0;
        for (let r = 0; r < 50; r++) {
            for (let c = 0; c < 26; c++) {
                const id = `${getColName(c)}${r + 1}`;
                if (sheet.data[id]?.value !== undefined && sheet.data[id]?.value !== '' && sheet.data[id]?.value !== null) {
                    filledCount++;
                }
            }
        }

        const countEl = document.getElementById('aiAnalyzeDataCount');
        if (countEl) {
            countEl.textContent = this.getLangSafe() === 'en'
                ? `Detected ~${filledCount} filled cells in active sheet "${sheet.name}".`
                : `Detectadas ~${filledCount} células preenchidas na aba ativa "${sheet.name}".`;
        }

        const resultBox = document.getElementById('aiAnalyzeResultBox');
        if (resultBox) resultBox.classList.add('hidden');

        modal.classList.remove('hidden');
        modal.classList.add('flex');
    },

    closeAnalyzeModal() {
        const modal = document.getElementById('aiAnalyzeModal');
        if (modal) {
            modal.classList.add('hidden');
            modal.classList.remove('flex');
        }
    },

    async runDataAnalysis() {
        const lang = this.getLangSafe();
        const sheet = sheets[currentSheet];

        let maxCol = -1;
        let maxRow = -1;
        for (let r = 0; r < 60; r++) {
            for (let c = 0; c < 26; c++) {
                const id = `${getColName(c)}${r + 1}`;
                const d = sheet.data[id];
                if (d && d.value !== undefined && d.value !== '' && d.value !== null) {
                    if (c > maxCol) maxCol = c;
                    if (r > maxRow) maxRow = r;
                }
            }
        }

        if (maxCol === -1 || maxRow < 1) {
            alert(lang === 'en'
                ? 'Please add some rows of data to the sheet before analyzing.'
                : 'Adicione algumas linhas de dados na planilha antes de analisar.'
            );
            return;
        }

        const tableData = [];
        for (let r = 0; r <= maxRow; r++) {
            const rowArr = [];
            let hasAny = false;
            for (let c = 0; c <= maxCol; c++) {
                const id = `${getColName(c)}${r + 1}`;
                const cellObj = sheet.data[id];
                let val = '';
                if (cellObj) {
                    if (typeof cellObj.value === 'number') val = cellObj.value;
                    else if (cellObj.value !== undefined && cellObj.value !== null && cellObj.value !== '') val = cellObj.value;
                    else if (cellObj.display) val = cellObj.display;
                }
                if (val !== '') hasAny = true;
                rowArr.push(val);
            }
            if (hasAny) tableData.push(rowArr);
        }

        if (tableData.length < 2) {
            alert(lang === 'en'
                ? 'Please add some rows of data to the sheet before analyzing.'
                : 'Adicione algumas linhas de dados na planilha antes de analisar.'
            );
            return;
        }

        this.setLoader('aiAnalyzeLoader', true);
        const resultBox = document.getElementById('aiAnalyzeResultBox');
        if (resultBox) resultBox.classList.add('hidden');

        const mode = this.getMode();
        let analysis = null;

        try {
            if (mode === 'cloud') {
                try {
                    const token = this.getAuthToken();
                    const headers = { 'Content-Type': 'application/json' };
                    if (token) headers['Authorization'] = 'Bearer ' + token;
                    const resp = await fetch('api/ai.php', {
                        method: 'POST',
                        headers,
                        body: JSON.stringify({ action: 'analyze', tableData, lang })
                    });
                    const res = await this.getCore().parseApiJsonSafe(resp);
                    if (!res.success || !res.analysis) throw new Error(res.error || 'Erro ao analisar na nuvem');
                    analysis = res.analysis;
                } catch (_) {
                    analysis = window.ExcelLocalAI.analyzeData(tableData, lang);
                }
            } else {
                analysis = window.ExcelLocalAI.analyzeData(tableData, lang);
            }

            this.renderAnalysisResults(analysis);
            if (resultBox) resultBox.classList.remove('hidden');
        } catch (err) {
            alert('Erro: ' + err.message);
        } finally {
            this.setLoader('aiAnalyzeLoader', false);
        }
    },

    renderAnalysisResults(an) {
        const esc = this.getCore()?.escapeHtml || (s => String(s ?? ''));
        this.lastAnalysis = an;
        document.getElementById('aiAnalyzeSummary').textContent = an.summary || '';

        const insightsList = document.getElementById('aiAnalyzeInsightsList');
        if (insightsList) {
            insightsList.innerHTML = (an.keyInsights || []).map(item => `
                <li class="flex items-start gap-2">
                    <span class="text-emerald-500 font-bold">✓</span>
                    <span>${esc(item)}</span>
                </li>
            `).join('');
        }

        const anomaliesBox = document.getElementById('aiAnalyzeAnomaliesBox');
        const anomaliesList = document.getElementById('aiAnalyzeAnomaliesList');
        if (an.anomalies && an.anomalies.length > 0) {
            if (anomaliesList) {
                anomaliesList.innerHTML = an.anomalies.map(item => `
                    <li class="flex items-start gap-2 text-amber-700 dark:text-amber-300">
                        <span>⚠️</span>
                        <span>${esc(item)}</span>
                    </li>
                `).join('');
            }
            if (anomaliesBox) anomaliesBox.classList.remove('hidden');
        } else {
            if (anomaliesBox) anomaliesBox.classList.add('hidden');
        }

        const chartBox = document.getElementById('aiAnalyzeChartRecBox');
        if (an.chartRecommendation && chartBox) {
            document.getElementById('aiAnalyzeChartTitle').textContent = an.chartRecommendation.title || 'Gráfico Sugerido';
            document.getElementById('aiAnalyzeChartReason').textContent = an.chartRecommendation.reason || '';
            chartBox.classList.remove('hidden');
        }
    },

    openRecommendedChart() {
        this.closeAnalyzeModal();
        const rec = this.lastAnalysis?.chartRecommendation;
        const type = rec?.type || 'bar';
        const title = rec?.title || (this.getLangSafe() === 'en' ? 'Data Analysis Chart' : 'Gráfico de Análise');
        let range = rec?.range;
        if (!range || !range.includes(':')) {
            range = typeof detectDataRange === 'function' ? detectDataRange() : 'A1:B10';
        }
        if (typeof showChartModal === 'function') {
            showChartModal(range, type, title);
        }
    },

    setLoader(loaderId, isLoading) {
        const el = document.getElementById(loaderId);
        if (!el) return;
        if (isLoading) {
            el.classList.remove('hidden');
            el.classList.add('flex');
        } else {
            el.classList.add('hidden');
            el.classList.remove('flex');
        }
    }
};

window.ExcelAi = ExcelAi;
