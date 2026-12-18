/**
 * ExcelClone - Motor de IA Local 100% Gratuito
 * - Prompt-to-Formula + Correcao de Formulas com base nos cabecalhos reais
 * - Prompt-to-Sheet (Fluxo de Caixa, Estoque, Orcamento, Vendas, Marketing, Despesas, RH)
 * - Data Analyst Copilot (Estatisticas reais, anomalias, desvios e graficos)
 */
(function (root, factory) {
  const api = factory(root);
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  if (root) root.ExcelLocalAI = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function (root) {
  function core() {
    if (root && root.OfficeLocalAICore) return root.OfficeLocalAICore;
    if (typeof require === 'function') return require('../../js/office-local-ai-core.js');
    throw new Error('OfficeLocalAICore não carregado.');
  }

  function parseHeaders(activeHeaders = []) {
    return (activeHeaders || []).map((h, idx) => {
      const m = String(h || '').match(/^([A-Z]+)\s*:\s*(.+)$/i);
      const col = m ? m[1].toUpperCase() : String.fromCharCode(65 + idx);
      const name = m ? m[2].trim() : String(h || '').trim();
      return { col, name, norm: core().normalizeText(name) };
    });
  }

  function findColumn(headers, regex, fallbackCol) {
    const found = headers.find(h => regex.test(h.norm));
    return found ? found.col : fallbackCol;
  }

  function fixFormula(formulaText, lang = 'pt') {
    const isEn = lang === 'en';
    let fixed = String(formulaText || '').trim();
    if (!fixed) fixed = '=SOMA(A2:A10)';
    if (!fixed.startsWith('=')) fixed = '=' + fixed;

    // Balancear parenteses faltantes
    const opens = (fixed.match(/\(/g) || []).length;
    const closes = (fixed.match(/\)/g) || []).length;
    if (opens > closes) {
      fixed += ')'.repeat(opens - closes);
    }
    // Se tiver divisao sem protecao SEERRO/IFERROR, envolver
    if (/\/[A-Z]+\d+/i.test(fixed) && !/(SEERRO|IFERROR)/i.test(fixed)) {
      fixed = isEn ? `=IFERROR(${fixed.slice(1)}, 0)` : `=SEERRO(${fixed.slice(1)}; 0)`;
    }
    fixed = fixed.replace(/,\s*(?=[A-Z0-9"'])/g, ';');
    return {
      formula: fixed,
      explanation: isEn
        ? 'Adjusted syntax, parentheses balance, argument separator, and division-by-zero protection.'
        : 'Sintaxe corrigida: parênteses balanceados, separadores ajustados e proteção contra divisão por zero.'
    };
  }

  function generateFormula(promptText, targetCell = 'A1', activeHeaders = [], lang = 'pt') {
    const c = core();
    const resolvedLang = c.detectLanguage(promptText, lang);
    const isEn = resolvedLang === 'en';
    const norm = c.normalizeText(promptText);

    if (norm.trim().startsWith('=') || /(corrig|consert|fix|erro|#div|#valor|#ref)/.test(norm)) {
      const eqMatch = String(promptText).match(/=\S+/);
      return fixFormula(eqMatch ? eqMatch[0] : promptText, resolvedLang);
    }

    const headers = parseHeaders(activeHeaders);
    const valCol = findColumn(headers, /(valor|total|preco|receita|venda|custo|amount|price|revenue|sales|cost|budget)/, 'C');
    const statusCol = findColumn(headers, /(status|situacao|estado|pago|aprovado|categoria|type|category)/, 'B');
    const keyCol = headers[0]?.col || 'A';

    // 1. SOMASES / SUMIFS / SOMASE
    if (/(soma.*se|somases|sumif|sumifs|quando.*for|apenas se|se a coluna.*for)/.test(norm)) {
      const quoted = String(promptText).match(/['"]([^'"]+)['"]/);
      const crit = quoted ? quoted[1] : (/\bpago\b/.test(norm) ? 'Pago' : /\baprovado\b/.test(norm) ? 'Aprovado' : 'Pago');
      const condRange = `${statusCol}2:${statusCol}100`;
      const sumRange = `${valCol}2:${valCol}100`;
      return {
        formula: isEn
          ? `=SUMIFS(${sumRange}; ${condRange}; "${crit}")`
          : `=SOMASES(${sumRange}; ${condRange}; "${crit}")`,
        explanation: isEn
          ? `Sums column ${valCol} rows 2–100 where column ${statusCol} equals "${crit}".`
          : `Soma os valores da coluna ${valCol} (linhas 2 a 100) apenas quando a coluna ${statusCol} for igual a "${crit}".`
      };
    }

    // 2. MEDIA condicional (AVERAGEIF / MEDIASE)
    if (/(media.*se|averageif|maior que zero|positivo|conditional avg)/.test(norm)) {
      const range = `${valCol}2:${valCol}100`;
      return {
        formula: isEn ? `=AVERAGEIF(${range}; ">0")` : `=MEDIASE(${range}; ">0")`,
        explanation: isEn
          ? `Calculates the average of ${range} considering only values greater than zero.`
          : `Calcula a média de ${range} ignorando valores zerados ou negativos.`
      };
    }

    // 3. PROCV / VLOOKUP
    if (/(procv|procx|vlookup|xlookup|procurar|buscar.*tabela|codigo)/.test(norm)) {
      const lookupRef = `${keyCol}2`;
      return {
        formula: isEn
          ? `=IFERROR(VLOOKUP(${lookupRef}; Tabela!A2:D100; 2; FALSE); "")`
          : `=SEERRO(PROCV(${lookupRef}; A2:D100; 2; FALSO); "")`,
        explanation: isEn
          ? `Looks up ${lookupRef} cleanly in the price/reference range with IFERROR fallback.`
          : `Busca o código de ${lookupRef} na tabela de referência e retorna a 2ª coluna com proteção SEERRO.`
      };
    }

    // 4. Condicional SE / IF (percentuais / desconto)
    if (/(\bse\b|\bif\b|desconto|discount|maior que|acima de|meta)/.test(norm)) {
      const numMatches = norm.match(/\d+(?:[.,]\d+)?/g) || [];
      const ref = `${valCol}2`;
      if (numMatches.length >= 2) {
        const limit = numMatches[0].replace(',', '.');
        const p1 = parseFloat(numMatches[1].replace(',', '.')) / 100;
        const p2 = numMatches[2] ? parseFloat(numMatches[2].replace(',', '.')) / 100 : Math.max(0.01, p1 / 2);
        return {
          formula: isEn
            ? `=IF(${ref}>${limit}; ${ref}*${p1}; ${ref}*${p2})`
            : `=SE(${ref}>${limit}; ${ref}*${p1}; ${ref}*${p2})`,
          explanation: isEn
            ? `Applies ${(p1 * 100).toFixed(0)}% if ${ref} > ${limit}, otherwise ${(p2 * 100).toFixed(0)}%.`
            : `Aplica ${(p1 * 100).toFixed(0)}% quando ${ref} ultrapassar ${limit}; caso contrário aplica ${(p2 * 100).toFixed(0)}%.`
        };
      }
      return {
        formula: isEn ? `=IF(${ref}>0; "OK"; "Check")` : `=SE(${ref}>0; "OK"; "Pendente")`,
        explanation: isEn
          ? `Evaluates condition on ${ref} and returns status label.`
          : `Avalia a condição em ${ref} e retorna o rótulo correspondente.`
      };
    }

    // 5. CONT.SE / COUNTIF
    if (/(contar|quantos|countif|cont\.se)/.test(norm)) {
      return {
        formula: isEn ? `=COUNTIF(${statusCol}2:${statusCol}100; "<>")` : `=CONT.SE(${statusCol}2:${statusCol}100; "<>")`,
        explanation: isEn
          ? `Counts non-empty entries in ${statusCol}2:${statusCol}100.`
          : `Conta quantas células preenchidas existem em ${statusCol}2:${statusCol}100.`
      };
    }

    // 6. Media simples
    if (/(media|average)/.test(norm)) {
      return {
        formula: isEn ? `=AVERAGE(${valCol}2:${valCol}100)` : `=MEDIA(${valCol}2:${valCol}100)`,
        explanation: isEn ? `Computes arithmetic mean of ${valCol}2:${valCol}100.` : `Calcula a média aritmética de ${valCol}2:${valCol}100.`
      };
    }

    // 7. Maximo / Minimo / Percentual / Margem
    if (/(maximo|maior valor|\bmax\b)/.test(norm)) {
      return {
        formula: isEn ? `=MAX(${valCol}2:${valCol}100)` : `=MAXIMO(${valCol}2:${valCol}100)`,
        explanation: isEn ? `Finds highest value in ${valCol}2:${valCol}100.` : `Retorna o maior valor de ${valCol}2:${valCol}100.`
      };
    }
    if (/(minimo|menor valor|\bmin\b)/.test(norm)) {
      return {
        formula: isEn ? `=MIN(${valCol}2:${valCol}100)` : `=MINIMO(${valCol}2:${valCol}100)`,
        explanation: isEn ? `Finds lowest value in ${valCol}2:${valCol}100.` : `Retorna o menor valor de ${valCol}2:${valCol}100.`
      };
    }

    return {
      formula: isEn ? `=SUM(${valCol}2:${valCol}100)` : `=SOMA(${valCol}2:${valCol}100)`,
      explanation: isEn
        ? `Sums values in ${valCol}2:${valCol}100 targeting ${targetCell}.`
        : `Soma total dos valores de ${valCol}2:${valCol}100 aplicada em ${targetCell}.`
    };
  }

  function generateSheet(promptText, numRows = 8, lang = 'pt') {
    const c = core();
    const resolvedLang = c.detectLanguage(promptText, lang);
    const isEn = resolvedLang === 'en';
    const norm = c.normalizeText(promptText);

    if (/(fluxo de caixa|cash flow|saas|entradas|custos|burn|runway)/.test(norm)) {
      return {
        sheetName: isEn ? 'Cash Flow' : 'Fluxo de Caixa',
        headerColor: '#107c41',
        columns: [
          { col: 'A', header: isEn ? 'Month' : 'Mês / Período', type: 'text', width: 130 },
          { col: 'B', header: isEn ? 'Inflows' : 'Entradas', type: 'currency', width: 120 },
          { col: 'C', header: isEn ? 'Fixed Costs' : 'Custos Fixos', type: 'currency', width: 120 },
          { col: 'D', header: isEn ? 'Variable Costs' : 'Custos Variáveis', type: 'currency', width: 130 },
          { col: 'E', header: isEn ? 'Net Balance' : 'Saldo Líquido', type: 'currency', width: 130 },
          { col: 'F', header: isEn ? 'Margin %' : 'Margem %', type: 'percent', width: 100 }
        ],
        data: [
          [isEn ? 'Jan/2026' : 'Jan/2026', 45000, 18000, 9500, '=B2-C2-D2', '=E2/B2'],
          [isEn ? 'Feb/2026' : 'Fev/2026', 48500, 18000, 10200, '=B3-C3-D3', '=E3/B3'],
          [isEn ? 'Mar/2026' : 'Mar/2026', 52000, 18500, 11000, '=B4-C4-D4', '=E4/B4'],
          [isEn ? 'Apr/2026' : 'Abr/2026', 56000, 19000, 11800, '=B5-C5-D5', '=E5/B5'],
          [isEn ? 'May/2026' : 'Mai/2026', 61000, 19000, 12400, '=B6-C6-D6', '=E6/B6'],
          [isEn ? 'Jun/2026' : 'Jun/2026', 67500, 19500, 13200, '=B7-C7-D7', '=E7/B7']
        ],
        totals: [isEn ? 'TOTAL' : 'TOTAL', '=SUM(B2:B7)', '=SUM(C2:C7)', '=SUM(D2:D7)', '=SUM(E2:E7)', '=E8/B8']
      };
    }

    if (/(estoque|inventory|sku|produto|qtd minima|stock)/.test(norm)) {
      return {
        sheetName: isEn ? 'Inventory Control' : 'Controle Estoque',
        headerColor: '#0f766e',
        columns: [
          { col: 'A', header: isEn ? 'SKU' : 'Código', type: 'text', width: 95 },
          { col: 'B', header: isEn ? 'Product Name' : 'Produto', type: 'text', width: 190 },
          { col: 'C', header: isEn ? 'Reorder Level' : 'Qtd Mínima', type: 'number', width: 100 },
          { col: 'D', header: isEn ? 'In-Stock' : 'Qtd Atual', type: 'number', width: 100 },
          { col: 'E', header: isEn ? 'Unit Cost' : 'Preço Custo', type: 'currency', width: 115 },
          { col: 'F', header: isEn ? 'Total Value' : 'Total Estoque', type: 'currency', width: 130 }
        ],
        data: [
          ['SKU-001', isEn ? 'Wireless Keyboard Pro' : 'Teclado Sem Fio Pro', 10, 24, 145.0, '=D2*E2'],
          ['SKU-002', isEn ? 'Ergonomic Mouse USB-C' : 'Mouse Ergonômico USB-C', 15, 12, 89.9, '=D3*E3'],
          ['SKU-003', isEn ? '27-inch IPS Monitor' : 'Monitor IPS 27 Pol', 5, 8, 1250.0, '=D4*E4'],
          ['SKU-004', isEn ? 'Thermal Printer 80mm' : 'Impressora Térmica 80mm', 4, 6, 620.0, '=D5*E5'],
          ['SKU-005', isEn ? 'Cat6 Patch Cord 3m' : 'Cabo Rede Cat6 3m', 30, 55, 22.5, '=D6*E6'],
          ['SKU-006', isEn ? 'USB-C Multiport Hub' : 'Hub USB-C 7 Portas', 8, 5, 175.0, '=D7*E7']
        ],
        totals: ['', isEn ? 'TOTAL VALUATION' : 'TOTAL EM ESTOQUE', '=SUM(C2:C7)', '=SUM(D2:D7)', '', '=SUM(F2:F7)']
      };
    }

    if (/(reforma|orcamento|fornecedor|metragem|obra|budget|marketing|roi)/.test(norm)) {
      const isMkt = /(marketing|roi|lead|channel)/.test(norm);
      if (isMkt) {
        return {
          sheetName: 'Marketing Budget',
          headerColor: '#1d4ed8',
          columns: [
            { col: 'A', header: isEn ? 'Channel' : 'Canal', type: 'text', width: 160 },
            { col: 'B', header: isEn ? 'Allocated Spend' : 'Investimento', type: 'currency', width: 120 },
            { col: 'C', header: isEn ? 'Leads' : 'Leads Gerados', type: 'number', width: 110 },
            { col: 'D', header: isEn ? 'CPL' : 'Custo / Lead', type: 'currency', width: 110 },
            { col: 'E', header: isEn ? 'Est. Revenue' : 'Receita Est.', type: 'currency', width: 125 },
            { col: 'F', header: 'ROI %', type: 'percent', width: 95 }
          ],
          data: [
            ['Google Search', 12000, 480, '=B2/C2', 42000, '=(E2-B2)/B2'],
            ['Meta Ads', 9500, 520, '=B3/C3', 31000, '=(E3-B3)/B3'],
            ['LinkedIn B2B', 8000, 140, '=B4/C4', 36000, '=(E4-B4)/B4'],
            ['SEO & Content', 4500, 290, '=B5/C5', 24000, '=(E5-B5)/B5'],
            ['Email Automation', 2000, 210, '=B6/C6', 18500, '=(E6-B6)/B6']
          ],
          totals: ['TOTAL', '=SUM(B2:B6)', '=SUM(C2:C6)', '=B7/C7', '=SUM(E2:E6)', '=(E7-B7)/B7']
        };
      }
      return {
        sheetName: isEn ? 'Renovation Budget' : 'Orçamento Reforma',
        headerColor: '#2563eb',
        columns: [
          { col: 'A', header: isEn ? 'Service Item' : 'Serviço', type: 'text', width: 185 },
          { col: 'B', header: isEn ? 'Supplier' : 'Fornecedor', type: 'text', width: 135 },
          { col: 'C', header: isEn ? 'Qty / Area' : 'Metragem / Qtd', type: 'number', width: 105 },
          { col: 'D', header: isEn ? 'Unit Price' : 'Valor Unitário', type: 'currency', width: 115 },
          { col: 'E', header: isEn ? 'Subtotal' : 'Subtotal', type: 'currency', width: 125 }
        ],
        data: [
          [isEn ? 'Demolition & Debris' : 'Demolição e Entulho', isEn ? 'Civil Crew A' : 'Empreiteira Silva', 85, 65.0, '=C2*D2'],
          [isEn ? 'Electrical Wiring & Panel' : 'Infraestrutura Elétrica', isEn ? 'Volt Pro' : 'EletroTech', 85, 110.0, '=C3*D3'],
          [isEn ? 'Porcelain Flooring' : 'Assentamento Porcelanato', isEn ? 'Tile Masters' : 'Revest & Cia', 72, 185.0, '=C4*D4'],
          [isEn ? 'Gypsum Ceiling' : 'Forro de Gesso Acartonado', isEn ? 'Drywall Express' : 'Gesso Prime', 70, 95.0, '=C5*D5'],
          [isEn ? 'Acrylic Painting' : 'Pintura Látex Premium', isEn ? 'Color Pro' : 'Pintura Fina', 190, 42.0, '=C6*D6'],
          [isEn ? 'Custom Millwork' : 'Marcenaria Planejada', isEn ? 'Wood Craft' : 'Marcenaria Real', 1, 18500.0, '=C7*D7']
        ],
        totals: ['', isEn ? 'TOTAL BUDGET' : 'TOTAL ORÇADO', '', '', '=SUM(E2:E7)']
      };
    }

    if (/(venda|comiss|sales|pipeline|vendedor|meta|quota)/.test(norm)) {
      return {
        sheetName: isEn ? 'Sales & Commissions' : 'Vendas & Comissões',
        headerColor: '#6d28d9',
        columns: [
          { col: 'A', header: isEn ? 'Sales Rep' : 'Vendedor', type: 'text', width: 155 },
          { col: 'B', header: isEn ? 'Target Quota' : 'Meta', type: 'currency', width: 120 },
          { col: 'C', header: isEn ? 'Closed Deals' : 'Realizado', type: 'currency', width: 120 },
          { col: 'D', header: isEn ? 'Attainment %' : '% Atingido', type: 'percent', width: 105 },
          { col: 'E', header: isEn ? 'Commission (5%)' : 'Comissão (5%)', type: 'currency', width: 125 }
        ],
        data: [
          ['Ana Beatriz', 50000, 62400, '=C2/B2', '=C2*0.05'],
          ['Carlos Eduardo', 50000, 48900, '=C3/B3', '=C3*0.05'],
          ['Mariana Lima', 45000, 53200, '=C4/B4', '=C4*0.05'],
          ['Rafael Souza', 45000, 41500, '=C5/B5', '=C5*0.05'],
          ['Juliana Costa', 60000, 71800, '=C6/B6', '=C6*0.05']
        ],
        totals: ['TOTAL', '=SUM(B2:B6)', '=SUM(C2:C6)', '=C7/B7', '=SUM(E2:E6)']
      };
    }

    // Despesas / generic structured sheet preserving comma-separated columns if user specified any
    const rawCols = [];
    const colMatch = String(promptText).match(/(?:com|colunas?|with)\s+([^.\n]+)/i);
    if (colMatch) {
      colMatch[1].split(/,| e | and /i).map(s => s.trim()).filter(s => s.length >= 2 && s.length <= 28).slice(0, 5).forEach((hdr, i) => {
        const isNum = /(valor|preco|custo|total|qtd|quantidade|meta|despesa|amount|price|cost|qty|budget)/i.test(hdr);
        rawCols.push({
          col: String.fromCharCode(65 + i),
          header: hdr.charAt(0).toUpperCase() + hdr.slice(1),
          type: isNum ? (/(qtd|quantidade|qty)/i.test(hdr) ? 'number' : 'currency') : 'text',
          width: isNum ? 120 : 165
        });
      });
    }

    if (rawCols.length >= 3) {
      const hasTotalNum = rawCols.some(col => col.type === 'currency' || col.type === 'number');
      if (!hasTotalNum) {
        rawCols.push({ col: String.fromCharCode(65 + rawCols.length), header: isEn ? 'Amount' : 'Valor', type: 'currency', width: 120 });
      }
      const rows = Array.from({ length: Math.min(6, Math.max(4, numRows - 2)) }, (_, rIdx) =>
        rawCols.map((col, cIdx) => {
          if (col.type === 'currency') return (rIdx + 1) * 450;
          if (col.type === 'number') return (rIdx + 1) * 2;
          return cIdx === 0 ? `${isEn ? 'Item' : 'Item'} ${rIdx + 1}` : (isEn ? 'Active' : 'Ativo');
        })
      );
      const totals = rawCols.map((col, cIdx) => {
        if (cIdx === 0) return 'TOTAL';
        if (col.type === 'currency' || col.type === 'number') return `=SUM(${col.col}2:${col.col}${rows.length + 1})`;
        return '';
      });
      return { sheetName: isEn ? 'AI Table' : 'Tabela IA', headerColor: '#107c41', columns: rawCols, data: rows, totals };
    }

    return {
      sheetName: isEn ? 'Expenses Tracker' : 'Despesas Mensais',
      headerColor: '#107c41',
      columns: [
        { col: 'A', header: isEn ? 'Category' : 'Categoria', type: 'text', width: 165 },
        { col: 'B', header: isEn ? 'Planned' : 'Previsto', type: 'currency', width: 120 },
        { col: 'C', header: isEn ? 'Actual' : 'Realizado', type: 'currency', width: 120 },
        { col: 'D', header: isEn ? 'Variance' : 'Diferença', type: 'currency', width: 120 },
        { col: 'E', header: isEn ? 'Status' : 'Status', type: 'text', width: 110 }
      ],
      data: [
        [isEn ? 'Housing / Rent' : 'Moradia / Aluguel', 2800, 2800, '=B2-C2', '=IF(C2<=B2;"OK";"Acima")'],
        [isEn ? 'Utilities & Internet' : 'Energia & Internet', 550, 610, '=B3-C3', '=IF(C3<=B3;"OK";"Acima")'],
        [isEn ? 'Groceries' : 'Alimentação', 1600, 1480, '=B4-C4', '=IF(C4<=B4;"OK";"Acima")'],
        [isEn ? 'Transport & Fuel' : 'Transporte', 750, 720, '=B5-C5', '=IF(C5<=B5;"OK";"Acima")'],
        [isEn ? 'Health & Education' : 'Saúde & Educação', 900, 900, '=B6-C6', '=IF(C6<=B6;"OK";"Acima")']
      ],
      totals: ['TOTAL', '=SUM(B2:B6)', '=SUM(C2:C6)', '=SUM(D2:D6)', '']
    };
  }

  function analyzeData(tableData = [], lang = 'pt') {
    const isEn = lang === 'en';
    if (!Array.isArray(tableData) || tableData.length < 2) {
      throw new Error(isEn ? 'Not enough rows to analyze.' : 'Adicione cabeçalho e linhas de dados para analisar.');
    }

    const headers = tableData[0].map((h, i) => String(h || `Col ${i + 1}`));
    const body = tableData.slice(1);
    const numCols = [];
    let labelColIdx = 0;

    headers.forEach((hdr, cIdx) => {
      const nums = body.map(r => (typeof r[cIdx] === 'number' ? r[cIdx] : parseFloat(String(r[cIdx] ?? '').replace(/[^\d.-]/g, '')))).filter(n => !Number.isNaN(n));
      if (nums.length >= Math.max(1, Math.floor(body.length * 0.5))) {
        const sum = nums.reduce((a, b) => a + b, 0);
        const avg = sum / nums.length;
        const max = Math.max(...nums);
        const min = Math.min(...nums);
        const maxRowIdx = nums.indexOf(max);
        numCols.push({ cIdx, hdr, nums, sum, avg, max, min, maxLabel: body[maxRowIdx]?.[labelColIdx] || `Linha ${maxRowIdx + 2}` });
      } else if (cIdx === 0 || typeof body[0]?.[cIdx] === 'string') {
        labelColIdx = cIdx === 0 ? 0 : labelColIdx;
      }
    });

    const keyInsights = [];
    const anomalies = [];

    numCols.slice(0, 3).forEach(col => {
      const sumFmt = col.sum.toLocaleString(isEn ? 'en-US' : 'pt-BR', { maximumFractionDigits: 2 });
      const avgFmt = col.avg.toLocaleString(isEn ? 'en-US' : 'pt-BR', { maximumFractionDigits: 2 });
      keyInsights.push(
        isEn
          ? `${col.hdr}: total ${sumFmt} (avg ${avgFmt}), peak in "${col.maxLabel}" (${col.max.toLocaleString('en-US', { maximumFractionDigits: 2 })}).`
          : `${col.hdr}: total de ${sumFmt} (média ${avgFmt}), destaque máximo em "${col.maxLabel}" (${col.max.toLocaleString('pt-BR', { maximumFractionDigits: 2 })}).`
      );
      if (col.min < 0) {
        anomalies.push(isEn ? `Negative value detected in "${col.hdr}" (${col.min}).` : `Valor negativo identificado na coluna "${col.hdr}" (${col.min}).`);
      }
      if (col.avg > 0 && col.max > col.avg * 2.3 && col.nums.length >= 4) {
        anomalies.push(isEn ? `Outlier spike in "${col.hdr}" at "${col.maxLabel}" (>2.3x average).` : `Pico fora da curva em "${col.hdr}" (${col.maxLabel}: mais de 2,3x acima da média).`);
      }
    });

    if (!keyInsights.length) {
      keyInsights.push(isEn ? `Analyzed ${body.length} records across ${headers.length} columns.` : `Analisados ${body.length} registros em ${headers.length} colunas.`);
    }

    const primaryMetric = numCols[0];
    const targetColLetter = String.fromCharCode(65 + (primaryMetric ? primaryMetric.cIdx : Math.min(1, headers.length - 1)));
    const lastRow = tableData.length;
    const looksTimeSeries = /(mes|month|ano|year|data|date|semana|week|jan|fev|feb)/i.test(headers[labelColIdx] + ' ' + String(body[0]?.[labelColIdx] || ''));
    const chartType = looksTimeSeries ? 'line' : (body.length <= 6 && primaryMetric && primaryMetric.min >= 0 ? 'bar' : 'bar');

    return {
      summary: isEn
        ? `Analyzed ${body.length} data rows across "${headers.join(', ')}". ${primaryMetric ? `Primary metric "${primaryMetric.hdr}" sums ${primaryMetric.sum.toLocaleString('en-US', { maximumFractionDigits: 2 })}.` : ''}`
        : `Diagnóstico local de ${body.length} linhas nas colunas "${headers.join(', ')}". ${primaryMetric ? `A métrica principal "${primaryMetric.hdr}" soma ${primaryMetric.sum.toLocaleString('pt-BR', { maximumFractionDigits: 2 })}.` : ''}`,
      keyInsights,
      anomalies,
      chartRecommendation: {
        type: chartType,
        title: primaryMetric ? `${primaryMetric.hdr} por ${headers[labelColIdx]}` : (isEn ? 'Sheet Overview' : 'Visão Geral dos Dados'),
        range: `A1:${targetColLetter}${lastRow}`,
        reason: looksTimeSeries
          ? (isEn ? 'Line chart highlights temporal progression clearly.' : 'Gráfico de linhas evidencia a evolução ao longo do período.')
          : (isEn ? 'Bar chart compares category totals directly.' : 'Gráfico de colunas compara os valores entre categorias com clareza.')
      }
    };
  }

  return {
    generateFormula,
    fixFormula,
    generateSheet,
    analyzeData
  };
});
