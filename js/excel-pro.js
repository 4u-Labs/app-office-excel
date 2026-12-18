/**
 * ExcelClone Pro v2.0 — Complete Formula Engine, Pivot Tables, Merge/Wrap, Data Validation,
 * Embedded Floating Charts, Real Formula-Preserving XLSX Export & OfficeCloud Sync.
 */
(function (global) {
    'use strict';

    const PT_TO_EN_FUNC = {
        SOMA: 'SUM',
        MEDIA: 'AVERAGE', MÉDIA: 'AVERAGE',
        CONTNUM: 'COUNT', 'CONT.NUM': 'COUNT', 'CONT.NÚM': 'COUNT',
        'CONT.VALORES': 'COUNTA', 'CONT.SE': 'COUNTIF', 'CONT.SES': 'COUNTIFS',
        'CONTAR.VAZIO': 'COUNTBLANK',
        MAXIMO: 'MAX', MÁXIMO: 'MAX', MINIMO: 'MIN', MÍNIMO: 'MIN',
        MED: 'MEDIAN', DESVPAD: 'STDEV',
        SE: 'IF', SES: 'IFS', SEERRO: 'IFERROR', SENA: 'IFNA',
        E: 'AND', OU: 'OR', NAO: 'NOT', NÃO: 'NOT',
        'ÉCÉL.VAZIA': 'ISBLANK', 'ÉNÚM': 'ISNUMBER', 'ÉTEXTO': 'ISTEXT', 'ÉERRO': 'ISERROR',
        PROCV: 'VLOOKUP', PROCH: 'HLOOKUP', PROCX: 'XLOOKUP',
        INDICE: 'INDEX', ÍNDICE: 'INDEX', CORRESP: 'MATCH', ESCOLHER: 'CHOOSE',
        SOMASE: 'SUMIF', SOMASES: 'SUMIFS',
        MEDIASE: 'AVERAGEIF', MÉDIASE: 'AVERAGEIF',
        MEDIASES: 'AVERAGEIFS', MÉDIASES: 'AVERAGEIFS',
        SOMARPRODUTO: 'SUMPRODUCT',
        ARRED: 'ROUND', 'ARREDONDAR.PARA.CIMA': 'ROUNDUP', 'ARREDONDAR.PARA.BAIXO': 'ROUNDDOWN',
        RAIZ: 'SQRT', POTENCIA: 'POWER', POTÊNCIA: 'POWER',
        MAIOR: 'LARGE', MENOR: 'SMALL',
        CONCATENAR: 'CONCATENATE', UNIRTEXTO: 'TEXTJOIN',
        TEXTO: 'TEXT', SUBSTITUIR: 'SUBSTITUTE',
        PROCURAR: 'FIND', LOCALIZAR: 'SEARCH',
        'PRI.MAIÚSCULA': 'PROPER', MAIUSCULA: 'UPPER', MAIÚSCULA: 'UPPER',
        MINUSCULA: 'LOWER', MINÚSCULA: 'LOWER', ARRUMAR: 'TRIM',
        'NÚM.CARACT': 'LEN', ESQUERDA: 'LEFT', DIREITA: 'RIGHT', 'EXT.TEXTO': 'MID', VALOR: 'VALUE',
        HOJE: 'TODAY', AGORA: 'NOW', DATA: 'DATE', ANO: 'YEAR', MES: 'MONTH', MÊS: 'MONTH',
        DIA: 'DAY', DIAS: 'DAYS', FIMMES: 'EOMONTH', FIMMÊS: 'EOMONTH',
        DATAM: 'EDATE', DIATRABALHO: 'WORKDAY', DIATRABALHOTOTAL: 'NETWORKDAYS',
        PGTO: 'PMT', VP: 'PV', VF: 'FV', VPL: 'NPV', TIR: 'IRR', TAXA: 'RATE',
        VERDADEIRO: 'TRUE', FALSO: 'FALSE',
        LET: 'LET',
        SEQUENCIA: 'SEQUENCE', 'SEQUÊNCIA': 'SEQUENCE',
        PRODUTO: 'PRODUCT', MULT: 'PRODUCT',
        SUBTOTAL: 'SUBTOTAL'
    };

    const EXCEL_EPOCH_UTC = Date.UTC(1899, 11, 30);

    function colNameToIndex(name) {
        let col = 0;
        const up = String(name || '').toUpperCase();
        for (let i = 0; i < up.length; i++) {
            col = col * 26 + (up.charCodeAt(i) - 64);
        }
        return col - 1;
    }

    function indexToColName(idx) {
        let n = Number(idx);
        let name = '';
        while (n >= 0) {
            name = String.fromCharCode((n % 26) + 65) + name;
            n = Math.floor(n / 26) - 1;
        }
        return name || 'A';
    }

    function parseCellRef(refStr) {
        const clean = String(refStr || '').replace(/\$/g, '').trim().toUpperCase();
        const m = clean.match(/^([A-Z]+)(\d+)$/);
        if (!m) return null;
        return { col: colNameToIndex(m[1]), row: parseInt(m[2], 10) - 1, id: m[1] + m[2] };
    }

    function parseNumber(val) {
        if (typeof val === 'number') return isFinite(val) ? val : NaN;
        if (typeof val === 'boolean') return val ? 1 : 0;
        if (val === null || val === undefined) return NaN;
        let s = String(val).trim();
        if (s === '') return NaN;
        if (s.startsWith('#')) return NaN;
        const isPct = s.endsWith('%');
        if (isPct) s = s.slice(0, -1).trim();
        s = s.replace(/^[R$€£\s]+/, '').trim();
        if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) {
            s = s.replace(/\./g, '').replace(',', '.');
        } else if (/^-?\d+,\d+$/.test(s)) {
            s = s.replace(',', '.');
        } else {
            s = s.replace(/,/g, '');
        }
        if (!/^-?\d+(\.\d+)?(e[+-]?\d+)?$/i.test(s)) return NaN;
        const n = parseFloat(s);
        return isNaN(n) ? NaN : (isPct ? n / 100 : n);
    }

    function toNum(v, fallback = 0) {
        const n = parseNumber(v);
        return isNaN(n) ? fallback : n;
    }

    function dateToExcelSerial(d) {
        const utc = Date.UTC(d.getFullYear(), d.getMonth(), d.getDate());
        return Math.round((utc - EXCEL_EPOCH_UTC) / 86400000);
    }

    function excelSerialToDate(serial) {
        const n = parseNumber(serial);
        if (!isNaN(n)) {
            const ms = EXCEL_EPOCH_UTC + Math.round(n * 86400000);
            const d = new Date(ms);
            return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate());
        }
        if (typeof serial === 'string') {
            const br = serial.trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
            if (br) return new Date(parseInt(br[3], 10), parseInt(br[2], 10) - 1, parseInt(br[1], 10));
            const iso = Date.parse(serial);
            if (!isNaN(iso)) {
                const d = new Date(iso);
                return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate());
            }
        }
        return null;
    }

    function isErrVal(v) {
        return typeof v === 'string' && /^#(N\/A|VALUE!|REF!|DIV\/0!|NUM!|NAME\?|ERROR!|SPILL!|CALC!|NULL!)$/i.test(v);
    }

    function firstErrVal(arr) {
        for (const v of arr) {
            if (isErrVal(v)) return v;
        }
        return null;
    }

    function unwrapVal(v) {
        if (v && v.isRange2D) {
            return v.rows[0] ? v.rows[0][0] : '';
        }
        return v;
    }

    function flattenVals(args, evalFn) {
        const out = [];
        for (const a of args) {
            const val = evalFn ? evalFn(a) : a;
            if (val && val.isRange2D) {
                for (const row of val.rows) {
                    for (const cell of row) out.push(cell);
                }
            } else if (Array.isArray(val)) {
                out.push(...flattenVals(val));
            } else {
                out.push(val);
            }
        }
        return out;
    }

    function matchesCriteria(cellVal, criteria) {
        const crit = unwrapVal(criteria);
        if (crit === undefined || crit === null) return cellVal === '' || cellVal === null || cellVal === undefined;
        const cStr = String(crit).trim();
        const opMatch = cStr.match(/^(<>|!=|>=|<=|>|<|=)(.*)$/);
        if (opMatch) {
            const op = opMatch[1];
            const rhsRaw = opMatch[2].trim();
            const rhsNum = parseNumber(rhsRaw);
            const lhsNum = parseNumber(cellVal);
            const bothNum = !isNaN(rhsNum) && !isNaN(lhsNum);
            if (op === '>') return bothNum ? lhsNum > rhsNum : String(cellVal ?? '') > rhsRaw;
            if (op === '>=') return bothNum ? lhsNum >= rhsNum : String(cellVal ?? '') >= rhsRaw;
            if (op === '<') return bothNum ? lhsNum < rhsNum : String(cellVal ?? '') < rhsRaw;
            if (op === '<=') return bothNum ? lhsNum <= rhsNum : String(cellVal ?? '') <= rhsRaw;
            if (op === '<>' || op === '!=') {
                return bothNum ? lhsNum !== rhsNum : String(cellVal ?? '').toLowerCase() !== rhsRaw.toLowerCase();
            }
            return bothNum ? lhsNum === rhsNum : String(cellVal ?? '').toLowerCase() === rhsRaw.toLowerCase();
        }
        if (cStr.includes('*') || cStr.includes('?')) {
            const esc = cStr.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.');
            return new RegExp('^' + esc + '$', 'i').test(String(cellVal ?? ''));
        }
        const rhsNum = parseNumber(cStr);
        const lhsNum = parseNumber(cellVal);
        if (!isNaN(rhsNum) && !isNaN(lhsNum)) return Math.abs(lhsNum - rhsNum) < 1e-10;
        return String(cellVal ?? '').toLowerCase() === cStr.toLowerCase();
    }

    // ==================== Formula Tokenizer & Recursive Parser ====================
    function tokenizeFormula(src) {
        const tokens = [];
        let i = 0;
        const n = src.length;
        while (i < n) {
            const ch = src[i];
            if (/\s/.test(ch)) { i++; continue; }
            if (ch === '"') {
                let s = '';
                i++;
                while (i < n) {
                    if (src[i] === '"' && src[i + 1] === '"') { s += '"'; i += 2; continue; }
                    if (src[i] === '"') { i++; break; }
                    s += src[i++];
                }
                tokens.push({ type: 'STR', value: s });
                continue;
            }
            if (ch === "'" || /^[A-Za-zÀ-ÿ_$]/.test(ch)) {
                // Could be quoted sheet ref ('Minha Aba'!A1:B2), sheet ref (Planilha2!A1), cell ref ($A$1), range (A1:B2), function name (SOMA), boolean (TRUE)
                const start = i;
                let word = '';
                if (ch === "'") {
                    i++;
                    word = "'";
                    while (i < n && src[i] !== "'") word += src[i++];
                    if (i < n && src[i] === "'") { word += "'"; i++; }
                    if (src[i] === '!') {
                        word += '!';
                        i++;
                        while (i < n && /[A-Za-z0-9$:]/.test(src[i])) word += src[i++];
                        tokens.push({ type: 'REF', value: word });
                        continue;
                    }
                    tokens.push({ type: 'IDENT', value: word.replace(/'/g, '') });
                    continue;
                }
                while (i < n && /[A-Za-zÀ-ÿ0-9_.!$:]/.test(src[i])) {
                    word += src[i++];
                }
                if (src[i] === '(') {
                    tokens.push({ type: 'FUNC', value: word.toUpperCase() });
                } else {
                    const up = word.toUpperCase();
                    if (up === 'TRUE' || up === 'VERDADEIRO') {
                        tokens.push({ type: 'BOOL', value: true });
                    } else if (up === 'FALSE' || up === 'FALSO') {
                        tokens.push({ type: 'BOOL', value: false });
                    } else if (/^([^!]+!)?\$?[A-Z]+\$?\d+(:\$?[A-Z]+\$?\d+)?$/i.test(word)) {
                        tokens.push({ type: 'REF', value: word });
                    } else {
                        tokens.push({ type: 'IDENT', value: word });
                    }
                }
                continue;
            }
            if (/\d/.test(ch) || (ch === '.' && /\d/.test(src[i + 1] || ''))) {
                let num = '';
                while (i < n && /[\d.]/.test(src[i])) num += src[i++];
                if ((src[i] === 'e' || src[i] === 'E') && /[+-]?\d/.test(src.slice(i + 1, i + 3))) {
                    num += src[i++];
                    if (src[i] === '+' || src[i] === '-') num += src[i++];
                    while (i < n && /\d/.test(src[i])) num += src[i++];
                }
                let isPct = false;
                if (src[i] === '%') { isPct = true; i++; }
                tokens.push({ type: 'NUM', value: parseFloat(num) * (isPct ? 0.01 : 1) });
                continue;
            }
            const two = src.slice(i, i + 2);
            if (two === '<>' || two === '!=' || two === '>=' || two === '<=') {
                tokens.push({ type: 'OP', value: two === '!=' ? '<>' : two });
                i += 2;
                continue;
            }
            if ('+-*/^&=<>'.includes(ch)) {
                tokens.push({ type: 'OP', value: ch });
                i++;
                continue;
            }
            if (ch === '(' || ch === ')' || ch === ',' || ch === ';') {
                tokens.push({ type: ch, value: ch });
                i++;
                continue;
            }
            i++;
        }
        return tokens;
    }

    function parseTokens(tokens) {
        let pos = 0;
        const peek = () => tokens[pos];
        const next = () => tokens[pos++];

        function parseComparison() {
            let left = parseConcat();
            while (peek() && peek().type === 'OP' && ['=', '<>', '<', '<=', '>', '>='].includes(peek().value)) {
                const op = next().value;
                const right = parseConcat();
                left = { kind: 'bin', op, left, right };
            }
            return left;
        }
        function parseConcat() {
            let left = parseAddSub();
            while (peek() && peek().type === 'OP' && peek().value === '&') {
                next();
                left = { kind: 'bin', op: '&', left, right: parseAddSub() };
            }
            return left;
        }
        function parseAddSub() {
            let left = parseMulDiv();
            while (peek() && peek().type === 'OP' && (peek().value === '+' || peek().value === '-')) {
                const op = next().value;
                left = { kind: 'bin', op, left, right: parseMulDiv() };
            }
            return left;
        }
        function parseMulDiv() {
            let left = parsePower();
            while (peek() && peek().type === 'OP' && (peek().value === '*' || peek().value === '/')) {
                const op = next().value;
                left = { kind: 'bin', op, left, right: parsePower() };
            }
            return left;
        }
        function parsePower() {
            let left = parseUnary();
            if (peek() && peek().type === 'OP' && peek().value === '^') {
                next();
                return { kind: 'bin', op: '^', left, right: parsePower() };
            }
            return left;
        }
        function parseUnary() {
            if (peek() && peek().type === 'OP' && (peek().value === '-' || peek().value === '+')) {
                const op = next().value;
                return { kind: 'unary', op, expr: parseUnary() };
            }
            return parsePrimary();
        }
        function parsePrimary() {
            const tk = peek();
            if (!tk) return { kind: 'lit', value: '' };
            if (tk.type === 'NUM' || tk.type === 'STR' || tk.type === 'BOOL') {
                next();
                return { kind: 'lit', value: tk.value };
            }
            if (tk.type === 'REF') {
                next();
                return { kind: 'ref', raw: tk.value };
            }
            if (tk.type === 'IDENT') {
                next();
                return { kind: 'ident', name: tk.value };
            }
            if (tk.type === 'FUNC') {
                const fname = next().value;
                if (peek() && peek().type === '(') next();
                const args = [];
                if (peek() && peek().type !== ')') {
                    while (true) {
                        if (peek() && (peek().type === ',' || peek().type === ';')) {
                            args.push({ kind: 'lit', value: '' });
                        } else if (peek() && peek().type === ')') {
                            args.push({ kind: 'lit', value: '' });
                            break;
                        } else {
                            args.push(parseComparison());
                        }
                        if (peek() && (peek().type === ',' || peek().type === ';')) {
                            next();
                        } else {
                            break;
                        }
                    }
                }
                if (peek() && peek().type === ')') next();
                return { kind: 'call', name: fname, args };
            }
            if (tk.type === '(') {
                next();
                const e = parseComparison();
                if (peek() && peek().type === ')') next();
                return e;
            }
            next();
            return { kind: 'lit', value: '' };
        }

        return parseComparison();
    }

    function resolveSheetRef(sheets, currentIdx, sheetToken) {
        if (!sheetToken) return currentIdx;
        let name = sheetToken.replace(/^'|'$/g, '').trim();
        const found = (sheets || []).findIndex(s => (s.name || '').toLowerCase() === name.toLowerCase());
        return found >= 0 ? found : -1;
    }

    function readCellRaw(ctx, sheetIdx, cellId) {
        const sheet = ctx.sheets && ctx.sheets[sheetIdx];
        if (!sheet || !sheet.data) return '';
        const upId = cellId.replace(/\$/g, '').toUpperCase();
        const key = `${sheetIdx}:${upId}`;
        if (ctx.cache && ctx.cache.has(key)) return ctx.cache.get(key);
        const obj = sheet.data[upId];
        if (!obj) return '';
        if (obj.formula) {
            if (ctx.visited.has(key)) return '#REF!';
            const nextVisited = new Set(ctx.visited);
            nextVisited.add(key);
            const v = evalFormulaInternal(obj.formula, {
                sheets: ctx.sheets,
                currentSheet: sheetIdx,
                currentCellId: upId,
                visited: nextVisited,
                cache: ctx.cache
            });
            if (ctx.cache) ctx.cache.set(key, v);
            return v;
        }
        const raw = obj.value;
        if (raw === undefined || raw === null || raw === '') return '';
        const n = parseNumber(raw);
        return isNaN(n) ? raw : n;
    }

    function evalRefNode(raw, ctx) {
        let sheetIdx = ctx.currentSheet;
        let rest = raw;
        const bang = raw.lastIndexOf('!');
        if (bang !== -1) {
            const sheetPart = raw.slice(0, bang);
            sheetIdx = resolveSheetRef(ctx.sheets, ctx.currentSheet, sheetPart);
            if (sheetIdx < 0) return '#REF!';
            rest = raw.slice(bang + 1);
        }
        if (rest.includes(':')) {
            const [sStr, eStr] = rest.split(':');
            const p1 = parseCellRef(sStr);
            const p2 = parseCellRef(eStr);
            if (!p1 || !p2) return '#REF!';
            const rMin = Math.min(p1.row, p2.row), rMax = Math.max(p1.row, p2.row);
            const cMin = Math.min(p1.col, p2.col), cMax = Math.max(p1.col, p2.col);
            const rows = [];
            for (let r = rMin; r <= rMax; r++) {
                const rowArr = [];
                for (let c = cMin; c <= cMax; c++) {
                    rowArr.push(readCellRaw(ctx, sheetIdx, indexToColName(c) + (r + 1)));
                }
                rows.push(rowArr);
            }
            return { isRange2D: true, rows, sheetIdx, rMin, rMax, cMin, cMax };
        }
        return readCellRaw(ctx, sheetIdx, rest);
    }

    function evalAst(node, ctx) {
        if (!node) return '';
        if (node.kind === 'lit') return node.value;
        if (node.kind === 'ident') {
            const nameStr = String(node.name || '');
            if (nameStr.startsWith('#')) return nameStr.toUpperCase();
            if (Array.isArray(ctx.letScope)) {
                const key = nameStr.toUpperCase();
                for (let s = ctx.letScope.length - 1; s >= 0; s--) {
                    if (Object.prototype.hasOwnProperty.call(ctx.letScope[s], key)) {
                        return ctx.letScope[s][key];
                    }
                }
            }
            return '#NAME?';
        }
        if (node.kind === 'ref') return evalRefNode(node.raw, ctx);
        if (node.kind === 'unary') {
            const v = unwrapVal(evalAst(node.expr, ctx));
            if (isErrVal(v)) return v;
            const n = v === '' ? 0 : parseNumber(v);
            if (isNaN(n)) return '#VALUE!';
            return node.op === '-' ? -n : n;
        }
        if (node.kind === 'bin') {
            const l = unwrapVal(evalAst(node.left, ctx));
            if (isErrVal(l)) return l;
            const r = unwrapVal(evalAst(node.right, ctx));
            if (isErrVal(r)) return r;

            if (node.op === '&') {
                return String(l ?? '') + String(r ?? '');
            }
            if (['=', '<>', '<', '<=', '>', '>='].includes(node.op)) {
                const ln = parseNumber(l), rn = parseNumber(r);
                const useNum = !isNaN(ln) && !isNaN(rn) && typeof l !== 'boolean' && typeof r !== 'boolean';
                const a = useNum ? ln : (typeof l === 'boolean' || typeof r === 'boolean' ? Boolean(l) : String(l ?? '').toLowerCase());
                const b = useNum ? rn : (typeof l === 'boolean' || typeof r === 'boolean' ? Boolean(r) : String(r ?? '').toLowerCase());
                if (node.op === '=') return a === b;
                if (node.op === '<>') return a !== b;
                if (node.op === '<') return a < b;
                if (node.op === '<=') return a <= b;
                if (node.op === '>') return a > b;
                if (node.op === '>=') return a >= b;
            }
            const ln = l === '' ? 0 : parseNumber(l);
            const rn = r === '' ? 0 : parseNumber(r);
            if (isNaN(ln) || isNaN(rn)) return '#VALUE!';
            if (node.op === '+') return ln + rn;
            if (node.op === '-') return ln - rn;
            if (node.op === '*') return ln * rn;
            if (node.op === '/') return rn === 0 ? '#DIV/0!' : ln / rn;
            if (node.op === '^') return Math.pow(ln, rn);
        }
        if (node.kind === 'call') {
            const rawName = String(node.name || '').toUpperCase();
            const fnName = PT_TO_EN_FUNC[rawName] || rawName;
            const args = node.args || [];
            const ev = (idx) => idx < args.length ? evalAst(args[idx], ctx) : '';
            const evU = (idx) => unwrapVal(ev(idx));

            // Lazy-evaluating control flow functions
            if (fnName === 'IF') {
                const cond = evU(0);
                if (isErrVal(cond)) return cond;
                const truthy = typeof cond === 'boolean' ? cond : (parseNumber(cond) ? true : (typeof cond === 'string' && cond.toLowerCase() === 'true'));
                return truthy ? evU(1) : (args.length > 2 ? evU(2) : false);
            }
            if (fnName === 'IFS') {
                for (let i = 0; i + 1 < args.length; i += 2) {
                    const c = evU(i);
                    if (isErrVal(c)) return c;
                    if (Boolean(typeof c === 'string' ? parseNumber(c) || c.toLowerCase() === 'true' : c)) return evU(i + 1);
                }
                return '#N/A';
            }
            if (fnName === 'IFERROR') {
                const v = evU(0);
                return isErrVal(v) ? evU(1) : v;
            }
            if (fnName === 'IFNA') {
                const v = evU(0);
                return String(v).toUpperCase() === '#N/A' ? evU(1) : v;
            }
            if (fnName === 'LET') {
                if (args.length < 3 || args.length % 2 === 0) return '#VALUE!';
                if (!Array.isArray(ctx.letScope)) ctx.letScope = [];
                const frame = {};
                ctx.letScope.push(frame);
                try {
                    for (let i = 0; i < args.length - 1; i += 2) {
                        const nameNode = args[i];
                        if (!nameNode || (nameNode.kind !== 'ident' && nameNode.kind !== 'ref')) {
                            return '#VALUE!';
                        }
                        const varName = String(nameNode.kind === 'ident' ? nameNode.name : nameNode.raw).trim().toUpperCase();
                        if (!/^[A-ZÀ-ÿ_][A-ZÀ-ÿ0-9_.]{0,254}$/i.test(varName)) return '#VALUE!';
                        frame[varName] = evalAst(args[i + 1], ctx);
                    }
                    return evalAst(args[args.length - 1], ctx);
                } finally {
                    ctx.letScope.pop();
                }
            }

            // Evaluate arguments eagerly for remaining functions
            const vals = args.map(a => evalAst(a, ctx));
            const u = (idx) => idx < vals.length ? unwrapVal(vals[idx]) : '';

            switch (fnName) {
                case 'AND': {
                    const flat = flattenVals(vals);
                    if (!flat.length) return '#VALUE!';
                    for (const v of flat) {
                        if (v === '' || v === null || v === undefined) continue;
                        if (isErrVal(v)) return v;
                        if (v === false || String(v).toLowerCase() === 'false' || toNum(v, 1) === 0) return false;
                    }
                    return true;
                }
                case 'OR': {
                    const flat = flattenVals(vals);
                    for (const v of flat) {
                        if (v === '' || v === null || v === undefined) continue;
                        if (isErrVal(v)) return v;
                        if (v === true || String(v).toLowerCase() === 'true' || toNum(v, 0) !== 0) return true;
                    }
                    return false;
                }
                case 'NOT': {
                    const v = u(0);
                    return !(v === true || String(v).toLowerCase() === 'true' || toNum(v, 0) !== 0);
                }
                case 'ISBLANK': return u(0) === '' || u(0) === null || u(0) === undefined;
                case 'ISNUMBER': return !isNaN(parseNumber(u(0))) && typeof u(0) !== 'boolean';
                case 'ISTEXT': return typeof u(0) === 'string' && !isErrVal(u(0)) && u(0) !== '' && isNaN(parseNumber(u(0)));
                case 'ISERROR': return isErrVal(u(0));

                // Aggregation
                case 'SUM': {
                    let s = 0;
                    for (const v of flattenVals(vals)) {
                        if (isErrVal(v)) return v;
                        const n = parseNumber(v);
                        if (!isNaN(n)) s += n;
                    }
                    return s;
                }
                case 'AVERAGE': {
                    const flat = flattenVals(vals);
                    const err = firstErrVal(flat);
                    if (err) return err;
                    const nums = flat.map(parseNumber).filter(x => !isNaN(x));
                    return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : '#DIV/0!';
                }
                case 'COUNT':
                    return flattenVals(vals).filter(v => typeof v !== 'boolean' && v !== '' && !isNaN(parseNumber(v))).length;
                case 'COUNTA':
                    return flattenVals(vals).filter(v => v !== '' && v !== null && v !== undefined).length;
                case 'COUNTBLANK':
                    return flattenVals(vals).filter(v => v === '' || v === null || v === undefined).length;
                case 'MAX': {
                    const flat = flattenVals(vals);
                    const err = firstErrVal(flat);
                    if (err) return err;
                    const nums = flat.map(parseNumber).filter(x => !isNaN(x));
                    return nums.length ? Math.max(...nums) : 0;
                }
                case 'MIN': {
                    const flat = flattenVals(vals);
                    const err = firstErrVal(flat);
                    if (err) return err;
                    const nums = flat.map(parseNumber).filter(x => !isNaN(x));
                    return nums.length ? Math.min(...nums) : 0;
                }
                case 'MEDIAN': {
                    const flat = flattenVals(vals);
                    const err = firstErrVal(flat);
                    if (err) return err;
                    const nums = flat.map(parseNumber).filter(x => !isNaN(x)).sort((a, b) => a - b);
                    if (!nums.length) return '#NUM!';
                    const m = Math.floor(nums.length / 2);
                    return nums.length % 2 ? nums[m] : (nums[m - 1] + nums[m]) / 2;
                }
                case 'STDEV': {
                    const flat = flattenVals(vals);
                    const err = firstErrVal(flat);
                    if (err) return err;
                    const nums = flat.map(parseNumber).filter(x => !isNaN(x));
                    if (nums.length < 2) return '#DIV/0!';
                    const mean = nums.reduce((a, b) => a + b, 0) / nums.length;
                    const v = nums.reduce((acc, x) => acc + (x - mean) ** 2, 0) / (nums.length - 1);
                    return Math.sqrt(v);
                }
                case 'LARGE': {
                    const flat = flattenVals([vals[0]]);
                    const err = firstErrVal(flat);
                    if (err) return err;
                    const nums = flat.map(parseNumber).filter(x => !isNaN(x)).sort((a, b) => b - a);
                    const k = Math.floor(toNum(u(1), 1));
                    return (k >= 1 && k <= nums.length) ? nums[k - 1] : '#NUM!';
                }
                case 'SMALL': {
                    const flat = flattenVals([vals[0]]);
                    const err = firstErrVal(flat);
                    if (err) return err;
                    const nums = flat.map(parseNumber).filter(x => !isNaN(x)).sort((a, b) => a - b);
                    const k = Math.floor(toNum(u(1), 1));
                    return (k >= 1 && k <= nums.length) ? nums[k - 1] : '#NUM!';
                }
                case 'PRODUCT': {
                    const flat = flattenVals(vals);
                    const err = firstErrVal(flat);
                    if (err) return err;
                    const nums = flat.map(parseNumber).filter(x => !isNaN(x));
                    return nums.length ? nums.reduce((acc, x) => acc * x, 1) : 0;
                }
                case 'SUBTOTAL': {
                    const fnNum = Math.floor(toNum(u(0), 0));
                    const code = fnNum > 100 ? fnNum - 100 : fnNum;
                    const flat = flattenVals(vals.slice(1));
                    const err = firstErrVal(flat);
                    if (err) return err;
                    const nums = flat.map(parseNumber).filter(x => !isNaN(x));
                    if (code === 1) return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : '#DIV/0!';
                    if (code === 2) return nums.length;
                    if (code === 3) return flat.filter(v => v !== '' && v !== null && v !== undefined).length;
                    if (code === 4) return nums.length ? Math.max(...nums) : 0;
                    if (code === 5) return nums.length ? Math.min(...nums) : 0;
                    if (code === 6) return nums.length ? nums.reduce((a, b) => a * b, 1) : 0;
                    if (code === 9) return nums.reduce((a, b) => a + b, 0);
                    return '#VALUE!';
                }
                case 'SEQUENCE': {
                    if (args.length < 1) return '#VALUE!';
                    const rRaw = parseNumber(u(0));
                    const cRaw = args.length >= 2 && u(1) !== '' ? parseNumber(u(1)) : 1;
                    const sRaw = args.length >= 3 && u(2) !== '' ? parseNumber(u(2)) : 1;
                    const stRaw = args.length >= 4 && u(3) !== '' ? parseNumber(u(3)) : 1;
                    if (isErrVal(u(0))) return u(0);
                    if (isNaN(rRaw) || isNaN(cRaw) || isNaN(sRaw) || isNaN(stRaw)) return '#VALUE!';
                    const rowCnt = Math.trunc(rRaw);
                    const colCnt = Math.trunc(cRaw);
                    if (rowCnt < 1 || colCnt < 1) return '#CALC!';
                    if (rowCnt * colCnt > 10000) return '#NUM!';
                    const rowsOut = [];
                    let cur = sRaw;
                    for (let r = 0; r < rowCnt; r++) {
                        const rowArr = [];
                        for (let c = 0; c < colCnt; c++) {
                            rowArr.push(cur);
                            cur += stRaw;
                        }
                        rowsOut.push(rowArr);
                    }
                    return { isRange2D: true, rows: rowsOut, rowCount: rowCnt, colCount: colCnt };
                }
                case 'SUMPRODUCT': {
                    const flatInputs = vals.map(v => flattenVals([v]));
                    for (const f of flatInputs) {
                        const err = firstErrVal(f);
                        if (err) return err;
                    }
                    const arrs = flatInputs.map(f => f.map(x => toNum(x, 0)));
                    const len = Math.min(...arrs.map(a => a.length));
                    let total = 0;
                    for (let i = 0; i < len; i++) {
                        let prod = 1;
                        for (const arr of arrs) prod *= arr[i];
                        total += prod;
                    }
                    return total;
                }

                // Conditional aggregates
                case 'SUMIF': {
                    const r = flattenVals([vals[0]]);
                    const crit = u(1);
                    const sr = vals[2] ? flattenVals([vals[2]]) : r;
                    let s = 0;
                    for (let i = 0; i < r.length; i++) {
                        if (matchesCriteria(r[i], crit)) s += toNum(sr[i], 0);
                    }
                    return s;
                }
                case 'AVERAGEIF': {
                    const r = flattenVals([vals[0]]);
                    const crit = u(1);
                    const sr = vals[2] ? flattenVals([vals[2]]) : r;
                    let s = 0, c = 0;
                    for (let i = 0; i < r.length; i++) {
                        if (matchesCriteria(r[i], crit)) {
                            const n = parseNumber(sr[i]);
                            if (!isNaN(n)) { s += n; c++; }
                        }
                    }
                    return c ? s / c : '#DIV/0!';
                }
                case 'COUNTIF': {
                    const r = flattenVals([vals[0]]);
                    const crit = u(1);
                    return r.filter(x => matchesCriteria(x, crit)).length;
                }
                case 'SUMIFS': {
                    const sumVals = flattenVals([vals[0]]);
                    let s = 0;
                    for (let i = 0; i < sumVals.length; i++) {
                        let ok = true;
                        for (let p = 1; p + 1 < vals.length; p += 2) {
                            const critArr = flattenVals([vals[p]]);
                            if (!matchesCriteria(critArr[i], vals[p + 1])) { ok = false; break; }
                        }
                        if (ok) s += toNum(sumVals[i], 0);
                    }
                    return s;
                }
                case 'AVERAGEIFS': {
                    const sumVals = flattenVals([vals[0]]);
                    let s = 0, c = 0;
                    for (let i = 0; i < sumVals.length; i++) {
                        let ok = true;
                        for (let p = 1; p + 1 < vals.length; p += 2) {
                            const critArr = flattenVals([vals[p]]);
                            if (!matchesCriteria(critArr[i], vals[p + 1])) { ok = false; break; }
                        }
                        if (ok) {
                            const n = parseNumber(sumVals[i]);
                            if (!isNaN(n)) { s += n; c++; }
                        }
                    }
                    return c ? s / c : '#DIV/0!';
                }
                case 'COUNTIFS': {
                    if (vals.length < 2) return 0;
                    const firstArr = flattenVals([vals[0]]);
                    let c = 0;
                    for (let i = 0; i < firstArr.length; i++) {
                        let ok = true;
                        for (let p = 0; p + 1 < vals.length; p += 2) {
                            const critArr = flattenVals([vals[p]]);
                            if (!matchesCriteria(critArr[i], vals[p + 1])) { ok = false; break; }
                        }
                        if (ok) c++;
                    }
                    return c;
                }

                // Lookup & Reference
                case 'VLOOKUP': {
                    const key = u(0);
                    const table = vals[1];
                    const colIdx = Math.floor(toNum(u(2), 1));
                    const exact = args.length >= 4 ? (u(3) === false || toNum(u(3), 1) === 0) : false;
                    if (!table || !table.isRange2D || colIdx < 1 || colIdx > (table.rows[0]?.length || 0)) return '#REF!';
                    const rows = table.rows;
                    if (exact) {
                        const kNum = parseNumber(key);
                        for (const r of rows) {
                            const cell = r[0];
                            const cNum = parseNumber(cell);
                            if (!isNaN(kNum) && !isNaN(cNum) ? Math.abs(kNum - cNum) < 1e-10 : String(cell ?? '').toLowerCase() === String(key ?? '').toLowerCase()) {
                                return r[colIdx - 1] ?? '';
                            }
                        }
                        return '#N/A';
                    } else {
                        const kNum = parseNumber(key);
                        let bestRow = null;
                        for (const r of rows) {
                            const cNum = parseNumber(r[0]);
                            if (!isNaN(kNum) && !isNaN(cNum)) {
                                if (cNum <= kNum) bestRow = r; else break;
                            } else if (String(r[0] ?? '').toLowerCase() <= String(key ?? '').toLowerCase()) {
                                bestRow = r;
                            }
                        }
                        return bestRow ? (bestRow[colIdx - 1] ?? '') : '#N/A';
                    }
                }
                case 'HLOOKUP': {
                    const key = u(0);
                    const table = vals[1];
                    const rowIdx = Math.floor(toNum(u(2), 1));
                    const exact = args.length >= 4 ? (u(3) === false || toNum(u(3), 1) === 0) : false;
                    if (!table || !table.isRange2D || rowIdx < 1 || rowIdx > table.rows.length) return '#REF!';
                    const top = table.rows[0] || [];
                    if (exact) {
                        for (let c = 0; c < top.length; c++) {
                            if (matchesCriteria(top[c], key)) return table.rows[rowIdx - 1][c] ?? '';
                        }
                        return '#N/A';
                    }
                    let bestCol = -1;
                    const kNum = parseNumber(key);
                    for (let c = 0; c < top.length; c++) {
                        const cNum = parseNumber(top[c]);
                        if (!isNaN(kNum) && !isNaN(cNum) && cNum <= kNum) bestCol = c;
                    }
                    return bestCol >= 0 ? (table.rows[rowIdx - 1][bestCol] ?? '') : '#N/A';
                }
                case 'XLOOKUP': {
                    const key = u(0);
                    if (isErrVal(key)) return key;
                    const lookupArr = flattenVals([vals[1]]);
                    const returnArr = flattenVals([vals[2]]);
                    const notFound = args.length >= 4 ? u(3) : '#N/A';
                    const matchMode = args.length >= 5 ? Math.floor(toNum(u(4), 0)) : 0;
                    const searchMode = args.length >= 6 ? Math.floor(toNum(u(5), 1)) : 1;
                    const kNum = parseNumber(key);
                    const idxs = [];
                    if (searchMode === -1) {
                        for (let i = lookupArr.length - 1; i >= 0; i--) idxs.push(i);
                    } else {
                        for (let i = 0; i < lookupArr.length; i++) idxs.push(i);
                    }
                    for (const i of idxs) {
                        const c = lookupArr[i];
                        const cNum = parseNumber(c);
                        const eq = (!isNaN(kNum) && !isNaN(cNum))
                            ? Math.abs(kNum - cNum) < 1e-10
                            : (matchMode === 2 ? matchesCriteria(c, key) : String(c ?? '').toLowerCase() === String(key ?? '').toLowerCase());
                        if (eq) return returnArr[i] ?? '';
                    }
                    if (matchMode === -1 || matchMode === 1) {
                        let bestIdx = -1;
                        let bestVal = null;
                        for (const i of idxs) {
                            const cNum = parseNumber(lookupArr[i]);
                            if (!isNaN(kNum) && !isNaN(cNum)) {
                                if (matchMode === -1 && cNum <= kNum && (bestVal === null || cNum > bestVal)) {
                                    bestVal = cNum; bestIdx = i;
                                } else if (matchMode === 1 && cNum >= kNum && (bestVal === null || cNum < bestVal)) {
                                    bestVal = cNum; bestIdx = i;
                                }
                            }
                        }
                        if (bestIdx >= 0) return returnArr[bestIdx] ?? '';
                    }
                    return notFound;
                }
                case 'INDEX': {
                    const range = vals[0];
                    const rNum = args.length >= 2 && u(1) !== '' ? Math.floor(toNum(u(1), 1)) : 1;
                    const cNum = args.length >= 3 && u(2) !== '' ? Math.floor(toNum(u(2), 1)) : 1;
                    if (range && range.isRange2D) {
                        if (rNum < 0 || cNum < 0 || rNum > range.rows.length || cNum > (range.rows[0]?.length || 0)) return '#REF!';
                        if (rNum === 0 && cNum === 0) return range;
                        if (rNum === 0) {
                            const colRows = range.rows.map(row => [row[cNum - 1] ?? '']);
                            return { isRange2D: true, rows: colRows, rowCount: colRows.length, colCount: 1 };
                        }
                        if (cNum === 0) {
                            const slice = [range.rows[rNum - 1].slice()];
                            return { isRange2D: true, rows: slice, rowCount: 1, colCount: slice[0].length };
                        }
                        return range.rows[rNum - 1][cNum - 1] ?? '';
                    }
                    return range;
                }
                case 'MATCH': {
                    const key = u(0);
                    const arr = flattenVals([vals[1]]);
                    const matchType = args.length >= 3 ? Math.floor(toNum(u(2), 1)) : 1;
                    if (matchType === 0) {
                        for (let i = 0; i < arr.length; i++) {
                            if (matchesCriteria(arr[i], key)) return i + 1;
                        }
                        return '#N/A';
                    }
                    const kNum = parseNumber(key);
                    let best = -1;
                    for (let i = 0; i < arr.length; i++) {
                        const cNum = parseNumber(arr[i]);
                        if (matchType > 0 && !isNaN(kNum) && !isNaN(cNum) && cNum <= kNum) best = i;
                        if (matchType < 0 && !isNaN(kNum) && !isNaN(cNum) && cNum >= kNum) best = i;
                    }
                    return best >= 0 ? best + 1 : '#N/A';
                }
                case 'CHOOSE': {
                    const idx = Math.floor(toNum(u(0), 0));
                    return (idx >= 1 && idx < vals.length) ? unwrapVal(vals[idx]) : '#VALUE!';
                }

                // Math
                case 'ABS': return Math.abs(toNum(u(0), 0));
                case 'SQRT': { const n = toNum(u(0), 0); return n < 0 ? '#NUM!' : Math.sqrt(n); }
                case 'POWER': return Math.pow(toNum(u(0), 0), toNum(u(1), 1));
                case 'ROUND': { const p = 10 ** Math.floor(toNum(u(1), 0)); return Math.round(toNum(u(0), 0) * p) / p; }
                case 'ROUNDUP': { const p = 10 ** Math.floor(toNum(u(1), 0)); const n = toNum(u(0), 0); return (n >= 0 ? Math.ceil(n * p) : Math.floor(n * p)) / p; }
                case 'ROUNDDOWN': { const p = 10 ** Math.floor(toNum(u(1), 0)); return Math.trunc(toNum(u(0), 0) * p) / p; }
                case 'INT': return Math.floor(toNum(u(0), 0));
                case 'MOD': { const d = toNum(u(1), 0); return d === 0 ? '#DIV/0!' : ((toNum(u(0), 0) % d) + d) % d; }
                case 'LOG': { const n = toNum(u(0), 0), b = args.length > 1 ? toNum(u(1), 10) : 10; return n <= 0 || b <= 0 || b === 1 ? '#NUM!' : Math.log(n) / Math.log(b); }
                case 'LOG10': { const n = toNum(u(0), 0); return n <= 0 ? '#NUM!' : Math.log10(n); }
                case 'LN': { const n = toNum(u(0), 0); return n <= 0 ? '#NUM!' : Math.log(n); }
                case 'EXP': return Math.exp(toNum(u(0), 0));
                case 'PI': return Math.PI;
                case 'RAND': return Math.random();

                // Text
                case 'CONCAT':
                case 'CONCATENATE': return flattenVals(vals).map(x => String(x ?? '')).join('');
                case 'TEXTJOIN': {
                    const delim = String(u(0) ?? '');
                    const ignoreEmpty = Boolean(u(1));
                    const parts = flattenVals(vals.slice(2)).map(x => String(x ?? ''));
                    return (ignoreEmpty ? parts.filter(p => p !== '') : parts).join(delim);
                }
                case 'LEN': return String(u(0) ?? '').length;
                case 'UPPER': return String(u(0) ?? '').toUpperCase();
                case 'LOWER': return String(u(0) ?? '').toLowerCase();
                case 'PROPER': return String(u(0) ?? '').replace(/\w\S*/g, w => w[0].toUpperCase() + w.slice(1).toLowerCase());
                case 'TRIM': return String(u(0) ?? '').trim().replace(/\s+/g, ' ');
                case 'LEFT': return String(u(0) ?? '').slice(0, Math.max(0, Math.floor(toNum(u(1), 1))));
                case 'RIGHT': { const s = String(u(0) ?? ''); const k = Math.max(0, Math.floor(toNum(u(1), 1))); return k === 0 ? '' : s.slice(-k); }
                case 'MID': { const s = String(u(0) ?? ''); const st = Math.max(1, Math.floor(toNum(u(1), 1))) - 1; const len = Math.max(0, Math.floor(toNum(u(2), 1))); return s.slice(st, st + len); }
                case 'SUBSTITUTE': {
                    const s = String(u(0) ?? ''), oldS = String(u(1) ?? ''), newS = String(u(2) ?? '');
                    if (!oldS) return s;
                    if (args.length >= 4) {
                        const nth = Math.floor(toNum(u(3), 1));
                        let idx = -1, count = 0, from = 0;
                        while ((idx = s.indexOf(oldS, from)) !== -1) {
                            count++;
                            if (count === nth) return s.slice(0, idx) + newS + s.slice(idx + oldS.length);
                            from = idx + oldS.length;
                        }
                        return s;
                    }
                    return s.split(oldS).join(newS);
                }
                case 'FIND': { const p = String(u(1) ?? '').indexOf(String(u(0) ?? ''), Math.max(0, Math.floor(toNum(u(2), 1)) - 1)); return p >= 0 ? p + 1 : '#VALUE!'; }
                case 'SEARCH': { const p = String(u(1) ?? '').toLowerCase().indexOf(String(u(0) ?? '').toLowerCase(), Math.max(0, Math.floor(toNum(u(2), 1)) - 1)); return p >= 0 ? p + 1 : '#VALUE!'; }
                case 'VALUE': { const n = parseNumber(u(0)); return isNaN(n) ? '#VALUE!' : n; }
                case 'TEXT': {
                    const n = parseNumber(u(0));
                    const rawFmt = String(u(1) ?? '');
                    const fmt = rawFmt.toLowerCase();
                    if (fmt.includes('dd') || fmt.includes('mm') || fmt.includes('yy') || fmt.includes('aa')) {
                        const d = excelSerialToDate(u(0));
                        if (!d) return '#VALUE!';
                        const dd = String(d.getDate()).padStart(2, '0');
                        const mm = String(d.getMonth() + 1).padStart(2, '0');
                        const yyyy = String(d.getFullYear());
                        const yy = yyyy.slice(-2);
                        return rawFmt
                            .replace(/yyyy|aaaa/gi, yyyy)
                            .replace(/yy|aa/gi, yy)
                            .replace(/mm/gi, mm)
                            .replace(/dd/gi, dd);
                    }
                    if (isNaN(n)) return String(u(0) ?? '');
                    if (fmt.includes('%')) return (n * 100).toFixed((fmt.split('.')[1] || '').replace(/[^0#]/g, '').length) + '%';
                    if (fmt.includes('r$') || fmt.includes('$')) return n.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' });
                    const dec = (fmt.split('.')[1] || '').replace(/[^0#]/g, '').length;
                    return n.toLocaleString('pt-BR', { minimumFractionDigits: dec, maximumFractionDigits: dec });
                }

                // Date / Time
                case 'TODAY': return dateToExcelSerial(new Date());
                case 'NOW': {
                    const d = new Date();
                    return dateToExcelSerial(d) + (d.getHours() * 3600 + d.getMinutes() * 60 + d.getSeconds()) / 86400;
                }
                case 'DATE': return dateToExcelSerial(new Date(Math.floor(toNum(u(0), 2026)), Math.floor(toNum(u(1), 1)) - 1, Math.floor(toNum(u(2), 1))));
                case 'YEAR': { const d = excelSerialToDate(u(0)); return d ? d.getFullYear() : '#VALUE!'; }
                case 'MONTH': { const d = excelSerialToDate(u(0)); return d ? d.getMonth() + 1 : '#VALUE!'; }
                case 'DAY': { const d = excelSerialToDate(u(0)); return d ? d.getDate() : '#VALUE!'; }
                case 'DAYS': {
                    const d1 = excelSerialToDate(u(0)), d2 = excelSerialToDate(u(1));
                    if (!d1 || !d2) return '#VALUE!';
                    return Math.round((dateToExcelSerial(d1) - dateToExcelSerial(d2)));
                }
                case 'DATEDIF': {
                    const d1 = excelSerialToDate(u(0)), d2 = excelSerialToDate(u(1));
                    const unit = String(u(2) ?? 'D').toUpperCase();
                    if (!d1 || !d2 || d1 > d2) return '#NUM!';
                    if (unit === 'D') return dateToExcelSerial(d2) - dateToExcelSerial(d1);
                    if (unit === 'M') return (d2.getFullYear() - d1.getFullYear()) * 12 + (d2.getMonth() - d1.getMonth()) - (d2.getDate() < d1.getDate() ? 1 : 0);
                    if (unit === 'Y') {
                        let y = d2.getFullYear() - d1.getFullYear();
                        if (d2.getMonth() < d1.getMonth() || (d2.getMonth() === d1.getMonth() && d2.getDate() < d1.getDate())) y--;
                        return y;
                    }
                    return '#NUM!';
                }
                case 'EOMONTH': {
                    const d = excelSerialToDate(u(0));
                    if (!d) return '#VALUE!';
                    return dateToExcelSerial(new Date(d.getFullYear(), d.getMonth() + Math.floor(toNum(u(1), 0)) + 1, 0));
                }
                case 'EDATE': {
                    const d = excelSerialToDate(u(0));
                    if (!d) return '#VALUE!';
                    return dateToExcelSerial(new Date(d.getFullYear(), d.getMonth() + Math.floor(toNum(u(1), 0)), d.getDate()));
                }
                case 'WORKDAY': {
                    const d = excelSerialToDate(u(0));
                    if (!d) return '#VALUE!';
                    const holSet = new Set(
                        args.length >= 3
                            ? flattenVals([vals[2]]).map(excelSerialToDate).filter(Boolean).map(dateToExcelSerial)
                            : []
                    );
                    let days = Math.floor(toNum(u(1), 0));
                    const step = days >= 0 ? 1 : -1;
                    days = Math.abs(days);
                    const cur = new Date(d.getTime());
                    while (days > 0) {
                        cur.setDate(cur.getDate() + step);
                        const wd = cur.getDay();
                        if (wd !== 0 && wd !== 6 && !holSet.has(dateToExcelSerial(cur))) days--;
                    }
                    return dateToExcelSerial(cur);
                }
                case 'NETWORKDAYS': {
                    const d1 = excelSerialToDate(u(0)), d2 = excelSerialToDate(u(1));
                    if (!d1 || !d2) return '#VALUE!';
                    const holSet = new Set(
                        args.length >= 3
                            ? flattenVals([vals[2]]).map(excelSerialToDate).filter(Boolean).map(dateToExcelSerial)
                            : []
                    );
                    const dir = d1 <= d2 ? 1 : -1;
                    const s = d1 <= d2 ? d1 : d2;
                    const e = d1 <= d2 ? d2 : d1;
                    let cnt = 0;
                    const cur = new Date(s.getTime());
                    while (cur <= e) {
                        const wd = cur.getDay();
                        if (wd !== 0 && wd !== 6 && !holSet.has(dateToExcelSerial(cur))) cnt++;
                        cur.setDate(cur.getDate() + 1);
                    }
                    return cnt * dir;
                }

                // Financial
                case 'PMT': {
                    const r = toNum(u(0), 0), nper = toNum(u(1), 0), pv = toNum(u(2), 0);
                    const fv = args.length >= 4 ? toNum(u(3), 0) : 0;
                    const type = args.length >= 5 ? toNum(u(4), 0) : 0;
                    if (nper <= 0) return '#NUM!';
                    if (r === 0) return -(pv + fv) / nper;
                    const pvif = Math.pow(1 + r, nper);
                    let pmt = r * (pv * pvif + fv) / (pvif - 1);
                    if (type === 1) pmt /= (1 + r);
                    return -pmt;
                }
                case 'PV': {
                    const r = toNum(u(0), 0), nper = toNum(u(1), 0), pmt = toNum(u(2), 0);
                    const fv = args.length >= 4 ? toNum(u(3), 0) : 0;
                    const type = args.length >= 5 ? toNum(u(4), 0) : 0;
                    if (r === 0) return -(fv + pmt * nper);
                    return -(pmt * (1 + r * type) * ((Math.pow(1 + r, nper) - 1) / r) + fv) / Math.pow(1 + r, nper);
                }
                case 'FV': {
                    const r = toNum(u(0), 0), nper = toNum(u(1), 0), pmt = toNum(u(2), 0);
                    const pv = args.length >= 4 ? toNum(u(3), 0) : 0;
                    const type = args.length >= 5 ? toNum(u(4), 0) : 0;
                    if (r === 0) return -(pv + pmt * nper);
                    return -(pv * Math.pow(1 + r, nper) + pmt * (1 + r * type) * ((Math.pow(1 + r, nper) - 1) / r));
                }
                case 'NPV': {
                    const r = toNum(u(0), 0);
                    const flows = flattenVals(vals.slice(1)).map(parseNumber).filter(x => !isNaN(x));
                    return flows.reduce((acc, cf, idx) => acc + cf / Math.pow(1 + r, idx + 1), 0);
                }
                case 'IRR': {
                    const flows = flattenVals([vals[0]]).map(parseNumber).filter(x => !isNaN(x));
                    if (flows.length < 2) return '#NUM!';
                    let rate = args.length >= 2 ? toNum(u(1), 0.1) : 0.1;
                    for (let iter = 0; iter < 100; iter++) {
                        let f = 0, df = 0;
                        for (let t = 0; t < flows.length; t++) {
                            const denom = Math.pow(1 + rate, t);
                            f += flows[t] / denom;
                            if (t > 0) df -= t * flows[t] / Math.pow(1 + rate, t + 1);
                        }
                        if (Math.abs(f) < 1e-7) return rate;
                        if (Math.abs(df) < 1e-12) break;
                        const nextR = rate - f / df;
                        if (Math.abs(nextR - rate) < 1e-7) return nextR;
                        rate = nextR;
                    }
                    return isFinite(rate) ? rate : '#NUM!';
                }
                case 'NPER': {
                    const r = toNum(u(0), 0), pmt = toNum(u(1), 0), pv = toNum(u(2), 0);
                    const fv = args.length >= 4 ? toNum(u(3), 0) : 0;
                    const type = args.length >= 5 ? toNum(u(4), 0) : 0;
                    if (r === 0) return pmt === 0 ? '#DIV/0!' : -(pv + fv) / pmt;
                    const num = pmt * (1 + r * type) - fv * r;
                    const den = pv * r + pmt * (1 + r * type);
                    if (num / den <= 0) return '#NUM!';
                    return Math.log(num / den) / Math.log(1 + r);
                }
                case 'RATE': {
                    const nper = toNum(u(0), 0), pmt = toNum(u(1), 0), pv = toNum(u(2), 0);
                    const fv = args.length >= 4 ? toNum(u(3), 0) : 0;
                    let r = 0.05;
                    for (let i = 0; i < 60; i++) {
                        const pow = Math.pow(1 + r, nper);
                        const f = pv * pow + pmt * ((pow - 1) / r) + fv;
                        const df = nper * pv * Math.pow(1 + r, nper - 1) + pmt * ((nper * r * Math.pow(1 + r, nper - 1) - (pow - 1)) / (r * r));
                        if (Math.abs(f) < 1e-7) return r;
                        if (!isFinite(df) || Math.abs(df) < 1e-12) break;
                        r -= f / df;
                    }
                    return isFinite(r) ? r : '#NUM!';
                }

                default:
                    return '#NAME?';
            }
        }
        return '';
    }

    function evalFormulaInternal(formula, ctx) {
        if (!formula || typeof formula !== 'string' || !formula.startsWith('=')) return formula;
        try {
            const tokens = tokenizeFormula(formula.slice(1));
            const ast = parseTokens(tokens);
            const res = evalAst(ast, ctx);
            return typeof res === 'number' && !isFinite(res) ? '#DIV/0!' : res;
        } catch (err) {
            return '#ERROR!';
        }
    }

    function translateFormulaForExcel(formula) {
        if (!formula || typeof formula !== 'string' || !formula.startsWith('=')) return '';
        let out = '';
        let inStr = false;
        let i = 1;
        while (i < formula.length) {
            const ch = formula[i];
            if (ch === '"') {
                inStr = !inStr;
                out += ch;
                i++;
                continue;
            }
            if (!inStr && /[A-Za-zÀ-ÿ]/.test(ch)) {
                let word = '';
                while (i < formula.length && /[A-Za-zÀ-ÿ0-9_.]/.test(formula[i])) word += formula[i++];
                const up = word.toUpperCase();
                if (formula[i] === '(' && PT_TO_EN_FUNC[up]) {
                    out += PT_TO_EN_FUNC[up];
                } else if (up === 'VERDADEIRO' || up === 'FALSO') {
                    out += PT_TO_EN_FUNC[up];
                } else {
                    out += word;
                }
                continue;
            }
            if (!inStr && /[0-9]/.test(ch)) {
                let numTok = '';
                while (i < formula.length && /[0-9.,]/.test(formula[i])) numTok += formula[i++];
                // Convert PT decimal comma (e.g. 0,1 or 1.234,56) without corrupting EN function commas
                if (/^\d{1,3}(\.\d{3})+(,\d+)$/.test(numTok)) {
                    out += numTok.replace(/\./g, '').replace(',', '.');
                } else if (/^\d+,\d+$/.test(numTok)) {
                    out += numTok.replace(',', '.');
                } else {
                    out += numTok;
                }
                continue;
            }
            if (!inStr && ch === ';') {
                out += ',';
                i++;
                continue;
            }
            out += ch;
            i++;
        }
        return out;
    }

    const ExcelPro = {
        PT_TO_EN_FUNC,
        colNameToIndex,
        indexToColName,
        parseNumber,
        evaluateFormula(formula, opts = {}) {
            const ctx = {
                sheets: opts.sheets || [],
                currentSheet: opts.currentSheet || 0,
                currentCellId: opts.currentCellId || '',
                visited: opts.visited || new Set([`${opts.currentSheet || 0}:${(opts.currentCellId || '').toUpperCase()}`]),
                cache: new Map()
            };
            return evalFormulaInternal(formula, ctx);
        },

        adjustFormulaReferences(formula, rowDelta, colDelta) {
            if (!formula || typeof formula !== 'string') return formula;
            // Preserve string literals and quoted sheet names while adjusting unlocked coordinates
            let out = '';
            let i = 0;
            let inStr = false;
            while (i < formula.length) {
                const ch = formula[i];
                if (ch === '"') { inStr = !inStr; out += ch; i++; continue; }
                if (!inStr && ch === "'") {
                    out += ch; i++;
                    while (i < formula.length) {
                        out += formula[i];
                        if (formula[i] === "'") {
                            i++;
                            if (formula[i] === "'") { out += formula[i++]; continue; }
                            break;
                        }
                        i++;
                    }
                    continue;
                }
                if (!inStr) {
                    const slice = formula.slice(i);
                    // Skip function name prefix e.g. LOG10(
                    const m = slice.match(/^(\$?)([A-Z]+)(\$?)(\d+)/i);
                    const prev = i > 0 ? formula[i - 1] : '';
                    const after = m ? (formula[i + m[0].length] || '') : '';
                    if (m && !/[A-Za-z0-9_.]/.test(prev) && after !== '(') {
                        const cDollar = m[1] === '$';
                        const rDollar = m[3] === '$';
                        const newCol = cDollar ? m[2].toUpperCase() : indexToColName(Math.max(0, colNameToIndex(m[2]) + colDelta));
                        const newRow = rDollar ? parseInt(m[4], 10) : Math.max(1, parseInt(m[4], 10) + rowDelta);
                        out += `${cDollar ? '$' : ''}${newCol}${rDollar ? '$' : ''}${newRow}`;
                        i += m[0].length;
                        continue;
                    }
                }
                out += ch;
                i++;
            }
            return out;
        },

        translateFormulaForExcel,

        buildXlsxWorkbook(sheetsList, XLSX) {
            const wb = XLSX.utils.book_new();
            const fmtMap = {
                number: '#,##0.00',
                currency: '"R$" #,##0.00',
                percent: '0.00%',
                date: 'dd/mm/yyyy'
            };

            (sheetsList || []).forEach((sheet, idx) => {
                const ws = {};
                let maxR = 0, maxC = 0;
                const data = sheet.data || {};
                const formats = sheet.formats || {};

                for (const [cellId, cellObj] of Object.entries(data)) {
                    const p = parseCellRef(cellId);
                    if (!p) continue;
                    maxR = Math.max(maxR, p.row);
                    maxC = Math.max(maxC, p.col);
                    const cell = {};
                    const fmt = formats[cellId]?.numberFormat;
                    if (cellObj.formula && String(cellObj.formula).startsWith('=')) {
                        cell.f = translateFormulaForExcel(cellObj.formula);
                        const nv = parseNumber(cellObj.value);
                        if (!isNaN(nv)) { cell.t = 'n'; cell.v = nv; }
                        else if (typeof cellObj.value === 'boolean') { cell.t = 'b'; cell.v = cellObj.value; }
                        else { cell.t = 's'; cell.v = String(cellObj.value ?? ''); }
                    } else {
                        const nv = parseNumber(cellObj.value);
                        if (!isNaN(nv) && cellObj.value !== '' && typeof cellObj.value !== 'boolean') {
                            cell.t = 'n';
                            cell.v = nv;
                        } else if (typeof cellObj.value === 'boolean') {
                            cell.t = 'b';
                            cell.v = cellObj.value;
                        } else {
                            cell.t = 's';
                            cell.v = String(cellObj.value ?? '');
                        }
                    }
                    if (fmt && fmtMap[fmt]) cell.z = fmtMap[fmt];
                    ws[cellId] = cell;
                }

                // Merges
                if (Array.isArray(sheet.merges) && sheet.merges.length > 0) {
                    ws['!merges'] = sheet.merges.map(m => {
                        maxR = Math.max(maxR, m.e.r);
                        maxC = Math.max(maxC, m.e.c);
                        return { s: { r: m.s.r, c: m.s.c }, e: { r: m.e.r, c: m.e.c } };
                    });
                }

                // Column widths
                const colsMeta = [];
                for (let c = 0; c <= maxC; c++) {
                    const px = sheet.colWidths && sheet.colWidths[c] ? Number(sheet.colWidths[c]) : 100;
                    colsMeta.push({ wpx: px });
                }
                if (colsMeta.length) ws['!cols'] = colsMeta;

                ws['!ref'] = `A1:${indexToColName(Math.max(maxC, 0))}${Math.max(maxR, 0) + 1}`;
                const safeName = (sheet.name || `Planilha${idx + 1}`).substring(0, 31);
                XLSX.utils.book_append_sheet(wb, ws, safeName);
            });
            return wb;
        },

        async exportXLSXBytes(sheetsList, XLSX, JSZipLib) {
            const wb = this.buildXlsxWorkbook(sheetsList, XLSX);
            const rawU8 = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
            const Zip = JSZipLib || global.JSZip || (typeof require === 'function' ? (() => { try { return require('../../js/jszip.min.js'); } catch (_) { return null; } })() : null);
            if (!Zip) return rawU8 instanceof Uint8Array ? rawU8 : new Uint8Array(rawU8);

            const zip = await Zip.loadAsync(rawU8);
            const escXml = (s) => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
            const normHex = (hex) => {
                const m = String(hex || '').trim().match(/^#?([0-9a-f]{6})$/i);
                return m ? 'FF' + m[1].toUpperCase() : null;
            };

            const fmtCodes = { number: 164, currency: 165, percent: 166, date: 167 };
            const numFmtsXml = [
                '<numFmt numFmtId="164" formatCode="#,##0.00"/>',
                '<numFmt numFmtId="165" formatCode="&quot;R$&quot; #,##0.00"/>',
                '<numFmt numFmtId="166" formatCode="0.00%"/>',
                '<numFmt numFmtId="167" formatCode="dd/mm/yyyy"/>'
            ];

            const fonts = ['<font><sz val="11"/><name val="Arial"/></font>'];
            const fontMap = new Map([['default', 0]]);
            const getFontIdx = (f) => {
                const name = f?.fontFamily || 'Arial';
                const sz = Number(f?.fontSize) || 11;
                const bold = !!f?.bold;
                const italic = !!f?.italic;
                const underline = !!f?.underline;
                const strike = !!f?.strike;
                const color = normHex(f?.color);
                const key = `${name}|${sz}|${bold}|${italic}|${underline}|${strike}|${color || ''}`;
                if (fontMap.has(key)) return fontMap.get(key);
                let xml = '<font>';
                if (bold) xml += '<b/>';
                if (italic) xml += '<i/>';
                if (underline) xml += '<u/>';
                if (strike) xml += '<strike/>';
                xml += `<sz val="${sz}"/>`;
                if (color) xml += `<color rgb="${color}"/>`;
                xml += `<name val="${escXml(name)}"/></font>`;
                const idx = fonts.length;
                fonts.push(xml);
                fontMap.set(key, idx);
                return idx;
            };

            const fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'];
            const fillMap = new Map([['none', 0], ['gray125', 1]]);
            const getFillIdx = (bg) => {
                const hex = normHex(bg);
                if (!hex || hex === 'FFFFFFFF') return 0;
                if (fillMap.has(hex)) return fillMap.get(hex);
                const idx = fills.length;
                fills.push(`<fill><patternFill patternType="solid"><fgColor rgb="${hex}"/><bgColor indexed="64"/></patternFill></fill>`);
                fillMap.set(hex, idx);
                return idx;
            };

            const borders = ['<border><left/><right/><top/><bottom/><diagonal/></border>'];
            const borderMap = new Map([['none', 0]]);
            const getBorderIdx = (hasBorder) => {
                const key = hasBorder ? 'thin' : 'none';
                if (borderMap.has(key)) return borderMap.get(key);
                const idx = borders.length;
                borders.push('<border><left style="thin"><color rgb="FFCBD5E1"/></left><right style="thin"><color rgb="FFCBD5E1"/></right><top style="thin"><color rgb="FFCBD5E1"/></top><bottom style="thin"><color rgb="FFCBD5E1"/></bottom><diagonal/></border>');
                borderMap.set(key, idx);
                return idx;
            };

            const xfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
            const xfMap = new Map([['0|0|0|0||false', 0]]);
            const getXfIdx = (f) => {
                const nfId = (f?.numberFormat && fmtCodes[f.numberFormat]) ? fmtCodes[f.numberFormat] : 0;
                const fontId = getFontIdx(f);
                const fillId = getFillIdx(f?.bgColor);
                const borderId = getBorderIdx(!!f?.border);
                const align = ['left', 'center', 'right'].includes(f?.align) ? f.align : '';
                const wrap = !!f?.wrap;
                const key = `${nfId}|${fontId}|${fillId}|${borderId}|${align}|${wrap}`;
                if (xfMap.has(key)) return xfMap.get(key);
                let xml = `<xf numFmtId="${nfId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="0"`;
                if (nfId) xml += ' applyNumberFormat="1"';
                if (fontId) xml += ' applyFont="1"';
                if (fillId) xml += ' applyFill="1"';
                if (borderId) xml += ' applyBorder="1"';
                if (align || wrap) {
                    xml += ' applyAlignment="1"><alignment';
                    if (align) xml += ` horizontal="${align}"`;
                    if (wrap) xml += ' wrapText="1"';
                    xml += '/></xf>';
                } else {
                    xml += '/>';
                }
                const idx = xfs.length;
                xfs.push(xml);
                xfMap.set(key, idx);
                return idx;
            };

            let chartSeq = 0;
            let drawingSeq = 0;
            const extraContentTypes = [];

            for (let sIdx = 0; sIdx < (sheetsList || []).length; sIdx++) {
                const sheet = sheetsList[sIdx];
                const sheetPath = `xl/worksheets/sheet${sIdx + 1}.xml`;
                const sheetFile = zip.file(sheetPath);
                if (!sheetFile) continue;

                let sheetXml = await sheetFile.async('string');
                const formats = sheet.formats || {};
                const cellXfLookup = {};
                for (const [cid, fmt] of Object.entries(formats)) {
                    if (fmt && (fmt.bold || fmt.italic || fmt.underline || fmt.strike || fmt.fontSize || fmt.fontFamily || fmt.color || fmt.bgColor || fmt.border || fmt.align || fmt.wrap || fmt.numberFormat)) {
                        cellXfLookup[cid.toUpperCase()] = getXfIdx(fmt);
                    }
                }

                // Patch <c r="A1" ...> with s="<xfIdx>"
                sheetXml = sheetXml.replace(/<c\s+r="([A-Z0-9]+)"([^>]*?)(\/?>)/gi, (full, ref, attrs, close) => {
                    const xf = cellXfLookup[ref.toUpperCase()];
                    if (xf === undefined) return full;
                    const cleanAttrs = attrs.replace(/\s+s="\d+"/g, '');
                    return `<c r="${ref}" s="${xf}"${cleanAttrs}${close}`;
                });

                // Patch rowHeights into <row r="N" ...>
                const rowHeights = sheet.rowHeights || {};
                for (const [rKey, hPx] of Object.entries(rowHeights)) {
                    const rNum = parseInt(rKey, 10) + 1;
                    const htPt = Math.max(10, Math.round(Number(hPx) * 0.75 * 10) / 10);
                    const rowRe = new RegExp(`(<row\\s+r="${rNum}"[^>]*?)(>)`, 'i');
                    if (rowRe.test(sheetXml)) {
                        sheetXml = sheetXml.replace(rowRe, (m, p1, p2) => {
                            const cleaned = p1.replace(/\s+ht="[^"]*"/g, '').replace(/\s+customHeight="[^"]*"/g, '');
                            return `${cleaned} ht="${htPt}" customHeight="1"${p2}`;
                        });
                    }
                }

                // Inject native OOXML charts if sheet.charts is non-empty
                const charts = Array.isArray(sheet.charts) ? sheet.charts : [];
                if (charts.length > 0) {
                    const safeSheetName = (sheet.name || `Planilha${sIdx + 1}`).substring(0, 31);
                    const quotedSheet = `'${safeSheetName.replace(/'/g, "''")}'`;
                    drawingSeq++;
                    const drawingFile = `xl/drawings/drawing${drawingSeq}.xml`;
                    const drawingRelsFile = `xl/drawings/_rels/drawing${drawingSeq}.xml.rels`;
                    const sheetRelsPath = `xl/worksheets/_rels/sheet${sIdx + 1}.xml.rels`;

                    let existingSheetRels = zip.file(sheetRelsPath)
                        ? await zip.file(sheetRelsPath).async('string')
                        : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
                    const drwRelId = `rIdDrw${drawingSeq}`;
                    existingSheetRels = existingSheetRels.replace(
                        '</Relationships>',
                        `<Relationship Id="${drwRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing${drawingSeq}.xml"/></Relationships>`
                    );
                    zip.file(sheetRelsPath, existingSheetRels);

                    if (!sheetXml.includes('<drawing ')) {
                        sheetXml = sheetXml.replace('</worksheet>', `<drawing r:id="${drwRelId}"/></worksheet>`);
                        if (!sheetXml.includes('xmlns:r=')) {
                            sheetXml = sheetXml.replace('<worksheet ', '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ');
                        }
                    }

                    const drwRels = [];
                    const drwAnchors = [];
                    charts.forEach((ch, ci) => {
                        const rangeMatch = String(ch.range || '').trim().match(/^([A-Z]+\d+):([A-Z]+\d+)$/i);
                        if (!rangeMatch) return;
                        const p1 = parseCellRef(rangeMatch[1]);
                        const p2 = parseCellRef(rangeMatch[2]);
                        if (!p1 || !p2) return;
                        const r1 = Math.min(p1.row, p2.row), r2 = Math.max(p1.row, p2.row);
                        const c1 = Math.min(p1.col, p2.col), c2 = Math.max(p1.col, p2.col);

                        chartSeq++;
                        const chartRelId = `rIdCh${chartSeq}`;
                        drwRels.push(`<Relationship Id="${chartRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart${chartSeq}.xml"/>`);

                        const colStart = indexToColName(c1);
                        const catFormula = `${quotedSheet}!$${colStart}$${r1 + 2}:$${colStart}$${r2 + 1}`;
                        const serBlocks = [];
                        const firstValCol = c2 > c1 ? c1 + 1 : c1;
                        for (let c = firstValCol; c <= c2; c++) {
                            const cl = indexToColName(c);
                            const titleRef = `${quotedSheet}!$${cl}$${r1 + 1}`;
                            const valRef = `${quotedSheet}!$${cl}$${r1 + 2}:$${cl}$${r2 + 1}`;
                            serBlocks.push(`<c:ser><c:idx val="${c - firstValCol}"/><c:order val="${c - firstValCol}"/><c:tx><c:strRef><c:f>${escXml(titleRef)}</c:f></c:strRef></c:tx><c:cat><c:strRef><c:f>${escXml(catFormula)}</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>${escXml(valRef)}</c:f></c:numRef></c:val></c:ser>`);
                        }

                        const ct = String(ch.type || 'bar').toLowerCase();
                        let plotXml = '';
                        if (ct === 'line') {
                            plotXml = `<c:lineChart><c:grouping val="standard"/>${serBlocks.join('')}<c:axId val="1"/><c:axId val="2"/></c:lineChart><c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>`;
                        } else if (ct === 'pie' || ct === 'doughnut') {
                            const tag = ct === 'doughnut' ? 'doughnutChart' : 'pieChart';
                            plotXml = `<c:${tag}>${serBlocks.slice(0, 1).join('')}</c:${tag}>`;
                        } else if (ct === 'radar') {
                            plotXml = `<c:radarChart><c:radarStyle val="marker"/>${serBlocks.join('')}<c:axId val="1"/><c:axId val="2"/></c:radarChart><c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>`;
                        } else {
                            plotXml = `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>${serBlocks.join('')}<c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>`;
                        }

                        const chartXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <c:chart>
    <c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${escXml(ch.title || 'Gráfico')}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>
    <c:plotArea><c:layout/>${plotXml}</c:plotArea>
    <c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>
    <c:plotVisOnly val="1"/>
  </c:chart>
</c:chartSpace>`;
                        zip.file(`xl/charts/chart${chartSeq}.xml`, chartXml);
                        extraContentTypes.push(`<Override PartName="/xl/charts/chart${chartSeq}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`);

                        const fromCol = Math.max(c2 + 1, 2) + (ci % 2) * 7;
                        const fromRow = 1 + Math.floor(ci / 2) * 16;
                        drwAnchors.push(`<xdr:twoCellAnchor><xdr:from><xdr:col>${fromCol}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${fromRow}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>${fromCol + 6}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${fromRow + 14}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${chartSeq + 10}" name="Chart ${chartSeq}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="${chartRelId}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`);
                    });

                    if (drwAnchors.length > 0) {
                        zip.file(drawingRelsFile, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${drwRels.join('')}</Relationships>`);
                        zip.file(drawingFile, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${drwAnchors.join('')}</xdr:wsDr>`);
                        extraContentTypes.push(`<Override PartName="/xl/drawings/drawing${drawingSeq}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`);
                    }
                }

                zip.file(sheetPath, sheetXml);
            }

            const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="${numFmtsXml.length}">${numFmtsXml.join('')}</numFmts>
  <fonts count="${fonts.length}">${fonts.join('')}</fonts>
  <fills count="${fills.length}">${fills.join('')}</fills>
  <borders count="${borders.length}">${borders.join('')}</borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`;
            zip.file('xl/styles.xml', stylesXml);

            if (extraContentTypes.length > 0) {
                const ctFile = zip.file('[Content_Types].xml');
                if (ctFile) {
                    let ctXml = await ctFile.async('string');
                    ctXml = ctXml.replace('</Types>', extraContentTypes.join('') + '</Types>');
                    zip.file('[Content_Types].xml', ctXml);
                }
            }

            return await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
        },

        async exportXLSXPro(host) {
            if (typeof global.XLSX === 'undefined') return false;
            const rawName = (document.getElementById('fileName')?.value || 'Pasta1').trim();
            const fileName = rawName.replace(/\.[^/.]+$/, '') + '.xlsx';
            const u8 = await this.exportXLSXBytes(host.getSheets(), global.XLSX, global.JSZip);
            const blob = new Blob([u8], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
            const url = URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.href = url;
            a.download = fileName;
            document.body.appendChild(a);
            a.click();
            a.remove();
            setTimeout(() => URL.revokeObjectURL(url), 1000);
            host.updateStatus(host.getLang() === 'en' ? '💾 .XLSX exported (formulas, styles & charts)' : '💾 .XLSX exportado (fórmulas, estilos e gráficos)');
            return true;
        },

        async inspectAndApplyImportedXlsx(arrayBuffer, sheetsList, JSZipLib) {
            const warnings = [];
            const Zip = JSZipLib || global.JSZip;
            if (!Zip || !arrayBuffer) return { warnings };
            try {
                const zip = await Zip.loadAsync(arrayBuffer);
                const files = Object.keys(zip.files);
                if (files.some(f => /vbaProject\.bin$/i.test(f))) warnings.push('vba');
                if (files.some(f => /xl\/(connections\.xml|queryTables\/)/i.test(f))) warnings.push('powerquery');
                if (files.some(f => /xl\/pivotCache\//i.test(f))) warnings.push('pivot');
                if (files.some(f => /xl\/externalLinks\//i.test(f))) warnings.push('extlinks');
                if (files.some(f => /xl\/charts\//i.test(f))) warnings.push('charts');

                const stylesFile = zip.file('xl/styles.xml');
                if (!stylesFile) return { warnings };
                const stylesXml = await stylesFile.async('string');

                // Parse fonts, fills, borders, cellXfs from xl/styles.xml
                const fontList = [];
                const fontMatches = stylesXml.match(/<fonts[^>]*>([\s\S]*?)<\/fonts>/i);
                if (fontMatches) {
                    const items = fontMatches[1].match(/<font\b[\s\S]*?<\/font>/gi) || [];
                    for (const item of items) {
                        const szM = item.match(/<sz\s+val="([^"]+)"/i);
                        const nmM = item.match(/<name\s+val="([^"]+)"/i);
                        const colM = item.match(/<color\s+rgb="([0-9A-F]{6,8})"/i);
                        fontList.push({
                            bold: /<b(?:\s+val="(?:1|true)")?\s*\/>/i.test(item),
                            italic: /<i(?:\s+val="(?:1|true)")?\s*\/>/i.test(item),
                            underline: /<u\b/i.test(item),
                            strike: /<strike\b/i.test(item),
                            fontSize: szM ? Number(szM[1]) : undefined,
                            fontFamily: nmM ? nmM[1] : undefined,
                            color: colM ? '#' + colM[1].slice(-6) : undefined
                        });
                    }
                }
                const fillList = [];
                const fillMatches = stylesXml.match(/<fills[^>]*>([\s\S]*?)<\/fills>/i);
                if (fillMatches) {
                    const items = fillMatches[1].match(/<fill\b[\s\S]*?<\/fill>/gi) || [];
                    for (const item of items) {
                        const fgM = item.match(/<fgColor\s+rgb="([0-9A-F]{6,8})"/i);
                        const solid = /patternType="solid"/i.test(item);
                        fillList.push(solid && fgM ? '#' + fgM[1].slice(-6) : null);
                    }
                }
                const borderList = [];
                const borderMatches = stylesXml.match(/<borders[^>]*>([\s\S]*?)<\/borders>/i);
                if (borderMatches) {
                    const items = borderMatches[1].match(/<border\b[\s\S]*?<\/border>/gi) || [];
                    for (const item of items) {
                        borderList.push(/style="[^"]+"/i.test(item));
                    }
                }
                const xfList = [];
                const xfsMatches = stylesXml.match(/<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/i);
                if (xfsMatches) {
                    const items = xfsMatches[1].match(/<xf\b(?:[^>"']|"[^"]*"|'[^']*')*?(?:\/>|>[\s\S]*?<\/xf>)/gi) || [];
                    for (const item of items) {
                        const nfM = item.match(/numFmtId="(\d+)"/i);
                        const fM = item.match(/fontId="(\d+)"/i);
                        const flM = item.match(/fillId="(\d+)"/i);
                        const bM = item.match(/borderId="(\d+)"/i);
                        const alM = item.match(/horizontal="(left|center|right)"/i);
                        const wrM = /wrapText="(?:1|true)"/i.test(item);
                        const nfId = nfM ? Number(nfM[1]) : 0;
                        const nfMap = { 164: 'number', 165: 'currency', 166: 'percent', 167: 'date', 14: 'date' };
                        xfList.push({
                            numberFormat: nfMap[nfId] || undefined,
                            font: fM ? fontList[Number(fM[1])] : null,
                            bgColor: flM ? fillList[Number(flM[1])] : null,
                            border: bM ? borderList[Number(bM[1])] : false,
                            align: alM ? alM[1] : undefined,
                            wrap: wrM
                        });
                    }
                }

                for (let sIdx = 0; sIdx < sheetsList.length; sIdx++) {
                    const sheet = sheetsList[sIdx];
                    const sf = zip.file(`xl/worksheets/sheet${sIdx + 1}.xml`);
                    if (!sf) continue;
                    const sXml = await sf.async('string');

                    // Restore cell styles
                    const cellRe = /<c\s+([^>]*?)>/gi;
                    let m;
                    while ((m = cellRe.exec(sXml)) !== null) {
                        const attrs = m[1];
                        const rM = attrs.match(/\br="([A-Z]+\d+)"/i);
                        const sM = attrs.match(/\bs="(\d+)"/i);
                        if (!rM || !sM) continue;
                        const xf = xfList[Number(sM[1])];
                        if (!xf) continue;
                        const cid = rM[1].toUpperCase();
                        const fmt = {};
                        if (xf.font) {
                            if (xf.font.bold) fmt.bold = true;
                            if (xf.font.italic) fmt.italic = true;
                            if (xf.font.underline) fmt.underline = true;
                            if (xf.font.strike) fmt.strike = true;
                            if (xf.font.fontSize && xf.font.fontSize !== 11) fmt.fontSize = xf.font.fontSize;
                            if (xf.font.fontFamily && xf.font.fontFamily !== 'Arial') fmt.fontFamily = xf.font.fontFamily;
                            if (xf.font.color) fmt.color = xf.font.color;
                        }
                        if (xf.bgColor) fmt.bgColor = xf.bgColor;
                        if (xf.border) fmt.border = true;
                        if (xf.align) fmt.align = xf.align;
                        if (xf.wrap) fmt.wrap = true;
                        if (xf.numberFormat) fmt.numberFormat = xf.numberFormat;
                        if (Object.keys(fmt).length > 0) {
                            sheet.formats[cid] = { ...(sheet.formats[cid] || {}), ...fmt };
                        }
                    }

                    // Restore rowHeights
                    const rowRe = /<row\s+([^>]*?)>/gi;
                    while ((m = rowRe.exec(sXml)) !== null) {
                        const attrs = m[1];
                        const rM = attrs.match(/\br="(\d+)"/i);
                        const htM = attrs.match(/\bht="([0-9.]+)"/i);
                        if (rM && htM) {
                            sheet.rowHeights[parseInt(rM[1], 10) - 1] = Math.round(parseFloat(htM[1]) / 0.75);
                        }
                    }
                }
            } catch (_) {}
            return { warnings };
        },

        applyFormulaWithSpill(sheet, anchorCellId, formula, evalResult, formatFn) {
            const upAnchor = String(anchorCellId || '').toUpperCase();
            if (!sheet || !sheet.data) return { spilled: [] };

            // Clear any previous spill cells owned by this anchor
            for (const [cid, cObj] of Object.entries(sheet.data)) {
                if (cObj && cObj.spillSource === upAnchor && cid !== upAnchor) {
                    delete sheet.data[cid];
                }
            }

            if (evalResult && evalResult.isRange2D && Array.isArray(evalResult.rows)) {
                const origin = parseCellRef(upAnchor);
                if (!origin) return { spilled: [] };
                const rows = evalResult.rows;
                const targets = [];
                let blocked = false;
                for (let r = 0; r < rows.length; r++) {
                    for (let c = 0; c < rows[r].length; c++) {
                        if (r === 0 && c === 0) continue;
                        const tid = indexToColName(origin.col + c) + (origin.row + r + 1);
                        const existing = sheet.data[tid];
                        if (existing && (existing.value !== '' || existing.formula) && existing.spillSource !== upAnchor) {
                            blocked = true;
                            break;
                        }
                        targets.push({ cid: tid, val: rows[r][c] });
                    }
                    if (blocked) break;
                }
                if (blocked) {
                    sheet.data[upAnchor] = {
                        formula,
                        value: '#SPILL!',
                        display: '#SPILL!'
                    };
                    return { spilled: [], error: '#SPILL!' };
                }
                const firstVal = rows[0] ? (rows[0][0] ?? '') : '';
                sheet.data[upAnchor] = {
                    formula,
                    value: firstVal,
                    display: formatFn ? formatFn(firstVal, sheet.formats?.[upAnchor]?.numberFormat) : String(firstVal)
                };
                for (const t of targets) {
                    sheet.data[t.cid] = {
                        value: t.val,
                        display: formatFn ? formatFn(t.val, sheet.formats?.[t.cid]?.numberFormat) : String(t.val),
                        spillSource: upAnchor
                    };
                }
                return { spilled: targets.map(t => t.cid) };
            }

            sheet.data[upAnchor] = {
                formula,
                value: evalResult,
                display: formatFn ? formatFn(evalResult, sheet.formats?.[upAnchor]?.numberFormat) : String(evalResult ?? '')
            };
            return { spilled: [] };
        },

        getSelectedBounds(host) {
            const sr = host.getSelectedRange();
            const sc = host.getSelectedCell();
            if (sr && sr.start && sr.end) {
                const r1 = parseInt(sr.start.dataset.row, 10), c1 = parseInt(sr.start.dataset.col, 10);
                const r2 = parseInt(sr.end.dataset.row, 10), c2 = parseInt(sr.end.dataset.col, 10);
                return { rMin: Math.min(r1, r2), rMax: Math.max(r1, r2), cMin: Math.min(c1, c2), cMax: Math.max(c1, c2) };
            }
            if (sc) {
                const r = parseInt(sc.dataset.row, 10), c = parseInt(sc.dataset.col, 10);
                return { rMin: r, rMax: r, cMin: c, cMax: c };
            }
            return null;
        },

        toggleMergeSelected(host) {
            const b = this.getSelectedBounds(host);
            if (!b) return;
            const sheets = host.getSheets();
            const sheet = sheets[host.getCurrentSheetIdx()];
            if (!Array.isArray(sheet.merges)) sheet.merges = [];

            const existingIdx = sheet.merges.findIndex(m => m.s.r === b.rMin && m.s.c === b.cMin);
            if (existingIdx >= 0) {
                host.saveUndo();
                sheet.merges.splice(existingIdx, 1);
                host.createCells();
                host.updateStatus(host.getLang() === 'en' ? 'Cells unmerged' : 'Mesclagem removida');
                return;
            }
            if (b.rMin === b.rMax && b.cMin === b.cMax) return;
            host.saveUndo();
            // Remove overlapping merges
            sheet.merges = sheet.merges.filter(m => m.e.r < b.rMin || m.s.r > b.rMax || m.e.c < b.cMin || m.s.c > b.cMax);
            sheet.merges.push({ s: { r: b.rMin, c: b.cMin }, e: { r: b.rMax, c: b.cMax } });
            const topId = indexToColName(b.cMin) + (b.rMin + 1);
            if (!sheet.formats[topId]) sheet.formats[topId] = {};
            if (!sheet.formats[topId].textAlign) sheet.formats[topId].textAlign = 'center';
            host.createCells();
            host.updateStatus(host.getLang() === 'en' ? 'Merged & Centered' : 'Células mescladas e centralizadas');
        },

        applyMergesToDom(sheet) {
            const merges = sheet.merges || [];
            if (!merges.length) return;
            for (const m of merges) {
                for (let r = m.s.r; r <= m.e.r; r++) {
                    for (let c = m.s.c; c <= m.e.c; c++) {
                        const id = indexToColName(c) + (r + 1);
                        const td = document.querySelector(`.cell[data-id="${id}"]`);
                        if (!td) continue;
                        if (r === m.s.r && c === m.s.c) {
                            td.rowSpan = (m.e.r - m.s.r) + 1;
                            td.colSpan = (m.e.c - m.s.c) + 1;
                            td.style.verticalAlign = 'middle';
                        } else {
                            td.style.display = 'none';
                            td.dataset.mergedHidden = '1';
                        }
                    }
                }
            }
        },

        toggleWrapSelected(host) {
            const b = this.getSelectedBounds(host);
            if (!b) return;
            host.saveUndo();
            const sheet = host.getSheets()[host.getCurrentSheetIdx()];
            for (let r = b.rMin; r <= b.rMax; r++) {
                for (let c = b.cMin; c <= b.cMax; c++) {
                    const id = indexToColName(c) + (r + 1);
                    if (!sheet.formats[id]) sheet.formats[id] = {};
                    sheet.formats[id].wrapText = !sheet.formats[id].wrapText;
                    const td = document.querySelector(`.cell[data-id="${id}"]`);
                    if (td) host.applyFormatToCell(td, sheet.formats[id]);
                }
            }
            host.updateStatus(host.getLang() === 'en' ? 'Wrap Text toggled' : 'Quebra de texto alternada');
        },

        applyExtendedCellFormat(cell, format) {
            if (!cell || !format) return;
            if (format.wrapText) {
                cell.style.whiteSpace = 'pre-wrap';
                cell.style.wordBreak = 'break-word';
            } else {
                cell.style.whiteSpace = 'nowrap';
                cell.style.wordBreak = '';
            }
            if (format.borderTop) cell.style.borderTop = format.borderTop;
            if (format.borderRight) cell.style.borderRight = format.borderRight;
            if (format.borderBottom) cell.style.borderBottom = format.borderBottom;
            if (format.borderLeft) cell.style.borderLeft = format.borderLeft;
            if (format.borderStyle === 'none') {
                cell.style.border = '';
                cell.style.borderTop = '';
                cell.style.borderRight = '';
                cell.style.borderBottom = '';
                cell.style.borderLeft = '';
            }
        },

        openBordersMenu(host) {
            const b = this.getSelectedBounds(host);
            if (!b) return;
            const isEn = host.getLang() === 'en';
            this._openCustomModal(isEn ? '🔲 Cell Borders' : '🔲 Bordas da Seleção', `
                <div class="grid grid-cols-2 gap-2 text-xs">
                    <button type="button" onclick="ExcelPro._applyBorderPreset('all')" class="p-2.5 border rounded-lg hover:bg-emerald-50 font-semibold text-left cursor-pointer">⊞ ${isEn ? 'All Borders' : 'Todas as Bordas'}</button>
                    <button type="button" onclick="ExcelPro._applyBorderPreset('outer')" class="p-2.5 border rounded-lg hover:bg-emerald-50 font-semibold text-left cursor-pointer">▢ ${isEn ? 'Outer Box Border' : 'Borda Externa'}</button>
                    <button type="button" onclick="ExcelPro._applyBorderPreset('bottom')" class="p-2.5 border rounded-lg hover:bg-emerald-50 font-semibold text-left cursor-pointer">▁ ${isEn ? 'Bottom Border' : 'Borda Inferior'}</button>
                    <button type="button" onclick="ExcelPro._applyBorderPreset('doubleBottom')" class="p-2.5 border rounded-lg hover:bg-emerald-50 font-semibold text-left cursor-pointer">═ ${isEn ? 'Double Bottom' : 'Borda Dupla Inferior'}</button>
                    <button type="button" onclick="ExcelPro._applyBorderPreset('none')" class="col-span-2 p-2.5 border border-rose-200 text-rose-700 rounded-lg hover:bg-rose-50 font-semibold cursor-pointer">✕ ${isEn ? 'Clear Borders' : 'Limpar Bordas'}</button>
                </div>
            `);
            this._lastHost = host;
        },

        _applyBorderPreset(preset) {
            const host = this._lastHost;
            if (!host) return;
            const b = this.getSelectedBounds(host);
            if (!b) return;
            host.saveUndo();
            const sheet = host.getSheets()[host.getCurrentSheetIdx()];
            for (let r = b.rMin; r <= b.rMax; r++) {
                for (let c = b.cMin; c <= b.cMax; c++) {
                    const id = indexToColName(c) + (r + 1);
                    if (!sheet.formats[id]) sheet.formats[id] = {};
                    const f = sheet.formats[id];
                    delete f.border; delete f.borderTop; delete f.borderRight; delete f.borderBottom; delete f.borderLeft; delete f.borderStyle;
                    if (preset === 'all') {
                        f.border = true;
                    } else if (preset === 'outer') {
                        if (r === b.rMin) f.borderTop = '2px solid #111827';
                        if (r === b.rMax) f.borderBottom = '2px solid #111827';
                        if (c === b.cMin) f.borderLeft = '2px solid #111827';
                        if (c === b.cMax) f.borderRight = '2px solid #111827';
                    } else if (preset === 'bottom') {
                        if (r === b.rMax) f.borderBottom = '2px solid #111827';
                    } else if (preset === 'doubleBottom') {
                        if (r === b.rMax) f.borderBottom = '4px double #111827';
                    } else {
                        f.borderStyle = 'none';
                    }
                }
            }
            host.createCells();
            host.closeModal();
        },

        // ==================== Data Validation (Dropdown Lists & Rules) ====================
        openValidationModal(host) {
            const b = this.getSelectedBounds(host);
            if (!b) return;
            this._lastHost = host;
            const isEn = host.getLang() === 'en';
            const rangeStr = `${indexToColName(b.cMin)}${b.rMin + 1}:${indexToColName(b.cMax)}${b.rMax + 1}`;
            this._openCustomModal(isEn ? '☑️ Data Validation' : '☑️ Validação de Dados', `
                <div class="space-y-3 text-xs">
                    <div><label class="font-bold block mb-1">${isEn ? 'Range' : 'Intervalo'}:</label><input id="epValRange" value="${rangeStr}" class="w-full border rounded p-2"></div>
                    <div>
                        <label class="font-bold block mb-1">${isEn ? 'Allow' : 'Critério'}:</label>
                        <select id="epValType" class="w-full border rounded p-2" onchange="ExcelPro._toggleValFields(this.value)">
                            <option value="list">${isEn ? 'Dropdown List (comma/semicolon separated or range)' : 'Lista Suspensa (itens ou intervalo)'}</option>
                            <option value="number">${isEn ? 'Number Range (Min - Max)' : 'Número Decimal (Mínimo - Máximo)'}</option>
                            <option value="clear">${isEn ? 'Clear Validation' : 'Remover Validação'}</option>
                        </select>
                    </div>
                    <div id="epValListBox"><label class="font-bold block mb-1">${isEn ? 'List Values (e.g. Pending, Approved, Rejected or G1:G5)' : 'Valores da Lista (ex: Pendente, Aprovado, Recusado ou G1:G5)'}:</label><input id="epValList" placeholder="Pendente, Pago, Cancelado" class="w-full border rounded p-2"></div>
                    <div id="epValNumBox" class="hidden grid-cols-2 gap-2">
                        <div><label class="font-bold block mb-1">${isEn ? 'Min' : 'Mínimo'}:</label><input id="epValMin" type="number" class="w-full border rounded p-2"></div>
                        <div><label class="font-bold block mb-1">${isEn ? 'Max' : 'Máximo'}:</label><input id="epValMax" type="number" class="w-full border rounded p-2"></div>
                    </div>
                    <div class="flex justify-end gap-2 pt-2 border-t">
                        <button type="button" onclick="closeModal()" class="px-3 py-1.5 border rounded">${isEn ? 'Cancel' : 'Cancelar'}</button>
                        <button type="button" onclick="ExcelPro._saveValidation()" class="px-4 py-1.5 bg-emerald-700 text-white rounded font-bold cursor-pointer">${isEn ? 'Apply' : 'Aplicar'}</button>
                    </div>
                </div>
            `);
        },

        _toggleValFields(t) {
            const lb = document.getElementById('epValListBox');
            const nb = document.getElementById('epValNumBox');
            if (lb) lb.classList.toggle('hidden', t !== 'list');
            if (nb) { nb.classList.toggle('hidden', t !== 'number'); if (t === 'number') nb.classList.add('grid'); }
        },

        _saveValidation() {
            const host = this._lastHost;
            if (!host) return;
            const range = (document.getElementById('epValRange')?.value || '').trim();
            const type = document.getElementById('epValType')?.value || 'list';
            const [s, e] = range.split(':');
            const p1 = parseCellRef(s), p2 = parseCellRef(e || s);
            if (!p1 || !p2) return;
            const sheet = host.getSheets()[host.getCurrentSheetIdx()];
            if (!sheet.validations) sheet.validations = {};

            for (let r = Math.min(p1.row, p2.row); r <= Math.max(p1.row, p2.row); r++) {
                for (let c = Math.min(p1.col, p2.col); c <= Math.max(p1.col, p2.col); c++) {
                    const id = indexToColName(c) + (r + 1);
                    if (type === 'clear') delete sheet.validations[id];
                    else if (type === 'list') {
                        const raw = (document.getElementById('epValList')?.value || '').trim();
                        sheet.validations[id] = { type: 'list', source: raw };
                    } else if (type === 'number') {
                        sheet.validations[id] = {
                            type: 'number',
                            min: parseFloat(document.getElementById('epValMin')?.value),
                            max: parseFloat(document.getElementById('epValMax')?.value)
                        };
                    }
                }
            }
            host.closeModal();
            this.renderValidationWidgets(host);
            host.updateStatus(host.getLang() === 'en' ? 'Data validation applied' : 'Validação de dados aplicada');
        },

        getValidationOptions(sheet, rule) {
            if (!rule || rule.type !== 'list') return [];
            const src = String(rule.source || '').trim();
            if (/^[A-Z]+\d+:[A-Z]+\d+$/i.test(src)) {
                const [s, e] = src.split(':');
                const p1 = parseCellRef(s), p2 = parseCellRef(e);
                const opts = [];
                if (p1 && p2) {
                    for (let r = Math.min(p1.row, p2.row); r <= Math.max(p1.row, p2.row); r++) {
                        for (let c = Math.min(p1.col, p2.col); c <= Math.max(p1.col, p2.col); c++) {
                            const val = sheet.data?.[indexToColName(c) + (r + 1)]?.value;
                            if (val !== undefined && val !== '') opts.push(String(val));
                        }
                    }
                }
                return opts;
            }
            return src.split(/[,;]/).map(x => x.trim()).filter(Boolean);
        },

        renderValidationWidgets(host) {
            const sheet = host.getSheets()[host.getCurrentSheetIdx()];
            const vals = sheet.validations || {};
            document.querySelectorAll('.ep-val-btn').forEach(b => b.remove());
            for (const [cellId, rule] of Object.entries(vals)) {
                if (rule.type !== 'list') continue;
                const td = document.querySelector(`.cell[data-id="${cellId}"]`);
                if (!td) continue;
                if (!td.classList.contains('frozen-col')) td.style.position = 'relative';
                const btn = document.createElement('button');
                btn.type = 'button';
                btn.className = 'ep-val-btn no-print';
                btn.textContent = '▾';
                btn.style.cssText = 'position:absolute;right:1px;top:1px;bottom:1px;width:16px;background:#e2e8f0;color:#0f172a;font-size:10px;border:none;border-radius:2px;cursor:pointer;z-index:5;';
                btn.onmousedown = (ev) => {
                    ev.preventDefault();
                    ev.stopPropagation();
                    this._openCellValidationDropdown(host, td, cellId, rule);
                };
                td.appendChild(btn);
            }
        },

        _openCellValidationDropdown(host, td, cellId, rule) {
            document.querySelectorAll('.ep-val-popup').forEach(el => el.remove());
            const sheet = host.getSheets()[host.getCurrentSheetIdx()];
            const opts = this.getValidationOptions(sheet, rule);
            if (!opts.length) return;
            const rect = td.getBoundingClientRect();
            const menu = document.createElement('div');
            menu.className = 'ep-val-popup no-print';
            menu.style.cssText = `position:fixed;left:${rect.left}px;top:${rect.bottom + 2}px;min-width:${Math.max(120, rect.width)}px;background:#fff;border:1px solid #cbd5e1;border-radius:6px;box-shadow:0 8px 24px rgba(0,0,0,0.18);z-index:999;max-height:180px;overflow:auto;color:#0f172a;`;
            opts.forEach(opt => {
                const item = document.createElement('div');
                item.textContent = opt;
                item.style.cssText = 'padding:6px 10px;font-size:12px;cursor:pointer;';
                item.onmouseenter = () => item.style.background = '#ecfdf5';
                item.onmouseleave = () => item.style.background = '';
                item.onmousedown = (ev) => {
                    ev.preventDefault();
                    host.saveUndo();
                    sheet.data[cellId] = { value: opt, display: opt };
                    const fillHandle = td.querySelector('.fill-handle');
                    td.textContent = opt;
                    if (fillHandle) td.appendChild(fillHandle);
                    this.renderValidationWidgets(host);
                    host.updateDependentCells();
                    menu.remove();
                };
                menu.appendChild(item);
            });
            document.body.appendChild(menu);
            setTimeout(() => document.addEventListener('mousedown', () => menu.remove(), { once: true }), 10);
        },

        validateCellInput(sheet, cellId, rawVal) {
            const rule = sheet.validations && sheet.validations[cellId];
            if (!rule || rawVal === '') return true;
            if (rule.type === 'number') {
                const n = parseNumber(rawVal);
                if (isNaN(n)) return 'Valor deve ser numérico.';
                if (!isNaN(rule.min) && n < rule.min) return `Valor deve ser >= ${rule.min}.`;
                if (!isNaN(rule.max) && n > rule.max) return `Valor deve ser <= ${rule.max}.`;
            } else if (rule.type === 'list') {
                const opts = this.getValidationOptions(sheet, rule);
                if (opts.length && !opts.includes(String(rawVal))) {
                    return `Valor deve pertencer à lista: ${opts.join(', ')}`;
                }
            }
            return true;
        },

        // ==================== Pivot Table Engine ====================
        buildPivotTable(sheet, rangeStr, { rowCol, colCol = null, valCol, agg = 'SUM' } = {}) {
            const [s, e] = rangeStr.split(':');
            const p1 = parseCellRef(s), p2 = parseCellRef(e);
            if (!p1 || !p2) return null;
            const rMin = Math.min(p1.row, p2.row), rMax = Math.max(p1.row, p2.row);
            const cMin = Math.min(p1.col, p2.col), cMax = Math.max(p1.col, p2.col);
            const headers = {};
            for (let c = cMin; c <= cMax; c++) {
                headers[c] = String(sheet.data?.[indexToColName(c) + (rMin + 1)]?.value || indexToColName(c));
            }
            const rowSet = new Set();
            const colSet = new Set();
            const buckets = new Map();
            for (let r = rMin + 1; r <= rMax; r++) {
                const rv = String(sheet.data?.[indexToColName(rowCol) + (r + 1)]?.value ?? '').trim() || '(Vazio)';
                const cv = colCol !== null ? (String(sheet.data?.[indexToColName(colCol) + (r + 1)]?.value ?? '').trim() || '(Vazio)') : agg;
                const vv = sheet.data?.[indexToColName(valCol) + (r + 1)]?.value;
                const vn = parseNumber(vv);
                rowSet.add(rv);
                colSet.add(cv);
                const k = `${rv}|||${cv}`;
                if (!buckets.has(k)) buckets.set(k, []);
                if (!isNaN(vn)) buckets.get(k).push(vn);
                else if (agg === 'COUNT' && vv !== undefined && vv !== '') buckets.get(k).push(1);
            }
            const computeAgg = (arr) => {
                if (!arr || !arr.length) return 0;
                if (agg === 'COUNT') return arr.length;
                if (agg === 'MAX') return Math.max(...arr);
                if (agg === 'MIN') return Math.min(...arr);
                const sum = arr.reduce((a, b) => a + b, 0);
                return agg === 'AVERAGE' ? sum / arr.length : sum;
            };
            const rowKeys = Array.from(rowSet);
            const colKeys = Array.from(colSet);
            const tableRows = [[headers[rowCol] || 'Linha', ...colKeys, 'Total Geral']];
            const colTotals = colKeys.map(() => []);
            for (const rk of rowKeys) {
                const rowOut = [rk];
                const allRowNums = [];
                colKeys.forEach((ck, ci) => {
                    const arr = buckets.get(`${rk}|||${ck}`) || [];
                    allRowNums.push(...arr);
                    colTotals[ci].push(...arr);
                    rowOut.push(Number(computeAgg(arr).toFixed(2)));
                });
                rowOut.push(Number(computeAgg(allRowNums).toFixed(2)));
                tableRows.push(rowOut);
            }
            const grandAll = colTotals.flat();
            tableRows.push(['Total Geral', ...colTotals.map(a => Number(computeAgg(a).toFixed(2))), Number(computeAgg(grandAll).toFixed(2))]);
            return tableRows;
        },

        openPivotModal(host) {
            this._lastHost = host;
            const sheet = host.getSheets()[host.getCurrentSheetIdx()];
            const b = this.getSelectedBounds(host);
            let range = 'A1:D10';
            if (b && (b.rMax > b.rMin || b.cMax > b.cMin)) {
                range = `${indexToColName(b.cMin)}${b.rMin + 1}:${indexToColName(b.cMax)}${b.rMax + 1}`;
            }
            const cols = [];
            for (let c = 0; c < 12; c++) {
                const h = sheet.data?.[indexToColName(c) + '1']?.value;
                if (h) cols.push({ c, label: `${indexToColName(c)} — ${h}` });
            }
            if (!cols.length) cols.push({ c: 0, label: 'A' }, { c: 1, label: 'B' }, { c: 2, label: 'C' });
            const optsHtml = cols.map(x => `<option value="${x.c}">${x.label}</option>`).join('');
            const isEn = host.getLang() === 'en';
            this._openCustomModal(isEn ? '🧮 Insert Pivot Table' : '🧮 Tabela Dinâmica (Pivot Table)', `
                <div class="space-y-3 text-xs">
                    <div><label class="font-bold block mb-1">${isEn ? 'Source Range' : 'Intervalo de Origem'}:</label><input id="epPivotRange" value="${range}" class="w-full border rounded p-2"></div>
                    <div class="grid grid-cols-2 gap-2">
                        <div><label class="font-bold block mb-1">${isEn ? 'Row Field' : 'Campo de Linha'}:</label><select id="epPivotRow" class="w-full border rounded p-2">${optsHtml}</select></div>
                        <div><label class="font-bold block mb-1">${isEn ? 'Column Field (optional)' : 'Campo de Coluna (opcional)'}:</label><select id="epPivotCol" class="w-full border rounded p-2"><option value="">(${isEn ? 'None' : 'Nenhum'})</option>${optsHtml}</select></div>
                    </div>
                    <div class="grid grid-cols-2 gap-2">
                        <div><label class="font-bold block mb-1">${isEn ? 'Values Field' : 'Campo de Valores'}:</label><select id="epPivotVal" class="w-full border rounded p-2">${optsHtml}</select></div>
                        <div><label class="font-bold block mb-1">${isEn ? 'Summarize By' : 'Função'}:</label>
                            <select id="epPivotAgg" class="w-full border rounded p-2">
                                <option value="SUM">${isEn ? 'Sum' : 'Soma (SUM)'}</option>
                                <option value="AVERAGE">${isEn ? 'Average' : 'Média (AVERAGE)'}</option>
                                <option value="COUNT">${isEn ? 'Count' : 'Contagem (COUNT)'}</option>
                                <option value="MAX">${isEn ? 'Max' : 'Máximo (MAX)'}</option>
                                <option value="MIN">${isEn ? 'Min' : 'Mínimo (MIN)'}</option>
                            </select>
                        </div>
                    </div>
                    <div class="flex justify-end gap-2 pt-2 border-t">
                        <button type="button" onclick="closeModal()" class="px-3 py-1.5 border rounded">${isEn ? 'Cancel' : 'Cancelar'}</button>
                        <button type="button" onclick="ExcelPro._createPivotSheet()" class="px-4 py-1.5 bg-emerald-700 text-white rounded font-bold cursor-pointer">${isEn ? 'Create Pivot Sheet' : 'Gerar Tabela Dinâmica'}</button>
                    </div>
                </div>
            `);
        },

        _createPivotSheet() {
            const host = this._lastHost;
            if (!host) return;
            const sheet = host.getSheets()[host.getCurrentSheetIdx()];
            const rangeStr = (document.getElementById('epPivotRange')?.value || 'A1:D10').trim();
            const rowCol = parseInt(document.getElementById('epPivotRow')?.value, 10) || 0;
            const rawCol = document.getElementById('epPivotCol')?.value;
            const colCol = rawCol === '' ? null : parseInt(rawCol, 10);
            const valCol = parseInt(document.getElementById('epPivotVal')?.value, 10) || 0;
            const agg = document.getElementById('epPivotAgg')?.value || 'SUM';

            const rows = this.buildPivotTable(sheet, rangeStr, { rowCol, colCol, valCol, agg });
            if (!rows) return;
            const sheets = host.getSheets();
            const newSheet = {
                name: 'Dinamica_' + (sheets.length + 1),
                data: {},
                formats: {},
                comments: {},
                colWidths: { 0: 160 },
                rowHeights: {},
                hiddenRows: new Set(),
                hiddenCols: new Set(),
                frozenRow: 1,
                frozenCol: 0,
                conditionalFormats: [],
                filters: {},
                merges: [],
                validations: {},
                charts: []
            };
            rows.forEach((rArr, ri) => {
                rArr.forEach((v, ci) => {
                    const id = indexToColName(ci) + (ri + 1);
                    newSheet.data[id] = { value: v, display: String(v) };
                    if (ri === 0 || ri === rows.length - 1) {
                        newSheet.formats[id] = {
                            bold: true,
                            backgroundColor: ri === 0 ? '#065f46' : '#d1fae5',
                            color: ri === 0 ? '#ffffff' : '#064e3b',
                            border: true
                        };
                    }
                });
            });
            sheets.push(newSheet);
            host.setCurrentSheetIdx(sheets.length - 1);
            host.renderSheetTabs();
            host.createHeaders();
            host.createCells();
            host.closeModal();
            host.updateStatus(host.getLang() === 'en' ? 'Pivot table generated!' : 'Tabela Dinâmica gerada!');
        },

        // ==================== Remove Duplicates & Text-to-Columns ====================
        removeDuplicates(host) {
            const b = this.getSelectedBounds(host);
            if (!b) return;
            host.saveUndo();
            const sheet = host.getSheets()[host.getCurrentSheetIdx()];
            const seen = new Set();
            const keptRows = [];
            let removed = 0;
            for (let r = b.rMin; r <= b.rMax; r++) {
                const rowVals = [];
                for (let c = b.cMin; c <= b.cMax; c++) {
                    const id = indexToColName(c) + (r + 1);
                    rowVals.push(sheet.data[id] ? { ...sheet.data[id] } : null);
                }
                const sig = rowVals.map(x => String(x?.value ?? '')).join('\u0001');
                if (seen.has(sig) && sig.replace(/\u0001/g, '') !== '') {
                    removed++;
                } else {
                    seen.add(sig);
                    keptRows.push(rowVals);
                }
            }
            for (let r = b.rMin; r <= b.rMax; r++) {
                const idx = r - b.rMin;
                for (let c = b.cMin; c <= b.cMax; c++) {
                    const id = indexToColName(c) + (r + 1);
                    const v = keptRows[idx] ? keptRows[idx][c - b.cMin] : null;
                    if (v) sheet.data[id] = v; else delete sheet.data[id];
                }
            }
            host.createCells();
            host.updateStatus(host.getLang() === 'en' ? `Removed ${removed} duplicate row(s)` : `${removed} linha(s) duplicada(s) removida(s)`);
        },

        openTextToColsModal(host) {
            this._lastHost = host;
            const isEn = host.getLang() === 'en';
            this._openCustomModal(isEn ? '↔️ Text to Columns' : '↔️ Texto para Colunas', `
                <div class="space-y-3 text-xs">
                    <div>
                        <label class="font-bold block mb-1">${isEn ? 'Delimiter' : 'Separador'}:</label>
                        <select id="epSplitDelim" class="w-full border rounded p-2">
                            <option value=";">${isEn ? 'Semicolon (;)' : 'Ponto e vírgula (;)'}</option>
                            <option value=",">${isEn ? 'Comma (,)' : 'Vírgula (,)'}</option>
                            <option value="|">Pipe (|)</option>
                            <option value=" ">${isEn ? 'Space' : 'Espaço'}</option>
                        </select>
                    </div>
                    <div class="flex justify-end gap-2 pt-2 border-t">
                        <button type="button" onclick="closeModal()" class="px-3 py-1.5 border rounded">${isEn ? 'Cancel' : 'Cancelar'}</button>
                        <button type="button" onclick="ExcelPro._runTextToCols()" class="px-4 py-1.5 bg-emerald-700 text-white rounded font-bold cursor-pointer">${isEn ? 'Split Columns' : 'Dividir Colunas'}</button>
                    </div>
                </div>
            `);
        },

        _runTextToCols() {
            const host = this._lastHost;
            if (!host) return;
            const b = this.getSelectedBounds(host);
            if (!b) return;
            const delim = document.getElementById('epSplitDelim')?.value || ';';
            host.saveUndo();
            const sheet = host.getSheets()[host.getCurrentSheetIdx()];
            for (let r = b.rMin; r <= b.rMax; r++) {
                const raw = String(sheet.data?.[indexToColName(b.cMin) + (r + 1)]?.value ?? '');
                if (!raw) continue;
                const parts = raw.split(delim);
                parts.forEach((part, offset) => {
                    const tid = indexToColName(b.cMin + offset) + (r + 1);
                    const trimmed = part.trim();
                    sheet.data[tid] = { value: trimmed, display: trimmed };
                });
            }
            host.closeModal();
            host.createCells();
            host.updateStatus(host.getLang() === 'en' ? 'Text split into columns' : 'Texto dividido em colunas');
        },

        // ==================== Embedded Floating Charts ====================
        insertFloatingChartFromModal(host) {
            const range = document.getElementById('chartRange')?.value?.trim() || 'A1:B5';
            const type = document.getElementById('chartType')?.value || 'bar';
            const title = document.getElementById('chartTitle')?.value?.trim() || 'Gráfico';
            const sheet = host.getSheets()[host.getCurrentSheetIdx()];
            if (!Array.isArray(sheet.charts)) sheet.charts = [];
            sheet.charts.push({
                id: 'ch_' + Date.now(),
                range, type, title,
                x: 240 + (sheet.charts.length * 24),
                y: 80 + (sheet.charts.length * 24),
                w: 380, h: 250
            });
            host.closeModal();
            this.renderFloatingCharts(host);
            host.updateStatus(host.getLang() === 'en' ? 'Embedded chart inserted!' : 'Gráfico inserido na planilha!');
        },

        renderFloatingCharts(host) {
            const container = document.getElementById('spreadsheetContainer');
            if (!container) return;
            container.style.position = 'relative';
            container.querySelectorAll('.ep-floating-chart').forEach(el => el.remove());
            const sheet = host.getSheets()[host.getCurrentSheetIdx()];
            const charts = sheet.charts || [];
            charts.forEach(ch => {
                const extracted = host.extractChartData(ch.range);
                if (!extracted.labels.length || !extracted.datasets.length) return;
                const box = document.createElement('div');
                box.className = 'ep-floating-chart no-print';
                box.style.cssText = `position:absolute;left:${ch.x}px;top:${ch.y}px;width:${ch.w}px;height:${ch.h}px;background:#ffffff;border:1px solid #94a3b8;border-radius:10px;box-shadow:0 12px 30px rgba(0,0,0,0.22);z-index:25;display:flex;flex-direction:column;overflow:hidden;`;
                box.innerHTML = `
                    <div class="ep-ch-head" style="background:#065f46;color:#fff;padding:5px 10px;font-size:11px;font-weight:700;display:flex;justify-content:space-between;align-items:center;cursor:move;">
                        <span>📊 ${ch.title || 'Gráfico'} (${ch.range})</span>
                        <button type="button" class="ep-ch-del" style="background:none;border:none;color:#fecaca;cursor:pointer;font-weight:bold;">✕</button>
                    </div>
                    <div style="flex:1;padding:8px;position:relative;min-height:0;"><canvas></canvas></div>
                `;
                container.appendChild(box);

                const head = box.querySelector('.ep-ch-head');
                head.onmousedown = (ev) => {
                    if (ev.target.closest('.ep-ch-del')) return;
                    ev.preventDefault();
                    const sx = ev.clientX, sy = ev.clientY, ox = ch.x, oy = ch.y;
                    const onMove = (m) => { ch.x = Math.max(40, ox + (m.clientX - sx)); ch.y = Math.max(30, oy + (m.clientY - sy)); box.style.left = ch.x + 'px'; box.style.top = ch.y + 'px'; };
                    const onUp = () => { window.removeEventListener('mousemove', onMove); window.removeEventListener('mouseup', onUp); };
                    window.addEventListener('mousemove', onMove);
                    window.addEventListener('mouseup', onUp);
                };
                box.querySelector('.ep-ch-del').onclick = () => {
                    sheet.charts = sheet.charts.filter(x => x.id !== ch.id);
                    this.renderFloatingCharts(host);
                };

                const cvs = box.querySelector('canvas');
                const palette = ['#10b981', '#3b82f6', '#f59e0b', '#ec4899', '#8b5cf6', '#06b6d4'];
                if (typeof global.Chart !== 'undefined') {
                    new global.Chart(cvs.getContext('2d'), {
                        type: ch.type || 'bar',
                        data: {
                            labels: extracted.labels,
                            datasets: extracted.datasets.map((ds, i) => ({
                                label: ds.label || ch.title,
                                data: ds.data,
                                backgroundColor: ch.type === 'pie' || ch.type === 'doughnut' ? extracted.labels.map((_, j) => palette[j % palette.length]) : palette[i % palette.length],
                                borderColor: palette[i % palette.length],
                                borderWidth: 2
                            }))
                        },
                        options: { responsive: true, maintainAspectRatio: false }
                    });
                }
            });
        },

        // ==================== OfficeCloud Sync ====================
        openCloudModal(host) {
            if (!global.OfficeCloud) return;
            global.OfficeCloud.openManagerModal({
                app: 'excel',
                lang: host.getLang(),
                getCurrentDoc: () => {
                    const sheets = host.getSheets();
                    return {
                        title: document.getElementById('fileName')?.value || 'Pasta1',
                        payload: JSON.stringify({
                            fileName: document.getElementById('fileName')?.value || 'Pasta1',
                            sheets: sheets.map(s => ({
                                ...s,
                                hiddenRows: Array.from(s.hiddenRows || []),
                                hiddenCols: Array.from(s.hiddenCols || [])
                            }))
                        }),
                        meta: { sheetsCount: sheets.length }
                    };
                },
                onLoadDoc: async (doc) => {
                    const parsed = typeof doc.payload === 'string' ? JSON.parse(doc.payload) : doc.payload;
                    if (parsed && Array.isArray(parsed.sheets)) {
                        const fn = document.getElementById('fileName');
                        if (fn) fn.value = doc.title || parsed.fileName || 'Pasta1';
                        const normalized = parsed.sheets.map(s => ({
                            ...s,
                            hiddenRows: new Set(s.hiddenRows || []),
                            hiddenCols: new Set(s.hiddenCols || []),
                            merges: s.merges || [],
                            validations: s.validations || {},
                            charts: s.charts || []
                        }));
                        host.setSheets(normalized);
                        host.setCurrentSheetIdx(0);
                        host.renderSheetTabs();
                        host.createHeaders();
                        host.createCells();
                        host.updateDependentCells();
                        host.updateStatus(host.getLang() === 'en' ? 'Loaded from OfficeCloud!' : 'Carregado do OfficeCloud!');
                    }
                }
            });
        },

        _openCustomModal(title, bodyHtml) {
            const prev = document.getElementById('modalContainer');
            if (prev) prev.remove();
            const wrap = document.createElement('div');
            wrap.id = 'modalContainer';
            wrap.innerHTML = `
                <div class="fixed inset-0 bg-black/50 flex items-center justify-center z-50 p-4" onclick="closeModal()">
                    <div class="bg-white dark:bg-gray-800 rounded-xl shadow-2xl p-5 w-full max-w-md border border-gray-200 dark:border-gray-700 text-gray-800 dark:text-gray-100" onclick="event.stopPropagation()">
                        <div class="flex items-center justify-between mb-3 pb-2 border-b border-gray-200 dark:border-gray-700">
                            <h3 class="text-base font-bold">${title}</h3>
                            <button type="button" onclick="closeModal()" class="text-gray-400 hover:text-gray-700 font-bold cursor-pointer">✕</button>
                        </div>
                        ${bodyHtml}
                    </div>
                </div>
            `;
            document.body.appendChild(wrap);
        }
    };

    global.ExcelPro = ExcelPro;
    if (typeof module !== 'undefined' && module.exports) {
        module.exports = ExcelPro;
    }
})(typeof window !== 'undefined' ? window : globalThis);
