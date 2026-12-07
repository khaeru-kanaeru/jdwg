/* global lucide, XLSX, JSZip, jspdf */

const canvas = document.getElementById('drawingCanvas');
let ctx = canvas.getContext('2d');
const canvasWrapper = document.getElementById('canvasWrapper');

const STORAGE_KEY = 'jdm_workspace_v1';

const appState = {
    rows: [],
    zoom: 1.0,
    panX: 0,
    panY: 0,
    isDragging: false,
    dragStartX: 0,
    dragStartY: 0,
    pointerDownX: 0,
    pointerDownY: 0,
    dragMoved: false,
    collapsedGroups: new Set(),
    findQuery: '',
    findMatches: [],
    findIndex: -1,
    selectedSectionCode: null,
    selectedRowId: null,
    hitTargets: [],
    importJobId: 0,
    batchJobId: 0,
    sectionMode: 'merge', // 'merge' | 'split-all'
    bridgeAlign: 'top', // 'top' | 'middle' | 'bottom'
    theme: 'white', // 'white' | 'black' | 'green' | 'blueprint'
    showGrid: true,
    forceWhiteCanvas: false,
    activeSwapAnim: null,
    swapRafId: null,
    swapSeqCounter: 0,
    isExporting: false,
    dwgName: '',
    lastExportBaseName: '',
    ppcsTemplate: null,
    hoveredCctTarget: null,
    cctHoverTargets: []
};

const ICON_SWITCH_SVG = '<svg class="icon-sm" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M8 3 4 7l4 4"/><path d="M4 7h16"/><path d="m16 21 4-4-4-4"/><path d="M20 17H4"/></svg>';
const ICON_DELETE_SVG = '<svg class="icon-sm" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M18 6 6 18"/><path d="m6 6 12 12"/></svg>';

let toastTimer = null;

function generateId() {
    return 'row_' + Math.random().toString(36).substring(2, 9);
}

function showToast(msg) {
    const toast = document.getElementById('toastNotification');
    const msgEl = document.getElementById('toastMessage');
    if (!toast || !msgEl) return;
    msgEl.textContent = msg;
    toast.classList.add('is-visible');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
        toast.classList.remove('is-visible');
    }, 2200);
}

function escapeHtml(str) {
    return String(str || '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

// ==========================================
// WIRE COLOR SPECIFICATION & RENDER HELPERS
// ==========================================
const THEME_CANVAS_PALETTES = {
    white: {
        bg: '#ffffff',
        gridMinor: '#f1f5f9',
        gridMajor: '#e2e8f0',
        gridTick: null,
        ink: '#0f172a',
        mutedInk: '#334155',
        nodeFill: '#ffffff',
        boxBorder: '#0f172a',
        tagBg: '#0f172a',
        tagText: '#fbbf24',
        crossInk: '#0369a1',
        loopInk: '#7c3aed',
        casingInk: '#334155',
        accent: '#007aff',
        accentSoft: 'rgba(0, 122, 255, 0.14)',
        accentHalo: 'rgba(0, 122, 255, 0.28)',
        tokens: {
            term: '#0f172a',
            acc: '#0f766e',
            tube: '#7c3aed',
            cctNo: '#dc2626',
            length: '#b45309',
            kind: '#1d4ed8',
            size: '#15803d',
            wireColor: '#be185d',
            crossHeader: '#0369a1',
            loopTag: '#7c3aed',
            midTag: '#0369a1',
            note: '#475569'
        },
        completed: {
            boxOuterGlow: 'rgba(34, 197, 94, 0.24)',
            boxBg: 'rgba(74, 222, 128, 0.50)',
            boxBorder: '#15803d',
            boxAccent: '#16a34a',
            badgeHalo: 'rgba(22, 163, 74, 0.30)',
            badgeFill: '#ffffff',
            badgeStroke: '#15803d',
            badgeCheck: '#15803d',
            ghostFill: 'rgba(255, 255, 255, 0.78)',
            ghostStroke: 'rgba(22, 163, 74, 0.45)',
            ghostCheck: 'rgba(22, 163, 74, 0.55)'
        }
    },
    black: {
        bg: '#10141b',
        gridMinor: '#19212e',
        gridMajor: '#263247',
        gridTick: null,
        ink: '#e2e8f0',
        mutedInk: '#94a3b8',
        nodeFill: '#171e2b',
        boxBorder: '#cbd5e1',
        tagBg: '#1e293b',
        tagText: '#fbbf24',
        crossInk: '#38bdf8',
        loopInk: '#c084fc',
        casingInk: '#cbd5e1',
        accent: '#38bdf8',
        accentSoft: 'rgba(56, 189, 248, 0.16)',
        accentHalo: 'rgba(56, 189, 248, 0.34)',
        tokens: {
            term: '#f8fafc',
            acc: '#2dd4bf',
            tube: '#c084fc',
            cctNo: '#fb7185',
            length: '#fbbf24',
            kind: '#60a5fa',
            size: '#4ade80',
            wireColor: '#f472b6',
            crossHeader: '#38bdf8',
            loopTag: '#c084fc',
            midTag: '#38bdf8',
            note: '#94a3b8'
        },
        completed: {
            boxOuterGlow: 'rgba(74, 222, 128, 0.28)',
            boxBg: 'rgba(22, 163, 74, 0.46)',
            boxBorder: '#4ade80',
            boxAccent: '#4ade80',
            badgeHalo: 'rgba(74, 222, 128, 0.36)',
            badgeFill: '#ffffff',
            badgeStroke: '#16a34a',
            badgeCheck: '#15803d',
            ghostFill: 'rgba(255, 255, 255, 0.22)',
            ghostStroke: 'rgba(74, 222, 128, 0.5)',
            ghostCheck: 'rgba(74, 222, 128, 0.56)'
        }
    },
    green: {
        bg: '#114b36',
        gridMinor: 'rgba(167, 243, 208, 0.13)',
        gridMajor: 'rgba(209, 250, 229, 0.32)',
        gridTick: 'rgba(236, 253, 245, 0.5)',
        ink: '#ecfdf5',
        mutedInk: '#a7f3d0',
        nodeFill: '#0e3f2d',
        boxBorder: '#d1fae5',
        tagBg: '#072a1d',
        tagText: '#fde047',
        crossInk: '#38bdf8',
        loopInk: '#e9d5ff',
        casingInk: '#ecfdf5',
        accent: '#34d399',
        accentSoft: 'rgba(52, 211, 153, 0.18)',
        accentHalo: 'rgba(52, 211, 153, 0.36)',
        tokens: {
            term: '#ffffff',
            acc: '#5eead4',
            tube: '#ddd6fe',
            cctNo: '#fca5a5',
            length: '#fde047',
            kind: '#7dd3fc',
            size: '#bef264',
            wireColor: '#f9a8d4',
            crossHeader: '#38bdf8',
            loopTag: '#e9d5ff',
            midTag: '#67e8f9',
            note: '#a7f3d0'
        },
        completed: {
            boxOuterGlow: 'rgba(163, 230, 53, 0.30)',
            boxBg: 'rgba(134, 239, 172, 0.42)',
            boxBorder: '#86efac',
            boxAccent: '#bef264',
            badgeHalo: 'rgba(134, 239, 172, 0.40)',
            badgeFill: '#ffffff',
            badgeStroke: '#15803d',
            badgeCheck: '#15803d',
            ghostFill: 'rgba(255, 255, 255, 0.24)',
            ghostStroke: 'rgba(134, 239, 172, 0.58)',
            ghostCheck: 'rgba(134, 239, 172, 0.65)'
        }
    },
    blueprint: {
        bg: '#0c3c78',
        gridMinor: 'rgba(186, 230, 253, 0.13)',
        gridMajor: 'rgba(224, 242, 254, 0.32)',
        gridTick: 'rgba(240, 249, 255, 0.45)',
        ink: '#f0f9ff',
        mutedInk: '#bae6fd',
        nodeFill: '#093061',
        boxBorder: '#e0f2fe',
        tagBg: '#062044',
        tagText: '#fde047',
        crossInk: '#67e8f9',
        loopInk: '#ddd6fe',
        casingInk: '#f0f9ff',
        accent: '#38bdf8',
        accentSoft: 'rgba(56, 189, 248, 0.2)',
        accentHalo: 'rgba(56, 189, 248, 0.38)',
        tokens: {
            term: '#ffffff',
            acc: '#2dd4bf',
            tube: '#d8b4fe',
            cctNo: '#fda4af',
            length: '#fde047',
            kind: '#7dd3fc',
            size: '#6ee7b7',
            wireColor: '#f472b6',
            crossHeader: '#67e8f9',
            loopTag: '#ddd6fe',
            midTag: '#67e8f9',
            note: '#bae6fd'
        },
        completed: {
            boxOuterGlow: 'rgba(74, 222, 128, 0.30)',
            boxBg: 'rgba(34, 197, 94, 0.48)',
            boxBorder: '#4ade80',
            boxAccent: '#86efac',
            badgeHalo: 'rgba(74, 222, 128, 0.38)',
            badgeFill: '#ffffff',
            badgeStroke: '#15803d',
            badgeCheck: '#15803d',
            ghostFill: 'rgba(255, 255, 255, 0.24)',
            ghostStroke: 'rgba(74, 222, 128, 0.55)',
            ghostCheck: 'rgba(74, 222, 128, 0.62)'
        }
    }
};

function getEffectiveThemeId() {
    if (appState.forceWhiteCanvas) return 'white';
    return THEME_CANVAS_PALETTES[appState.theme] ? appState.theme : 'white';
}

function getCanvasThemePalette() {
    return THEME_CANVAS_PALETTES[getEffectiveThemeId()] || THEME_CANVAS_PALETTES.white;
}

const WIRE_COLOR_MAP = {
    B: { hex: '#0f172a', needsCasing: false, label: 'Black' },
    W: { hex: '#ffffff', needsCasing: true, label: 'White' },
    R: { hex: '#dc2626', needsCasing: false, label: 'Red' },
    L: { hex: '#2563eb', needsCasing: false, label: 'Blue' },
    G: { hex: '#16a34a', needsCasing: false, label: 'Green' },
    Y: { hex: '#eab308', needsCasing: true, label: 'Yellow' },
    P: { hex: '#ec4899', needsCasing: false, label: 'Pink' },
    BR: { hex: '#854d0e', needsCasing: false, label: 'Brown' },
    O: { hex: '#f97316', needsCasing: false, label: 'Orange' },
    LG: { hex: '#4ade80', needsCasing: true, label: 'Light Green' },
    SB: { hex: '#38bdf8', needsCasing: true, label: 'Sky Blue' },
    V: { hex: '#7c3aed', needsCasing: false, label: 'Violet' },
    GY: { hex: '#64748b', needsCasing: false, label: 'Grey' }
};

const THEME_WIRE_OVERRIDES = {
    black: {
        B: { hex: '#090d14', needsCasing: true, casingHex: '#cbd5e1' },
        W: { hex: '#f8fafc', needsCasing: false },
        R: { hex: '#ef4444', needsCasing: false },
        L: { hex: '#60a5fa', needsCasing: false },
        G: { hex: '#4ade80', needsCasing: false },
        Y: { hex: '#facc15', needsCasing: false },
        P: { hex: '#f472b6', needsCasing: false },
        BR: { hex: '#d97706', needsCasing: false },
        O: { hex: '#fb923c', needsCasing: false },
        LG: { hex: '#86efac', needsCasing: false },
        SB: { hex: '#7dd3fc', needsCasing: false },
        V: { hex: '#c084fc', needsCasing: false },
        GY: { hex: '#94a3b8', needsCasing: false }
    },
    green: {
        B: { hex: '#0f172a', needsCasing: true, casingHex: '#d1fae5' },
        W: { hex: '#ffffff', needsCasing: false },
        R: { hex: '#f87171', needsCasing: false },
        L: { hex: '#60a5fa', needsCasing: false },
        G: { hex: '#22c55e', needsCasing: true, casingHex: '#ecfdf5' },
        Y: { hex: '#fde047', needsCasing: false },
        P: { hex: '#f472b6', needsCasing: false },
        BR: { hex: '#d97706', needsCasing: false },
        O: { hex: '#fb923c', needsCasing: false },
        LG: { hex: '#86efac', needsCasing: true, casingHex: '#052e16' },
        SB: { hex: '#7dd3fc', needsCasing: false },
        V: { hex: '#c084fc', needsCasing: false },
        GY: { hex: '#cbd5e1', needsCasing: false }
    },
    blueprint: {
        B: { hex: '#0f172a', needsCasing: true, casingHex: '#e0f2fe' },
        W: { hex: '#ffffff', needsCasing: false },
        R: { hex: '#f87171', needsCasing: false },
        L: { hex: '#3b82f6', needsCasing: true, casingHex: '#f0f9ff' },
        G: { hex: '#4ade80', needsCasing: false },
        Y: { hex: '#fde047', needsCasing: false },
        P: { hex: '#f472b6', needsCasing: false },
        BR: { hex: '#f59e0b', needsCasing: false },
        O: { hex: '#fb923c', needsCasing: false },
        LG: { hex: '#86efac', needsCasing: false },
        SB: { hex: '#38bdf8', needsCasing: true, casingHex: '#082042' },
        V: { hex: '#c4b5fd', needsCasing: false },
        GY: { hex: '#cbd5e1', needsCasing: false }
    }
};

function parseWireColorSpec(rawCode, themeId = 'white') {
    const cleaned = String(rawCode || '').trim();
    const themeTable = THEME_WIRE_OVERRIDES[themeId] || null;
    const resolveEntry = (key) => {
        const base = WIRE_COLOR_MAP[key];
        if (!base) return null;
        if (themeTable && themeTable[key]) {
            return { ...base, ...themeTable[key] };
        }
        return base;
    };

    const defaultPalette = THEME_CANVAS_PALETTES[themeId] || THEME_CANVAS_PALETTES.white;

    if (!cleaned) {
        return {
            baseHex: defaultPalette.ink,
            stripeHex: null,
            needsCasing: false,
            casingHex: defaultPalette.casingInk,
            matched: false
        };
    }

    const upper = cleaned.toUpperCase();
    let parts = upper.split(/[-/\s]+/).filter(Boolean);

    // Handle compact two-letter combinations like "BW" if not a single color key like "BR"/"LG"/"SB"/"GY"
    if (parts.length === 1 && !WIRE_COLOR_MAP[parts[0]] && parts[0].length === 2) {
        const c1 = parts[0][0];
        const c2 = parts[0][1];
        if (WIRE_COLOR_MAP[c1] && WIRE_COLOR_MAP[c2]) {
            parts = [c1, c2];
        }
    }

    const baseEntry = resolveEntry(parts[0]);
    if (!baseEntry) {
        return {
            baseHex: defaultPalette.ink,
            stripeHex: null,
            needsCasing: false,
            casingHex: defaultPalette.casingInk,
            matched: false
        };
    }

    const stripeEntry = parts.length > 1 ? resolveEntry(parts[1]) : null;
    const needsCasing = Boolean(baseEntry.needsCasing || (stripeEntry && stripeEntry.needsCasing));
    const casingHex = baseEntry.casingHex || stripeEntry?.casingHex || defaultPalette.casingInk;

    return {
        baseHex: baseEntry.hex,
        stripeHex: stripeEntry ? stripeEntry.hex : null,
        needsCasing,
        casingHex,
        matched: true
    };
}

function getWireSwatchCss(rawCode) {
    const themeId = THEME_CANVAS_PALETTES[appState.theme] ? appState.theme : 'white';
    const spec = parseWireColorSpec(rawCode, themeId);
    if (!spec.matched) return spec.baseHex;
    if (spec.stripeHex) {
        return `linear-gradient(to bottom, ${spec.baseHex} 0%, ${spec.baseHex} 34%, ${spec.stripeHex} 34%, ${spec.stripeHex} 66%, ${spec.baseHex} 66%, ${spec.baseHex} 100%)`;
    }
    return spec.baseHex;
}

function drawColoredWirePath(points, rawColorCode, lineWidth = 2.2) {
    if (!points || points.length < 2) return;
    const themeId = getEffectiveThemeId();
    const spec = parseWireColorSpec(rawColorCode, themeId);
    const hasStripe = Boolean(spec.stripeHex);
    const effectiveWidth = hasStripe ? Math.max(lineWidth + 1.4, 3.6) : lineWidth;

    const tracePoints = () => {
        ctx.beginPath();
        ctx.moveTo(points[0][0], points[0][1]);
        for (let i = 1; i < points.length; i++) {
            ctx.lineTo(points[i][0], points[i][1]);
        }
    };

    ctx.save();
    ctx.lineJoin = 'round';
    ctx.lineCap = 'round';
    ctx.setLineDash([]);

    // Outer contrast casing so white/black/green/blue wires stay crisp against any background theme
    if (spec.needsCasing) {
        tracePoints();
        ctx.strokeStyle = spec.casingHex || '#334155';
        ctx.lineWidth = effectiveWidth + 1.8;
        ctx.stroke();
    }

    // Solid base wire color
    tracePoints();
    ctx.strokeStyle = spec.baseHex;
    ctx.lineWidth = effectiveWidth;
    ctx.stroke();

    // Continuous solid center stripe splitting the base wire top & bottom
    if (hasStripe) {
        tracePoints();
        ctx.lineCap = 'butt';
        ctx.strokeStyle = spec.stripeHex;
        ctx.lineWidth = Math.max(1.2, effectiveWidth * 0.34);
        ctx.stroke();
    }

    ctx.restore();
}

// ==========================================
// DATA MODEL PARSER
// ==========================================
function isJointCode(code) {
    return /^J\d+[A-Z]*$/i.test((code || '').trim());
}

function splitEndpointTokens(val) {
    const normalized = String(val || '')
        .replace(/(J\d+[A-Z]*)\s*\.\s*(?=J\d)/gi, '$1,');
    const seen = new Set();
    const tokens = [];
    normalized
        .split(/[,;]/)
        .map((s) => s.trim().toUpperCase())
        .filter(Boolean)
        .forEach((tok) => {
            if (!seen.has(tok)) {
                seen.add(tok);
                tokens.push(tok);
            }
        });
    return tokens;
}

function isJointTerminalName(termName) {
    const lines = String(termName || '')
        .split('\n')
        .map((l) => l.trim())
        .filter(Boolean);
    if (lines.length === 0) return false;
    const firstLine = lines[0].toUpperCase();
    const firstPart = firstLine.split(',')[0].trim();
    if (!firstPart) return false;
    return /^(?:[BRP](?:[-.\s]?\d|$)|55\d+00(?:\b|$)|565\d+00(?:\b|$)|SOLDER(?:\b|$)|SPLICE(?:\b|$))/i.test(firstPart);
}

function shouldSwapTerminalSides(from, to, termF, termR) {
    const fTokens = splitEndpointTokens(from);
    const tTokens = splitEndpointTokens(to);
    const fromIsJoint = fTokens.length > 0 && fTokens.every(isJointCode);
    const toIsJoint = tTokens.length > 0 && tTokens.every(isJointCode);

    // Direction of FROM/TO is never changed:
    // - FROM = Point, TO = Jx  -> point is on the LEFT (termF = point, termR = joint)
    // - FROM = Jx, TO = Point  -> point is on the RIGHT (termF = joint, termR = point)
    // Swap ONLY the terminal descriptions when a joint terminal part sits on the point side.
    if (toIsJoint && !fromIsJoint) {
        return isJointTerminalName(termF) && !isJointTerminalName(termR);
    }
    if (fromIsJoint && !toIsJoint) {
        return isJointTerminalName(termR) && !isJointTerminalName(termF);
    }
    return false;
}

function normalizeAndSwapJointTerminal(row) {
    const f = String(row.from || '').trim().toUpperCase();
    const t = String(row.to || '').trim().toUpperCase();
    const tf = String(row.termF !== undefined ? row.termF : (row.terminal || '')).trim();
    const tr = String(row.termR || '').trim();

    if (shouldSwapTerminalSides(f, t, tf, tr)) {
        return {
            ...row,
            termF: tr,
            termR: tf
        };
    }
    return row;
}

const KNOWN_WIRE_KINDS_RE = /^(?:AESSX|AVSS|AVS|AEX|AV|CAVS|CIVUS|TXL|GXL|FLRY|SXL|TVSS|HFSSX|AESSXF|AVSSF|AVX|CIVUS-F|APEXBS|PEXBS|AVSSCS|CCA\d*)$/i;
const WIRE_SIZE_TOKEN_RE = /^\d+(?:\.\d+)?f?(?:sq|mm2?)?$/i;

function isWireKindToken(tok) {
    const clean = String(tok || '').trim();
    if (!clean) return false;
    return KNOWN_WIRE_KINDS_RE.test(clean);
}

function isTubeSpecLine(line, meta = null) {
    const trimmed = String(line || '').trim();
    if (!trimmed) return false;
    if (meta) {
        const allTubes = [...(meta.tubeF || []), ...(meta.tubeR || [])];
        if (allTubes.includes(trimmed)) return true;
    }
    return /^(?:ES[-A-Z0-9._]*|SH[\s-]?TUBE\b|TUBE\b|SLEEVE\b|COT\b|VO\b|CORR\b|HST\b|PVC[\s-]?TUBE\b|VINYL[\s-]?TUBE\b|CAP[\s-]?HW\b)/i.test(trimmed)
        || /\b(?:SH[\s-]?TUBE|ES-CAP|ES\d{3,}|TUBE\s+D\d)\b/i.test(trimmed);
}

function parseWireSpecLineTokens(line, meta = null) {
    const trimmed = String(line || '').trim();
    if (!trimmed || isTubeSpecLine(trimmed, meta)) return null;
    const words = trimmed.split(/\s+/).filter(Boolean);
    if (words.length < 2) return null;

    if (meta && meta.kind && meta.size) {
        const expected = [meta.kind, meta.size, meta.color].filter(Boolean).join(' ').toUpperCase();
        if (trimmed.toUpperCase() === expected) {
            const toks = [
                { text: meta.kind, role: 'kind' },
                { text: meta.size, role: 'size' }
            ];
            if (meta.color) toks.push({ text: meta.color, role: 'wireColor' });
            return toks;
        }
    }

    const w0 = words[0];
    const w1 = words[1];
    const restColor = words.slice(2).join(' ');
    const looksLikeKind = isWireKindToken(w0) || (/^[A-Z]{2,9}\d*$/i.test(w0) && WIRE_SIZE_TOKEN_RE.test(w1) && Boolean(restColor));
    if (!looksLikeKind || !WIRE_SIZE_TOKEN_RE.test(w1)) return null;

    // Avoid mistaking numeric CCT + length for wire kind+size unless restColor exists or w0 is an explicit wire kind
    if (!isWireKindToken(w0) && !restColor) return null;

    const toks = [
        { text: w0, role: 'kind' },
        { text: w1, role: 'size' }
    ];
    if (restColor) {
        toks.push({ text: restColor, role: 'wireColor' });
    }
    return toks;
}

function parseCctLenLineTokens(line, meta = null) {
    const trimmed = String(line || '').trim();
    if (!trimmed || isTubeSpecLine(trimmed, meta) || parseWireSpecLineTokens(trimmed, meta)) return null;

    if (/^L\s*=\s*\d+(?:\.\d+)?$/i.test(trimmed)) {
        return [{ text: trimmed, role: 'length' }];
    }

    if (meta && (meta.cct || meta.len)) {
        const expected = [meta.cct, meta.len].filter(Boolean).join(' ').toUpperCase();
        if (trimmed.toUpperCase() === expected) {
            const toks = [];
            if (meta.cct) toks.push({ text: meta.cct, role: 'cctNo' });
            if (meta.len) toks.push({ text: meta.len, role: 'length' });
            return toks.length > 0 ? toks : null;
        }
    }

    const m = trimmed.match(/^([A-Z0-9_~./-]{1,22})\s+(?:L\s*=\s*)?(\d+(?:\.\d+)?)$/i);
    if (m) {
        const cctTok = m[1];
        const lenTok = trimmed.split(/\s+/).slice(1).join(' ');
        if (!isWireKindToken(cctTok) && !isJointTerminalName(cctTok)) {
            return [
                { text: cctTok, role: 'cctNo' },
                { text: lenTok, role: 'length' }
            ];
        }
    }
    return null;
}

function extractWireSpecLinesFromRow(row) {
    if (!row) return '';
    const scanText = (txt) => {
        const out = [];
        String(txt || '')
            .split('\n')
            .map((l) => l.trim())
            .filter(Boolean)
            .forEach((ln) => {
                if (parseCctLenLineTokens(ln, row.meta) || parseWireSpecLineTokens(ln, row.meta)) {
                    if (!out.includes(ln)) out.push(ln);
                }
            });
        return out;
    };
    const fromF = scanText(row.termF);
    if (fromF.length > 0) return fromF.join('\n');
    const fromR = scanText(row.termR);
    if (fromR.length > 0) return fromR.join('\n');
    return String(row.bridgeSpec || '').trim();
}

function tokenizeCanvasLines(lines, row = null, opts = {}) {
    const meta = row?.meta || null;
    const side = opts.side || 'F';
    const isCrossSection = Boolean(opts.isCrossSection);
    const termSet = new Set(meta ? (side === 'R' ? (meta.termR || []) : (side === 'F' ? (meta.termF || []) : [...(meta.termF || []), ...(meta.termR || [])])) : []);
    const accSet = new Set(meta ? (side === 'R' ? (meta.accR || []) : (side === 'F' ? (meta.accF || []) : [...(meta.accF || []), ...(meta.accR || [])])) : []);
    const noteSet = new Set(meta ? (side === 'R' ? (meta.noteR || []) : (side === 'F' ? (meta.noteF || []) : [...(meta.noteF || []), ...(meta.noteR || [])])) : []);
    let seenTerm = side === 'jointSpec';

    return (Array.isArray(lines) ? lines : String(lines || '').split('\n'))
        .map((raw) => String(raw || '').trim())
        .filter(Boolean)
        .map((line, idx) => {
            if (isCrossSection && idx === 0 && /^(?:TO|FROM)\s+J\d+/i.test(line)) {
                return [{ text: line, role: 'crossHeader' }];
            }
            if (line === '[LOOP]') {
                return [{ text: line, role: 'loopTag' }];
            }
            if (line === '[MID-STRIP]') {
                return [{ text: line, role: 'midTag' }];
            }
            if (isTubeSpecLine(line, meta)) {
                return [{ text: line, role: 'tube' }];
            }
            const wireToks = parseWireSpecLineTokens(line, meta);
            if (wireToks) {
                return wireToks;
            }
            const cctLenToks = parseCctLenLineTokens(line, meta);
            if (cctLenToks) {
                return cctLenToks;
            }
            if (accSet.has(line)) {
                return [{ text: line, role: 'acc' }];
            }
            if (noteSet.has(line)) {
                return [{ text: line, role: 'note' }];
            }
            if (termSet.has(line)) {
                seenTerm = true;
                return [{ text: line, role: 'term' }];
            }
            if (!seenTerm) {
                seenTerm = true;
                return [{ text: line, role: 'term' }];
            }
            return [{ text: line, role: 'acc' }];
        });
}

function getTokenCanvasFont(role, baseSize = 12, baseWeight = '500') {
    const family = '"Inter", -apple-system, BlinkMacSystemFont, sans-serif';
    if (role === 'cctNo' || role === 'crossHeader' || role === 'loopTag' || role === 'midTag') {
        return `700 ${baseSize}px ${family}`;
    }
    if (role === 'term' && Number(baseWeight) < 600) {
        return `600 ${baseSize}px ${family}`;
    }
    return `${baseWeight} ${baseSize}px ${family}`;
}

function drawColoredTextTokensLine(tokens, anchorX, y, align = 'left', baseSize = 12, pal = getCanvasThemePalette(), baseWeight = '500') {
    if (!tokens || tokens.length === 0) return;
    const tokenColors = pal.tokens || {};
    ctx.save();
    ctx.textBaseline = 'middle';

    if (tokens.length === 1) {
        const tok = tokens[0];
        ctx.font = getTokenCanvasFont(tok.role, baseSize, baseWeight);
        ctx.fillStyle = tokenColors[tok.role] || pal.ink;
        ctx.textAlign = align;
        ctx.fillText(tok.text, anchorX, y);
        ctx.restore();
        return;
    }

    ctx.font = getTokenCanvasFont('kind', baseSize, baseWeight);
    const spaceW = ctx.measureText(' ').width;
    const measured = tokens.map((tok) => {
        const font = getTokenCanvasFont(tok.role, baseSize, baseWeight);
        ctx.font = font;
        return {
            ...tok,
            font,
            w: ctx.measureText(tok.text).width
        };
    });

    const totalW = measured.reduce((sum, m) => sum + m.w, 0) + Math.max(0, measured.length - 1) * spaceW;
    let curX = anchorX;
    if (align === 'right') {
        curX = anchorX - totalW;
    } else if (align === 'center') {
        curX = anchorX - totalW / 2;
    }

    ctx.textAlign = 'left';
    measured.forEach((m, i) => {
        ctx.font = m.font;
        ctx.fillStyle = tokenColors[m.role] || pal.ink;
        ctx.fillText(m.text, curX, y);
        curX += m.w + (i < measured.length - 1 ? spaceW : 0);
    });
    ctx.restore();
}

function extractJointTermAndSpec(rawText, meta = null) {
    const lines = String(rawText || '')
        .split('\n')
        .map((l) => l.trim())
        .filter(Boolean)
        .filter((ln) => {
            if (ln === '[LOOP]' || ln === '[MID-STRIP]' || /^(?:TO|FROM)\s+J\d+/i.test(ln)) return false;
            if (parseCctLenLineTokens(ln, meta) || parseWireSpecLineTokens(ln, meta)) return false;
            return true;
        });
    if (lines.length > 0 && isTubeSpecLine(lines[0], meta)) {
        return {
            terminal: 'B1',
            spec: lines.join('\n')
        };
    }
    return {
        terminal: lines[0] || 'B1',
        spec: lines.slice(1).join('\n')
    };
}

function assignJointSideText(tokens, rawText, ensureFn, isExplicit, meta = null, explicitRowId = null) {
    if (tokens.length <= 1) {
        tokens.forEach((tok) => ensureFn(tok, rawText, isExplicit, explicitRowId, meta));
        return;
    }
    const parsedClean = extractJointTermAndSpec(rawText, meta);
    const firstParts = String(parsedClean.terminal || '').split(',').map((s) => s.trim()).filter(Boolean);
    const restSpec = parsedClean.spec;
    tokens.forEach((tok, idx) => {
        const term = firstParts.length === tokens.length ? firstParts[idx] : parsedClean.terminal;
        const combined = [term, restSpec].filter(Boolean).join('\n');
        ensureFn(tok, combined, isExplicit, explicitRowId, meta);
    });
}

function parseTableModel(rowsInput = appState.rows, modeOverride = null) {
    const sourceRows = Array.isArray(rowsInput) ? rowsInput : appState.rows;
    const jointsMap = new Map();
    const wireRows = [];
    let currentContextJointCode = null;

    function ensureJoint(code, jointSideText, isExplicit = false, explicitRowId = null, meta = null) {
        if (!code) return null;
        if (!jointsMap.has(code)) {
            const parsed = jointSideText ? extractJointTermAndSpec(jointSideText, meta) : { terminal: 'B1', spec: '' };
            jointsMap.set(code, {
                code,
                terminal: parsed.terminal,
                spec: parsed.spec,
                meta: meta || null,
                isExplicit,
                centerRowId: isExplicit ? explicitRowId : null,
                incoming: [],
                outgoing: [],
                bridges: [],
                midStrips: [],
                selfLoops: []
            });
        } else {
            const existing = jointsMap.get(code);
            if (!existing.meta && meta) existing.meta = meta;
            if (isExplicit && explicitRowId && !existing.centerRowId) {
                existing.centerRowId = explicitRowId;
            }
            if (isExplicit && !existing.isExplicit && jointSideText) {
                const parsed = extractJointTermAndSpec(jointSideText, meta);
                existing.terminal = parsed.terminal;
                existing.spec = parsed.spec;
                existing.meta = meta || existing.meta;
                existing.isExplicit = true;
            } else if (!existing.isExplicit && jointSideText && existing.terminal === 'B1') {
                const parsed = extractJointTermAndSpec(jointSideText, meta);
                existing.terminal = parsed.terminal;
                if (!existing.spec && parsed.spec) existing.spec = parsed.spec;
                if (meta) existing.meta = meta;
            }
        }
        return jointsMap.get(code);
    }

    // Pass 1: Identify explicit Joint Centers (From === To) vs Self-Loop CCTs (From === To with wire/CCT data)
    sourceRows.forEach((rawRow) => {
        const row = normalizeAndSwapJointTerminal(rawRow);
        const f = (row.from || '').trim().toUpperCase();
        const t = (row.to || '').trim().toUpperCase();
        const termF = (row.termF !== undefined ? row.termF : (row.terminal || '')).trim();
        const termR = (row.termR || '').trim();
        const wireColor = (row.wireColor || '').trim();
        const bridgeSpec = (row.bridgeSpec || '').trim();
        const jDwg = (row.jDwg || '').trim().toUpperCase();
        const meta = row.meta || null;
        const completed = Boolean(row.completed);

        if (f && t && f === t) {
            if (isSelfLoopRow(row)) {
                const fTokens = splitEndpointTokens(f);
                assignJointSideText(fTokens, termF || termR, ensureJoint, false, meta);
                currentContextJointCode = fTokens[0] || f;
                wireRows.push({
                    id: row.id,
                    termF,
                    termR,
                    wireColor,
                    bridgeSpec: extractWireSpecLinesFromRow(row) || bridgeSpec,
                    jDwg,
                    meta,
                    completed,
                    swapSeq: rawRow.swapSeq || 0,
                    from: f,
                    to: t,
                    contextJoint: currentContextJointCode,
                    isSelfLoop: true
                });
            } else {
                ensureJoint(f, termF || termR, true, row.id, meta);
                currentContextJointCode = f;
            }
        } else if (f || t || termF || termR) {
            wireRows.push({
                id: row.id,
                termF,
                termR,
                wireColor,
                bridgeSpec: extractWireSpecLinesFromRow(row) || bridgeSpec,
                jDwg,
                meta,
                completed,
                swapSeq: rawRow.swapSeq || 0,
                from: f,
                to: t,
                contextJoint: currentContextJointCode,
                isSelfLoop: false
            });
        }
    });

    // Pass 1b: Auto-infer any Joint Centers referenced in FROM, TO, or J-Dwg
    wireRows.forEach((w) => {
        const fTokens = splitEndpointTokens(w.from);
        const tTokens = splitEndpointTokens(w.to);
        const fAllJoints = fTokens.length > 0 && fTokens.every(isJointCode);
        const tAllJoints = tTokens.length > 0 && tTokens.every(isJointCode);

        if (fAllJoints) {
            assignJointSideText(fTokens, w.termF, ensureJoint, false, w.meta);
        }
        if (tAllJoints) {
            assignJointSideText(tTokens, w.termR, ensureJoint, false, w.meta);
        }
        if (w.jDwg) {
            splitEndpointTokens(w.jDwg).forEach((jd) => {
                if (isJointCode(jd)) ensureJoint(jd, '', false);
            });
        }
    });

    const jointCodes = new Set(jointsMap.keys());
    const jointsList = Array.from(jointsMap.values());
    const defaultJoint = jointsList[0] || null;

    // Track section grouping mode:
    // - 'merge': combine comma joints (J8,J9) and bridged joints (J1 -> J2)
    // - 'split-all': separate all joints including bridges (FROM J1 - TO J2 becomes TO J2 / FROM J1 branch)
    const sectionMode = (modeOverride || appState.sectionMode) === 'split-all' ? 'split-all' : 'merge';
    const mergeComma = sectionMode === 'merge';
    const splitBridges = sectionMode === 'split-all';
    const commaSectionPairs = [];
    const stackSiblingPairs = [];
    const sharedWires = [];

    // Pass 2: Route wires to Joint Centers
    wireRows.forEach((w) => {
        const fTokens = splitEndpointTokens(w.from);
        const tTokens = splitEndpointTokens(w.to);
        const fromJoints = fTokens.filter((tok) => jointCodes.has(tok));
        const toJoints = tTokens.filter((tok) => jointCodes.has(tok));
        const fromIsJoint = fTokens.length > 0 && fromJoints.length === fTokens.length;
        const toIsJoint = tTokens.length > 0 && toJoints.length === tTokens.length;

        const jDwgJoints = splitEndpointTokens(w.jDwg).filter((tok) => jointCodes.has(tok));
        if (mergeComma && jDwgJoints.length > 1) {
            commaSectionPairs.push(jDwgJoints);
        }

        if (w.isSelfLoop && fromJoints.length > 0) {
            fromJoints.forEach((jf) => {
                jointsMap.get(jf).selfLoops.push({
                    ...w,
                    from: jf,
                    to: jf,
                    loopSpec: getSelfLoopDisplaySpec({ ...w, from: jf, to: jf })
                });
            });
        } else if (fromIsJoint && toIsJoint) {
            if (mergeComma && fromJoints.length > 1) {
                commaSectionPairs.push(fromJoints);
                stackSiblingPairs.push(fromJoints);
            }
            if (mergeComma && toJoints.length > 1) {
                commaSectionPairs.push(toJoints);
                stackSiblingPairs.push(toJoints);
            }
            const extraSpec = (extractWireSpecLinesFromRow(w) || w.bridgeSpec || '').trim();
            fromJoints.forEach((jf) => {
                toJoints.forEach((jt) => {
                    if (jf === jt) {
                        jointsMap.get(jf).selfLoops.push({
                            ...w,
                            from: jf,
                            to: jt,
                            loopSpec: getSelfLoopDisplaySpec({ ...w, from: jf, to: jt })
                        });
                    } else if (splitBridges) {
                        // Split bridge into dedicated cross-section branches:
                        // - Section jf gets an outgoing (right) branch labeled "TO <jt>"
                        // - Section jt gets an incoming (left) branch labeled "FROM <jf>"
                        jointsMap.get(jf).outgoing.push({
                            ...w,
                            from: jf,
                            to: jt,
                            termR: [`TO ${jt}`, extraSpec].filter(Boolean).join('\n'),
                            isCrossSection: true
                        });
                        jointsMap.get(jt).incoming.push({
                            ...w,
                            from: jf,
                            to: jt,
                            termF: [`FROM ${jf}`, extraSpec].filter(Boolean).join('\n'),
                            isCrossSection: true
                        });
                    } else {
                        jointsMap.get(jf).bridges.push({ ...w, from: jf, to: jt, bridgeSpec: extraSpec });
                    }
                });
            });
        } else if (toIsJoint) {
            if (toJoints.length > 1) {
                if (mergeComma) {
                    commaSectionPairs.push(toJoints);
                    stackSiblingPairs.push(toJoints);
                    sharedWires.push({ side: 'left', row: w, joints: toJoints });
                } else {
                    toJoints.forEach((jt) => {
                        jointsMap.get(jt).incoming.push({ ...w, to: jt });
                    });
                }
            } else {
                jointsMap.get(toJoints[0]).incoming.push({ ...w, to: toJoints[0] });
            }
        } else if (fromIsJoint) {
            if (fromJoints.length > 1) {
                if (mergeComma) {
                    commaSectionPairs.push(fromJoints);
                    stackSiblingPairs.push(fromJoints);
                    sharedWires.push({ side: 'right', row: w, joints: fromJoints });
                } else {
                    fromJoints.forEach((jf) => {
                        jointsMap.get(jf).outgoing.push({ ...w, from: jf });
                    });
                }
            } else {
                jointsMap.get(fromJoints[0]).outgoing.push({ ...w, from: fromJoints[0] });
            }
        } else {
            const targetJoint =
                (jDwgJoints[0] && jointsMap.get(jDwgJoints[0])) ||
                (w.contextJoint && jointsMap.get(w.contextJoint)) ||
                defaultJoint;
            if (!targetJoint) return;

            if (w.from && w.to) {
                // MIDDLE STRIPPING: From = Point A, To = Point B (neither is a Joint Center)
                targetJoint.midStrips.push(w);
            } else if (w.from && !w.to) {
                targetJoint.incoming.push(w);
            } else if (!w.from && w.to) {
                targetJoint.outgoing.push(w);
            } else {
                targetJoint.incoming.push(w);
            }
        }
    });

    if (splitBridges) {
        // Keep regular point wires cleanly at top/middle and group cross-section J-J links cleanly below on each side
        const sortSplitSide = (arr) => {
            if (!arr || arr.length <= 1) return;
            const regular = [];
            const cross = [];
            arr.forEach((item) => {
                if (item.isCrossSection) cross.push(item);
                else regular.push(item);
            });
            arr.length = 0;
            arr.push(...regular, ...cross);
        };
        jointsList.forEach((j) => {
            sortSplitSide(j.incoming);
            sortSplitSide(j.outgoing);
        });
    }

    // Pass 3: Group connected or comma-paired joints into 1 Double-Lined Box Cluster (1 Section)
    const visited = new Set();
    const clusters = [];
    const jointOrderIdx = new Map(jointsList.map((j, idx) => [j.code, idx]));

    const adj = new Map();
    const stackAdj = new Map();
    jointsList.forEach((j) => {
        adj.set(j.code, new Set());
        stackAdj.set(j.code, new Set());
    });

    jointsList.forEach((j) => {
        j.bridges.forEach((b) => {
            if (adj.has(b.to)) {
                adj.get(j.code).add(b.to);
                adj.get(b.to).add(j.code);
            }
        });
    });

    const linkGroup = (map, list) => {
        for (let i = 1; i < list.length; i++) {
            const a = list[0];
            const b = list[i];
            if (map.has(a) && map.has(b) && a !== b) {
                map.get(a).add(b);
                map.get(b).add(a);
            }
        }
    };
    commaSectionPairs.forEach((list) => linkGroup(adj, list));
    stackSiblingPairs.forEach((list) => linkGroup(stackAdj, list));

    jointsList.forEach((j) => {
        if (!visited.has(j.code)) {
            const comp = [];
            const queue = [j.code];
            visited.add(j.code);
            while (queue.length > 0) {
                const curr = queue.shift();
                comp.push(jointsMap.get(curr));
                adj.get(curr).forEach((neighbor) => {
                    if (!visited.has(neighbor)) {
                        visited.add(neighbor);
                        queue.push(neighbor);
                    }
                });
            }
            comp.sort((a, b) => naturalJointCompare(a.code, b.code));

            // Build vertical stacks (comma-grouped terminals without bridge between them stay in 1 vertical column)
            const compCodes = new Set(comp.map((c) => c.code));
            const stackVisited = new Set();
            const stacks = [];
            const jointToStackIdx = new Map();

            comp.forEach((node) => {
                if (stackVisited.has(node.code)) return;
                const stack = [];
                const sq = [node.code];
                stackVisited.add(node.code);
                while (sq.length > 0) {
                    const cur = sq.shift();
                    stack.push(jointsMap.get(cur));
                    stackAdj.get(cur).forEach((nb) => {
                        if (compCodes.has(nb) && !stackVisited.has(nb)) {
                            stackVisited.add(nb);
                            sq.push(nb);
                        }
                    });
                }
                stack.sort((a, b) => naturalJointCompare(a.code, b.code));
                const idx = stacks.length;
                stack.forEach((s) => jointToStackIdx.set(s.code, idx));
                stacks.push(stack);
            });

            // Order stacks left-to-right by directed FROM -> TO flow, shortest bridge proximity, and appearance order
            const orderedStacks = orderStacksByProximity(stacks, comp, jointToStackIdx, jointOrderIdx);

            comp.columns = orderedStacks;
            comp.orderedJoints = orderedStacks.flat();
            comp.sharedIn = sharedWires.filter((sw) => sw.side === 'left' && sw.joints.some((jc) => compCodes.has(jc)));
            comp.sharedOut = sharedWires.filter((sw) => sw.side === 'right' && sw.joints.some((jc) => compCodes.has(jc)));
            comp.sectionLabel = comp.map((c) => c.code).join(',');
            clusters.push(comp);
        }
    });

    clusters.sort((a, b) => naturalJointCompare(a[0]?.code || '', b[0]?.code || ''));

    return { jointsList, jointCodes, clusters };
}

function isSelfLoopRow(row) {
    if (!row) return false;
    const f = (row.from || '').trim().toUpperCase();
    const t = (row.to || '').trim().toUpperCase();
    if (!f || !t || f !== t) return false;
    const tokens = splitEndpointTokens(f);
    if (tokens.length === 0 || !tokens.every(isJointCode)) return false;
    const termF = (row.termF !== undefined ? row.termF : (row.terminal || '')).trim();
    const termR = (row.termR || '').trim();
    const wireColor = (row.wireColor || '').trim();
    const bridgeSpec = (row.bridgeSpec || '').trim();
    const hasLiveWire = Boolean(extractWireSpecLinesFromRow(row));
    return Boolean(bridgeSpec || wireColor || hasLiveWire || (termF && termR));
}

function getSelfLoopDisplaySpec(w) {
    const liveWire = extractWireSpecLinesFromRow(w);
    if (liveWire) return liveWire;
    const bs = (w.bridgeSpec || '').trim();
    if (bs) return bs;
    const fLines = (w.termF || '').split('\n').map((s) => s.trim()).filter(Boolean);
    const rLines = (w.termR || '').split('\n').map((s) => s.trim()).filter(Boolean);
    const detailLines = [];
    const pushNonJointTerm = (lines) => {
        lines.forEach((ln, idx) => {
            if (idx === 0 && isJointTerminalName(ln)) return;
            if (!detailLines.includes(ln)) detailLines.push(ln);
        });
    };
    pushNonJointTerm(fLines);
    pushNonJointTerm(rLines);
    if (detailLines.length > 0) return detailLines.join('\n');
    const parts = [`LOOP ${w.from}`];
    if (w.wireColor) parts.push(w.wireColor);
    return parts.join('\n');
}

function extractBridgeDistance(bridgeRow) {
    const sources = [bridgeRow?.bridgeSpec, bridgeRow?.termF, bridgeRow?.termR];
    for (const src of sources) {
        const raw = (src || '').trim();
        if (!raw) continue;
        const lines = raw.split('\n').map((l) => l.trim()).filter(Boolean);
        for (const line of lines) {
            const lMatch = line.match(/\b(?:L|LEN|LENGTH)\s*=\s*(\d+(?:\.\d+)?)\b/i);
            if (lMatch) {
                const v = parseFloat(lMatch[1]);
                if (Number.isFinite(v) && v > 0) return v;
            }
            const cctLenMatch = line.match(/^[A-Z0-9_-]+\s+(\d+(?:\.\d+)?)(?:\s|$)/i);
            if (cctLenMatch) {
                const v = parseFloat(cctLenMatch[1]);
                if (Number.isFinite(v) && v > 0) return v;
            }
        }
    }
    return Infinity;
}

function orderStacksByProximity(stacks, comp, jointToStackIdx, jointOrderIdx = null) {
    const n = stacks.length;
    if (n <= 1) return stacks.slice();

    const pairMinDist = Array.from({ length: n }, () => new Array(n).fill(Infinity));
    const pairConnected = Array.from({ length: n }, () => new Array(n).fill(false));
    const dirCount = Array.from({ length: n }, () => new Array(n).fill(0));
    const pairLastSwapSeq = Array.from({ length: n }, () => new Array(n).fill(0));
    const pairLastSwapDir = Array.from({ length: n }, () => new Array(n).fill(0));
    const undirectedAdj = Array.from({ length: n }, () => new Set());
    const edges = [];

    const stackOrigIdx = stacks.map((st, idx) => {
        if (!jointOrderIdx) return idx;
        let minOrd = Infinity;
        st.forEach((j) => {
            const ord = jointOrderIdx.get(j.code);
            if (ord !== undefined && ord < minOrd) minOrd = ord;
        });
        return Number.isFinite(minOrd) ? minOrd : idx;
    });

    comp.forEach((node) => {
        const sFrom = jointToStackIdx.get(node.code);
        node.bridges.forEach((b) => {
            const sTo = jointToStackIdx.get(b.to);
            if (sTo !== undefined && sTo !== sFrom) {
                const dist = extractBridgeDistance(b);
                pairConnected[sFrom][sTo] = true;
                pairConnected[sTo][sFrom] = true;
                if (dist < pairMinDist[sFrom][sTo]) {
                    pairMinDist[sFrom][sTo] = dist;
                    pairMinDist[sTo][sFrom] = dist;
                }
                dirCount[sFrom][sTo] += 1;
                const seq = Number(b.swapSeq) || 0;
                const u = Math.min(sFrom, sTo);
                const v = Math.max(sFrom, sTo);
                if (seq > pairLastSwapSeq[u][v]) {
                    pairLastSwapSeq[u][v] = seq;
                    pairLastSwapDir[u][v] = sFrom === u ? 1 : -1;
                }
                undirectedAdj[sFrom].add(sTo);
                undirectedAdj[sTo].add(sFrom);
            }
        });
    });

    for (let u = 0; u < n; u++) {
        for (let v = u + 1; v < n; v++) {
            if (pairConnected[u][v]) {
                edges.push({ u, v, dist: pairMinDist[u][v] });
            }
        }
    }

    if (edges.length === 0) return stacks.slice();

    const pos = new Array(n);
    const scoreOrder = (order) => {
        for (let i = 0; i < n; i++) pos[order[i]] = i;
        let score = 0;
        for (let e = 0; e < edges.length; e++) {
            const { u, v, dist } = edges[e];
            const span = Math.abs(pos[u] - pos[v]);
            // Strongly enforce directed FROM -> TO left-to-right flow (not bound to numeric joint order)
            const netFlow = dirCount[u][v] - dirCount[v][u];
            if (netFlow > 0 && pos[u] > pos[v]) {
                score += netFlow * 50000;
            } else if (netFlow < 0 && pos[v] > pos[u]) {
                score += (-netFlow) * 50000;
            } else if (netFlow === 0 && pairLastSwapDir[u][v] !== 0) {
                const wantUV = pairLastSwapDir[u][v] > 0;
                if ((wantUV && pos[u] > pos[v]) || (!wantUV && pos[v] > pos[u])) {
                    score += 500;
                }
            }
            if (span > 1) {
                // Penalize separating closely spaced bridged joints
                const proxWeight = 100000 / (Number.isFinite(dist) ? (dist + 50) : 4000);
                score += (span - 1) * (1000 + proxWeight);
            }
            score += span * (Number.isFinite(dist) ? Math.log10(dist + 10) : 4);
        }
        // Tie-breaker respects original table/appearance order instead of forcing numeric J1<J2 order
        for (let i = 0; i < n - 1; i++) {
            if (stackOrigIdx[order[i]] > stackOrigIdx[order[i + 1]]) {
                score += 0.01;
            }
        }
        return score;
    };

    // Exact global search for clusters up to 7 columns (7! = 5040) guarantees optimal directed + minimal-span order
    if (n <= 7) {
        let bestOrder = stacks.map((_, i) => i);
        let bestScore = scoreOrder(bestOrder);
        const cur = bestOrder.slice();
        const used = new Array(n).fill(false);

        const permute = (depth) => {
            if (depth === n) {
                const s = scoreOrder(cur);
                if (s < bestScore - 1e-9) {
                    bestScore = s;
                    bestOrder = cur.slice();
                }
                return;
            }
            for (let i = 0; i < n; i++) {
                if (used[i]) continue;
                used[i] = true;
                cur[depth] = i;
                permute(depth + 1);
                used[i] = false;
            }
        };
        permute(0);
        return bestOrder.map((idx) => stacks[idx]);
    }

    const buildDirectedOrder = () => {
        const inDeg = new Array(n).fill(0);
        const outEdges = Array.from({ length: n }, () => []);
        for (let u = 0; u < n; u++) {
            for (let v = u + 1; v < n; v++) {
                if (!pairConnected[u][v]) continue;
                const net = dirCount[u][v] - dirCount[v][u];
                const dir = net !== 0 ? net : pairLastSwapDir[u][v];
                if (dir > 0) {
                    outEdges[u].push(v);
                    inDeg[v]++;
                } else if (dir < 0) {
                    outEdges[v].push(u);
                    inDeg[u]++;
                }
            }
        }
        const order = [];
        const placed = new Set();
        while (order.length < n) {
            const ready = [];
            for (let i = 0; i < n; i++) {
                if (!placed.has(i) && inDeg[i] === 0) ready.push(i);
            }
            let pick = -1;
            if (ready.length > 0) {
                ready.sort((a, b) => stackOrigIdx[a] - stackOrigIdx[b]);
                if (order.length > 0) {
                    const prev = order[order.length - 1];
                    const connReady = ready.filter((r) => pairConnected[prev][r]);
                    if (connReady.length > 0) {
                        connReady.sort((a, b) => pairMinDist[prev][a] - pairMinDist[prev][b]);
                        pick = connReady[0];
                    }
                }
                if (pick === -1) pick = ready[0];
            } else {
                let minIn = Infinity;
                for (let i = 0; i < n; i++) {
                    if (!placed.has(i) && inDeg[i] < minIn) {
                        minIn = inDeg[i];
                        pick = i;
                    }
                }
            }
            placed.add(pick);
            order.push(pick);
            outEdges[pick].forEach((nb) => {
                if (!placed.has(nb)) inDeg[nb] = Math.max(0, inDeg[nb] - 1);
            });
        }
        return order;
    };

    const buildGreedyFrom = (start) => {
        const order = [start];
        const used = new Set([start]);
        while (order.length < n) {
            const cur = order[order.length - 1];
            let bestNext = -1;
            let bestCost = Infinity;

            undirectedAdj[cur].forEach((nb) => {
                if (used.has(nb)) return;
                const d = pairMinDist[cur][nb];
                const remDeg = [...undirectedAdj[nb]].filter((x) => !used.has(x)).length;
                const dirPenalty = dirCount[nb][cur] > dirCount[cur][nb] ? 50000 : (dirCount[cur][nb] > dirCount[nb][cur] ? -50 : 0);
                const cost = (Number.isFinite(d) ? d : 9999) + remDeg * 0.5 + dirPenalty;
                if (cost < bestCost) {
                    bestCost = cost;
                    bestNext = nb;
                }
            });

            if (bestNext === -1) {
                for (let cand = 0; cand < n; cand++) {
                    if (used.has(cand)) continue;
                    let minToPlaced = Infinity;
                    for (let p = order.length - 1; p >= 0; p--) {
                        if (pairConnected[order[p]][cand]) {
                            const d = pairMinDist[order[p]][cand];
                            const dirPenalty = dirCount[cand][order[p]] > dirCount[order[p]][cand] ? 50000 : 0;
                            const weighted = (order.length - 1 - p) * 10000 + (Number.isFinite(d) ? d : 5000) + dirPenalty;
                            if (weighted < minToPlaced) minToPlaced = weighted;
                        }
                    }
                    if (minToPlaced < bestCost) {
                        bestCost = minToPlaced;
                        bestNext = cand;
                    }
                }
            }

            if (bestNext === -1) {
                for (let cand = 0; cand < n; cand++) {
                    if (!used.has(cand)) {
                        bestNext = cand;
                        break;
                    }
                }
            }
            used.add(bestNext);
            order.push(bestNext);
        }
        return order;
    };

    const improveOrder = (initial) => {
        let best = initial.slice();
        let bestScore = scoreOrder(best);
        let improved = true;
        let guard = 0;
        while (improved && guard < 40) {
            improved = false;
            guard++;
            for (let i = 0; i < n; i++) {
                // Try relocating node i to any other index j
                for (let j = 0; j < n; j++) {
                    if (i === j) continue;
                    const reloc = best.slice();
                    const [moved] = reloc.splice(i, 1);
                    reloc.splice(j, 0, moved);
                    const sReloc = scoreOrder(reloc);
                    if (sReloc < bestScore - 1e-6) {
                        best = reloc;
                        bestScore = sReloc;
                        improved = true;
                    }
                }
            }
            for (let i = 0; i < n - 1; i++) {
                for (let j = i + 1; j < n; j++) {
                    const cand = best.slice();
                    const tmp = cand[i];
                    cand[i] = cand[j];
                    cand[j] = tmp;
                    const sSwap = scoreOrder(cand);
                    if (sSwap < bestScore - 1e-6) {
                        best = cand;
                        bestScore = sSwap;
                        improved = true;
                    }
                    if (j - i > 1) {
                        const rev = best.slice();
                        let l = i;
                        let r = j;
                        while (l < r) {
                            const t2 = rev[l];
                            rev[l] = rev[r];
                            rev[r] = t2;
                            l++;
                            r--;
                        }
                        const sRev = scoreOrder(rev);
                        if (sRev < bestScore - 1e-6) {
                            best = rev;
                            bestScore = sRev;
                            improved = true;
                        }
                    }
                }
            }
        }
        return { order: best, score: bestScore };
    };

    let globalBest = improveOrder(buildDirectedOrder());
    for (let s = 0; s < n; s++) {
        const res = improveOrder(buildGreedyFrom(s));
        if (res.score < globalBest.score) {
            globalBest = res;
        }
    }

    return globalBest.order.map((idx) => stacks[idx]);
}

function getLatestJointCode() {
    for (let i = appState.rows.length - 1; i >= 0; i--) {
        const f = (appState.rows[i].from || '').trim().toUpperCase();
        const t = (appState.rows[i].to || '').trim().toUpperCase();
        if (f && f === t) return f;
        if (/^J\d/i.test(t)) return t.split(',')[0].trim();
        if (/^J\d/i.test(f)) return f.split(',')[0].trim();
    }
    return 'J1';
}

function getRowKind(row, jointCodes) {
    const f = (row.from || '').trim().toUpperCase();
    const t = (row.to || '').trim().toUpperCase();
    if (f && t && f === t) {
        return isSelfLoopRow(row) ? 'loop' : 'center';
    }
    const fTokens = splitEndpointTokens(f);
    const tTokens = splitEndpointTokens(t);
    const fHasJoint = fTokens.some((tok) => jointCodes.has(tok) || isJointCode(tok));
    const tHasJoint = tTokens.some((tok) => jointCodes.has(tok) || isJointCode(tok));
    if (f && t && !fHasJoint && !tHasJoint) return 'midstrip';
    return 'normal';
}

// ==========================================
// TABLE OPERATIONS
// ==========================================
function addJointCenterRow(focusNew = false) {
    const existingCenters = appState.rows.filter((r) => {
        const f = (r.from || '').trim().toUpperCase();
        const t = (r.to || '').trim().toUpperCase();
        return f && f === t && !isSelfLoopRow(r);
    });
    const nextNum = existingCenters.length + 1;
    const jCode = 'J' + nextNum;

    appState.rows.push({
        id: generateId(),
        termF: 'B' + nextNum,
        from: jCode,
        to: jCode,
        termR: '',
        wireColor: ''
    });

    refreshUI();
    saveWorkspaceToStorage();
    if (focusNew) {
        focusLastTerminalInput(true);
    }
}

function addMidStripRow(focusNew = false) {
    const { jointsList } = parseTableModel();
    if (jointsList.length === 0) {
        appState.rows.push({
            id: generateId(),
            termF: 'B1',
            from: 'J1',
            to: 'J1',
            termR: '',
            wireColor: ''
        });
    }

    appState.rows.push({
        id: generateId(),
        termF: '',
        from: '10',
        to: '20',
        termR: '',
        wireColor: 'B-W'
    });

    refreshUI();
    saveWorkspaceToStorage();
    if (focusNew) {
        focusLastTerminalInput(false);
    }
}

function addRow(focusNew = false) {
    const activeJ = getLatestJointCode();
    appState.rows.push({
        id: generateId(),
        termF: '',
        from: '',
        to: activeJ,
        termR: 'B1',
        wireColor: ''
    });
    refreshUI();
    saveWorkspaceToStorage();

    if (focusNew) {
        focusLastTerminalInput(false);
    }
}

function focusLastTerminalInput(selectAll) {
    setTimeout(() => {
        const inputs = document.querySelectorAll('#cctTableBody .term-f-input');
        if (inputs.length > 0) {
            const last = inputs[inputs.length - 1];
            last.focus();
            if (selectAll) last.select();
        }
    }, 30);
}

function addRowToGroup(groupCode) {
    const groupKey = (!groupCode || groupCode === 'UNASSIGNED') ? getLatestJointCode() : groupCode;
    const primaryJ = splitEndpointTokens(groupKey)[0] || getLatestJointCode();
    appState.collapsedGroups.delete(groupKey);
    appState.rows.push({
        id: generateId(),
        termF: '',
        from: '',
        to: primaryJ,
        termR: 'B1',
        wireColor: '',
        jDwg: groupKey
    });
    refreshUI();
    saveWorkspaceToStorage();

    setTimeout(() => {
        const groupRows = document.querySelectorAll(`#cctTableBody tr[data-group-code="${groupKey}"]:not(.group-header-row) .term-f-input`);
        if (groupRows.length > 0) {
            groupRows[groupRows.length - 1].focus();
        }
    }, 30);
}

function updateRow(rowId, field, value) {
    const row = appState.rows.find((r) => r.id === rowId);
    if (!row) return;

    row[field] = (field === 'from' || field === 'to') ? value.toUpperCase() : value;

    const { jointCodes } = parseTableModel();
    appState.rows.forEach((r) => {
        const tr = document.querySelector(`tr[data-row-id="${r.id}"]`);
        if (!tr) return;
        const kind = getRowKind(r, jointCodes);
        tr.classList.toggle('row-center', kind === 'center');
        tr.classList.toggle('row-midstrip', kind === 'midstrip');
        tr.classList.toggle('row-loop', kind === 'loop');

        const jointTag = tr.querySelector('.row-tag-joint');
        const midTag = tr.querySelector('.row-tag-mid');
        const loopTag = tr.querySelector('.row-tag-loop');
        if (jointTag) jointTag.classList.toggle('hidden', kind !== 'center');
        if (midTag) midTag.classList.toggle('hidden', kind !== 'midstrip');
        if (loopTag) loopTag.classList.toggle('hidden', kind !== 'loop');
    });

    updateTitleBlockAndWatermark();
    renderDiagram();
    scheduleSaveWorkspace();
}

function startSwapCanvasAnimationLoop() {
    if (appState.swapRafId) {
        cancelAnimationFrame(appState.swapRafId);
        appState.swapRafId = null;
    }
    const step = () => {
        if (!appState.activeSwapAnim) return;
        const elapsed = performance.now() - appState.activeSwapAnim.startTime;
        if (elapsed >= appState.activeSwapAnim.duration) {
            appState.activeSwapAnim = null;
            appState.swapRafId = null;
            renderDiagram();
            return;
        }
        renderDiagram();
        appState.swapRafId = requestAnimationFrame(step);
    };
    appState.swapRafId = requestAnimationFrame(step);
}

function swapSingleRowFields(row) {
    if (!row) return;
    const tempEndpoint = row.from;
    row.from = row.to;
    row.to = tempEndpoint;

    const tempTerm = row.termF;
    row.termF = row.termR;
    row.termR = tempTerm;

    if (row.meta && typeof row.meta === 'object') {
        row.meta = {
            ...row.meta,
            termF: row.meta.termR || [],
            termR: row.meta.termF || [],
            accF: row.meta.accR || [],
            accR: row.meta.accF || [],
            tubeF: row.meta.tubeR || [],
            tubeR: row.meta.tubeF || [],
            noteF: row.meta.noteR || [],
            noteR: row.meta.noteF || [],
            dcF: row.meta.dcR || '',
            dcR: row.meta.dcF || '',
            markF: row.meta.markR || '',
            markR: row.meta.markF || ''
        };
    }

    row.swapSeq = (appState.swapSeqCounter = (appState.swapSeqCounter || 0) + 1);
}

function switchFromTo(rowId) {
    const row = appState.rows.find((r) => r.id === rowId);
    if (!row) return;

    const fTokens = splitEndpointTokens(row.from);
    const tTokens = splitEndpointTokens(row.to);
    const prevFromIsJoint = fTokens.length > 0 && fTokens.every(isJointCode);
    const prevToIsJoint = tTokens.length > 0 && tTokens.every(isJointCode);

    swapSingleRowFields(row);

    appState.selectedRowId = rowId;
    appState.activeSwapAnim = {
        rowId,
        startTime: performance.now(),
        duration: 480,
        prevFromIsJoint,
        prevToIsJoint
    };

    // In split-all mode, ensure the row's new destination group stays visible after FROM <-> TO swap
    if (prevFromIsJoint && prevToIsJoint && appState.sectionMode === 'split-all') {
        const nextPrimary = splitEndpointTokens(row.from)[0];
        if (nextPrimary) appState.collapsedGroups.delete(nextPrimary);
    }

    refreshUI();
    saveWorkspaceToStorage();

    const tr = document.querySelector(`#cctTableBody tr[data-row-id="${rowId}"]`);
    if (tr) {
        appState.selectedSectionCode = tr.dataset.groupCode || appState.selectedSectionCode;
        syncTableSelectionHighlights(false);
        tr.classList.remove('is-row-swapped');
        void tr.offsetWidth;
        tr.classList.add('is-row-swapped');
        setTimeout(() => tr.classList.remove('is-row-swapped'), 460);
    }

    startSwapCanvasAnimationLoop();
    showToast('FROM ↔ TO & TERM-F ↔ TERM-R SWITCHED');
}

function switchSectionFromTo(groupCode) {
    if (!groupCode) return;
    const model = parseTableModel();
    const groups = getGroupedTableRows(model.jointsList, model.jointCodes, model.clusters);
    const targetTokens = new Set(splitEndpointTokens(groupCode));
    let group = groups.find((g) => g.code === groupCode);
    if (!group && targetTokens.size > 0) {
        group = groups.find((g) => splitEndpointTokens(g.code).some((tok) => targetTokens.has(tok)));
    }
    if (!group || !group.rows || group.rows.length === 0) {
        showToast('SECTION JOINT TIDAK DITEMUKAN');
        return;
    }

    const rowsToSwap = group.rows.filter((r) => getRowKind(r, model.jointCodes) !== 'center');
    if (rowsToSwap.length === 0) {
        showToast(`SECTION ${group.code} BELUM ADA CCT UNTUK DISWITCH`);
        return;
    }

    const swappedIds = [];
    const movedSplitGroups = new Set();

    rowsToSwap.forEach((row) => {
        const fTokens = splitEndpointTokens(row.from);
        const tTokens = splitEndpointTokens(row.to);
        const prevFromIsJoint = fTokens.length > 0 && fTokens.every(isJointCode);
        const prevToIsJoint = tTokens.length > 0 && tTokens.every(isJointCode);

        swapSingleRowFields(row);
        if (row.id) swappedIds.push(row.id);

        if (prevFromIsJoint && prevToIsJoint && appState.sectionMode === 'split-all') {
            const nextPrimary = splitEndpointTokens(row.from)[0];
            if (nextPrimary) movedSplitGroups.add(nextPrimary);
        }
    });

    appState.collapsedGroups.delete(group.code);
    movedSplitGroups.forEach((gc) => appState.collapsedGroups.delete(gc));

    appState.selectedRowId = null;
    appState.selectedSectionCode = group.code;
    appState.activeSwapAnim = {
        rowId: swappedIds[0] || null,
        rowIds: new Set(swappedIds),
        sectionCode: group.code,
        startTime: performance.now(),
        duration: 520
    };

    refreshUI();
    saveWorkspaceToStorage();

    swappedIds.forEach((id) => {
        const tr = document.querySelector(`#cctTableBody tr[data-row-id="${id}"]`);
        if (tr) {
            tr.classList.remove('is-row-swapped');
            void tr.offsetWidth;
            tr.classList.add('is-row-swapped');
            setTimeout(() => tr.classList.remove('is-row-swapped'), 480);
        }
    });

    startSwapCanvasAnimationLoop();
    showToast(`SECTION ${group.code} DISWITCH (${swappedIds.length} CCT)`);
}

function deleteRow(rowId) {
    appState.rows = appState.rows.filter((r) => r.id !== rowId);
    if (appState.rows.length === 0) {
        appState.rows.push({ id: generateId(), termF: '', from: '', to: '', termR: '', wireColor: '' });
    }
    refreshUI();
    saveWorkspaceToStorage();
}

function hasAnyDrawingData() {
    return appState.rows.some((r) =>
        Boolean(
            String(r.from || '').trim() ||
            String(r.to || '').trim() ||
            String(r.termF || '').trim() ||
            String(r.termR || '').trim() ||
            String(r.wireColor || '').trim()
        )
    );
}

function clearAllData(skipStorageReset = false) {
    appState.importJobId++;
    if (appState.swapRafId) {
        cancelAnimationFrame(appState.swapRafId);
        appState.swapRafId = null;
    }
    appState.activeSwapAnim = null;
    appState.selectedSectionCode = null;
    appState.selectedRowId = null;
    appState.hoveredCctTarget = null;
    appState.cctHoverTargets = [];
    appState.ppcsTemplate = null;
    appState.collapsedGroups.clear();
    setDwgName('', false);
    appState.rows = [
        { id: generateId(), termF: '', from: '', to: '', termR: '', wireColor: '', completed: false }
    ];
    resetView();
    refreshUI();
    if (!skipStorageReset) {
        saveWorkspaceToStorage();
    }
    setTimeout(() => {
        const firstInput = document.querySelector('#cctTableBody .term-f-input');
        if (firstInput) firstInput.focus();
    }, 40);
}

function requestClearAllData() {
    if (!hasAnyDrawingData()) {
        clearAllData();
        return;
    }
    const backdrop = document.getElementById('clearConfirmBackdrop');
    if (!backdrop) {
        clearAllData();
        return;
    }
    backdrop.classList.remove('hidden');
}

async function loadSampleDiagram() {
    const jobId = ++appState.importJobId;
    showImportProgressModal('Memuat Sample PPCS', 'Mengunduh data sample PPCS...', 'Menyiapkan data...', 5);
    try {
        const res = await fetch('/assets/sample_ppcs.csv', { cache: 'no-cache' });
        if (!res.ok) throw new Error('Gagal mengunduh /assets/sample_ppcs.csv');
        const csvText = await res.text();
        if (jobId !== appState.importJobId) return;

        updateImportProgressModal('Membaca struktur CSV sample...', 'Parsing baris...', 18);
        await yieldToMain(0);

        const matrix = await parseCsvToMatrixChunked(csvText, jobId, (pct) => {
            if (jobId !== appState.importJobId) return;
            updateImportProgressModal('Membaca CSV sample PPCS...', 'Membaca baris...', 18 + Math.round(pct * 22));
        });
        if (!matrix || jobId !== appState.importJobId) return;

        await parseAndStreamMatrixIncrementally(matrix, jobId, 'Sample PPCS (YA00055329-007)');
    } catch (err) {
        console.error(err);
        hideImportProgressModal();
        showToast('GAGAL MEMUAT SAMPLE CSV');
    }
}

// ==========================================
// EXCEL / CSV IMPORT & EXPORT
// ==========================================
function downloadExcelTemplate() {
    if (typeof XLSX === 'undefined') {
        showToast('XLSX LIBRARY BELUM SIAP');
        return;
    }
    const templateData = [
        { 'TERM-F': 'B-5.5\nES2000-2 L=50', FROM: 'J1', TO: 'J1', 'TERM-R': '', COLOR: '', 'J-Dwg': 'J1' },
        { 'TERM-F': '7116-2873\n6 1345\nAESSX 0.75f W', FROM: '11', TO: 'J1', 'TERM-R': 'B-5.5\nES2000-2 L=50', COLOR: 'W', 'J-Dwg': 'J1' },
        { 'TERM-F': '1234-56\n101 1000\nAVSS 0.5 B-W\nJ=300/700', FROM: '10', TO: '20', 'TERM-R': '5678-90', COLOR: 'B-W', 'J-Dwg': 'J1' },
        { 'TERM-F': 'B-5.5\nES2000-2 L=50', FROM: 'J1', TO: '22', 'TERM-R': '7116-2873\n7 500\nAESSX 0.75f W-L', COLOR: 'W-L', 'J-Dwg': 'J1' }
    ];
    const ws = XLSX.utils.json_to_sheet(templateData);
    ws['!cols'] = [{ wch: 28 }, { wch: 10 }, { wch: 10 }, { wch: 28 }, { wch: 12 }, { wch: 10 }];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Joint_Data');
    XLSX.writeFile(wb, 'Joint_Drawing_Template.xlsx');
    showToast('TEMPLATE EXCEL DOWNLOADED');
}

function normalizeHeaderCell(val) {
    return String(val ?? '').trim().toUpperCase().replace(/\s+/g, ' ');
}

function cleanCellStr(val) {
    return String(val ?? '').replace(/\\n/g, '\n').trim();
}

function yieldToMain(delayMs = 0) {
    return new Promise((resolve) => setTimeout(resolve, delayMs));
}

function nextAnimFrame(delayMs = 0) {
    if (typeof requestAnimationFrame !== 'function') {
        return yieldToMain(delayMs);
    }
    return new Promise((resolve) => {
        if (delayMs > 0) {
            setTimeout(() => requestAnimationFrame(() => resolve()), delayMs);
        } else {
            requestAnimationFrame(() => resolve());
        }
    });
}

function showImportProgressModal(title, phase, pageText, percent) {
    const backdrop = document.getElementById('importProgressBackdrop');
    if (!backdrop) return;
    backdrop.classList.remove('hidden');
    const titleEl = document.getElementById('importProgressTitle');
    if (titleEl && title) titleEl.textContent = title;
    updateImportProgressModal(phase, pageText, percent);
}

function updateImportProgressModal(phase, pageText, percent) {
    const phaseEl = document.getElementById('importProgressPhase');
    const pagesEl = document.getElementById('importProgressPages');
    const pctEl = document.getElementById('importProgressPercent');
    const fillEl = document.getElementById('importProgressFill');
    const wrapEl = document.getElementById('importProgressBarWrap');

    const clamped = Math.max(0, Math.min(100, Math.round(Number(percent) || 0)));
    if (phaseEl && phase !== undefined && phase !== null) phaseEl.textContent = phase;
    if (pagesEl && pageText !== undefined && pageText !== null) pagesEl.textContent = pageText;
    if (pctEl) pctEl.textContent = `${clamped}%`;
    if (fillEl) fillEl.style.width = `${clamped}%`;
    if (wrapEl) wrapEl.setAttribute('aria-valuenow', String(clamped));
}

function hideImportProgressModal() {
    const backdrop = document.getElementById('importProgressBackdrop');
    if (backdrop) backdrop.classList.add('hidden');
}

async function parseCsvToMatrixChunked(text, jobId, onProgress = null, isCancelledFn = null) {
    const rows = [];
    let cur = [];
    let val = '';
    let inQuotes = false;
    const len = text.length;
    const chunkChars = 50000;
    let nextYield = chunkChars;

    for (let i = 0; i < len; i++) {
        const ch = text[i];
        if (inQuotes) {
            if (ch === '"' && text[i + 1] === '"') {
                val += '"';
                i++;
            } else if (ch === '"') {
                inQuotes = false;
            } else {
                val += ch;
            }
        } else {
            if (ch === '"') {
                inQuotes = true;
            } else if (ch === ',') {
                cur.push(val);
                val = '';
            } else if (ch === '\r') {
                continue;
            } else if (ch === '\n') {
                cur.push(val);
                while (cur.length > 0 && cur[cur.length - 1] === '') cur.pop();
                rows.push(cur);
                cur = [];
                val = '';
            } else {
                val += ch;
            }
        }

        if (i >= nextYield) {
            nextYield += chunkChars;
            const isCancelled = typeof isCancelledFn === 'function' ? isCancelledFn(jobId) : (jobId !== appState.importJobId);
            if (isCancelled) return null;
            if (typeof onProgress === 'function') onProgress(i / Math.max(1, len));
            await yieldToMain(0);
        }
    }
    if (val.length > 0 || cur.length > 0) {
        cur.push(val);
        while (cur.length > 0 && cur[cur.length - 1] === '') cur.pop();
        rows.push(cur);
    }
    if (typeof onProgress === 'function') onProgress(1);
    return rows;
}

async function streamImportedRowsProgressively(parsedRows, jobId, sourceSheetName = '') {
    const prevRows = appState.rows;
    appState.rows = parsedRows;
    const fullModel = parseTableModel();
    const orderedGroups = getGroupedTableRows(fullModel.jointsList, fullModel.jointCodes, fullModel.clusters);
    appState.rows = prevRows;

    const tbody = document.getElementById('cctTableBody');
    const totalSections = orderedGroups.length;
    const totalRows = parsedRows.length;

    appState.rows = [];
    appState.selectedSectionCode = null;
    appState.selectedRowId = null;
    appState.collapsedGroups.clear();
    if (tbody) tbody.innerHTML = '';

    const isLargeImport = totalRows > 180 || totalSections > 20;
    const sectionsPerYield = isLargeImport ? (totalSections > 50 ? 4 : 2) : 1;
    const canvasRedrawInterval = isLargeImport ? Math.max(3, Math.ceil(totalSections / 12)) : 1;
    let loadedSections = 0;

    for (let gIdx = 0; gIdx < totalSections; gIdx++) {
        if (jobId !== appState.importJobId) return;
        const group = orderedGroups[gIdx];

        // Default all CCT & Joint table sections to collapsed
        appState.collapsedGroups.add(group.code);
        group.rows.forEach((r) => appState.rows.push(r));

        if (tbody) {
            tbody.appendChild(createGroupHeaderRowEl(group, true, !isLargeImport));
        }

        loadedSections++;
        if (loadedSections % sectionsPerYield === 0 || loadedSections === totalSections) {
            const pct = 65 + Math.round((loadedSections / Math.max(1, totalSections)) * 35);
            updateImportProgressModal(
                `Menampilkan section ${group.code}...`,
                `Page ${loadedSections} / ${totalSections} · ${appState.rows.length}/${totalRows} CCT`,
                pct
            );
            updateTitleBlockAndWatermark();
            if (loadedSections % canvasRedrawInterval === 0 || loadedSections === totalSections) {
                fitView();
            }
            await yieldToMain(0);
        }
    }

    if (jobId !== appState.importJobId) return;

    updateTitleBlockAndWatermark();
    fitView();
    syncTableSearchHighlights();
    syncTableSelectionHighlights();
    saveWorkspaceToStorage();
    hideImportProgressModal();
    const sheetSuffix = sourceSheetName ? ` (${sourceSheetName})` : '';
    showToast(`IMPORTED ${totalRows} JOINT ROWS · ${totalSections} SECTIONS${sheetSuffix}`);
}

function selectWorkbookTargetSheet(workbook) {
    const names = Array.isArray(workbook?.SheetNames) ? workbook.SheetNames : [];
    if (names.length === 0) return { sheetName: null, isPpcs: false, isJoint: false, isAutoDetected: false };

    const exactJoint = names.find((name) => String(name || '').trim().toUpperCase() === 'JOINT');
    if (exactJoint) return { sheetName: exactJoint, isPpcs: false, isJoint: true, isAutoDetected: true };

    const partialJoint = names.find((name) => /(?:^|[\s_\-.])JOINT(?:$|[\s_\-.])/i.test(String(name || '').trim()));
    if (partialJoint) return { sheetName: partialJoint, isPpcs: false, isJoint: true, isAutoDetected: true };

    const exactPpcs = names.find((name) => String(name || '').trim().toUpperCase() === 'PPCS');
    if (exactPpcs) return { sheetName: exactPpcs, isPpcs: true, isJoint: false, isAutoDetected: true };

    const partialPpcs = names.find((name) => /(?:^|[\s_\-.])PPCS(?:$|[\s_\-.])/i.test(String(name || '').trim()));
    if (partialPpcs) return { sheetName: partialPpcs, isPpcs: true, isJoint: false, isAutoDetected: true };

    return { sheetName: names[0], isPpcs: false, isJoint: false, isAutoDetected: false };
}

function parseTsvToMatrix(text) {
    const rows = [];
    let cur = [];
    let val = '';
    let inQuotes = false;
    const str = String(text || '');

    for (let i = 0; i < str.length; i++) {
        const ch = str[i];
        if (inQuotes) {
            if (ch === '"' && str[i + 1] === '"') {
                val += '"';
                i++;
            } else if (ch === '"') {
                inQuotes = false;
            } else {
                val += ch;
            }
        } else {
            if (ch === '"' && val.length === 0) {
                inQuotes = true;
            } else if (ch === '\t') {
                cur.push(val);
                val = '';
            } else if (ch === '\r') {
                continue;
            } else if (ch === '\n') {
                cur.push(val);
                rows.push(cur);
                cur = [];
                val = '';
            } else {
                val += ch;
            }
        }
    }
    if (val.length > 0 || cur.length > 0) {
        cur.push(val);
        rows.push(cur);
    }
    return rows.filter((r) => r.some((cell) => String(cell || '').trim() !== ''));
}

function detectHeaderlessPpcsLayout(matrix) {
    const sampleRows = matrix
        .filter((r) => Array.isArray(r) && r.length >= 6 && r.some((c) => String(c || '').trim() !== ''))
        .slice(0, 25);
    if (sampleRows.length === 0) return null;

    const wireKindRe = /^(?:AESSX|AVSS|AVS|AEX|AV|CAVS|CIVUS|TXL|GXL|FLRY|SXL|TVSS|HFSSX|AESSXF|AVSSF|AVX|CIVUS-F)$/i;
    const wireSizeRe = /^\d+(?:\.\d+)?[fF]?$/;
    const shortEndpointRe = /^[A-Z0-9,./ -]{1,18}$/i;

    let bestFromIdx = -1;
    let bestScore = 0;

    for (const candidateFrom of [2, 1, 0, 3]) {
        let totalScore = 0;
        let matchedRows = 0;

        for (const r of sampleRows) {
            if (r.length <= candidateFrom + 5) continue;
            const f = cleanCellStr(r[candidateFrom]).toUpperCase();
            const t = cleanCellStr(r[candidateFrom + 1]).toUpperCase();
            if (!f && !t) continue;

            let rowScore = 0;
            const fTokens = splitEndpointTokens(f);
            const tTokens = splitEndpointTokens(t);
            const hasJoint = fTokens.some(isJointCode) || tTokens.some(isJointCode);
            if (hasJoint) rowScore += 3;
            if (f && t && shortEndpointRe.test(f) && shortEndpointRe.test(t)) rowScore += 1;

            const cct = cleanCellStr(r[candidateFrom + 2]);
            if (cct && /^[A-Z0-9-]{1,12}$/i.test(cct)) rowScore += 1;

            const kind = cleanCellStr(r[candidateFrom + 3]);
            if (kind && (wireKindRe.test(kind) || /^[A-Z]{2,7}$/.test(kind))) rowScore += 2;

            const size = cleanCellStr(r[candidateFrom + 4]);
            if (size && wireSizeRe.test(size)) rowScore += 2;

            const color = cleanCellStr(r[candidateFrom + 5]);
            if (color && parseWireColorSpec(color).matched) rowScore += 1.5;

            const wire = cleanCellStr(r[candidateFrom + 6]);
            if (wire && /\s/.test(wire) && (wireKindRe.test(wire.split(/\s+/)[0]) || /\d+(?:\.\d+)?[fF]?\s+[A-Z]/i.test(wire))) {
                rowScore += 3;
            }

            const cLen = cleanCellStr(r[candidateFrom + 7]);
            if (cLen && /^\d+(?:\.\d+)?$/.test(cLen)) rowScore += 2;

            const jDwg = cleanCellStr(r[candidateFrom + 9]).toUpperCase();
            if (jDwg && splitEndpointTokens(jDwg).some(isJointCode)) rowScore += 3;

            const termF = cleanCellStr(r[candidateFrom + 14]);
            const termR = cleanCellStr(r[candidateFrom + 21]);
            if (isJointTerminalName(termF) || isJointTerminalName(termR)) rowScore += 2.5;

            if (rowScore >= 5) matchedRows++;
            totalScore += rowScore;
        }

        const avgScore = totalScore / Math.max(1, sampleRows.length);
        if (matchedRows > 0 && avgScore >= 6 && totalScore > bestScore) {
            bestScore = totalScore;
            bestFromIdx = candidateFrom;
        }
    }

    if (bestFromIdx === -1) return null;

    const maxCols = sampleRows.reduce((m, r) => Math.max(m, r.length), 0);
    return {
        headerRowIdx: -1,
        startRowIdx: 0,
        noIdx: bestFromIdx >= 2 ? bestFromIdx - 2 : -1,
        assyNoIdx: bestFromIdx >= 1 ? bestFromIdx - 1 : -1,
        fromIdx: bestFromIdx,
        toIdx: bestFromIdx + 1,
        cctIdx: bestFromIdx + 2 < maxCols ? bestFromIdx + 2 : -1,
        kindIdx: bestFromIdx + 3 < maxCols ? bestFromIdx + 3 : -1,
        sizeIdx: bestFromIdx + 4 < maxCols ? bestFromIdx + 4 : -1,
        colorIdx: bestFromIdx + 5 < maxCols ? bestFromIdx + 5 : -1,
        wireIdx: bestFromIdx + 6 < maxCols ? bestFromIdx + 6 : -1,
        lenIdx: bestFromIdx + 7 < maxCols ? bestFromIdx + 7 : -1,
        baseIdx: bestFromIdx + 8 < maxCols ? bestFromIdx + 8 : -1,
        jDwgIdx: bestFromIdx + 9 < maxCols ? bestFromIdx + 9 : -1,
        sDwgIdx: bestFromIdx + 10 < maxCols ? bestFromIdx + 10 : -1,
        wireShieldIdx: bestFromIdx + 11 < maxCols ? bestFromIdx + 11 : -1,
        hDwgIdx: bestFromIdx + 12 < maxCols ? bestFromIdx + 12 : -1,
        twistIdx: bestFromIdx + 13 < maxCols ? bestFromIdx + 13 : -1,
        termFIdx: bestFromIdx + 14 < maxCols ? bestFromIdx + 14 : -1,
        noteFIdx: bestFromIdx + 15 < maxCols ? bestFromIdx + 15 : -1,
        dcFIdx: bestFromIdx + 16 < maxCols ? bestFromIdx + 16 : -1,
        accF1Idx: bestFromIdx + 17 < maxCols ? bestFromIdx + 17 : -1,
        accF2Idx: bestFromIdx + 18 < maxCols ? bestFromIdx + 18 : -1,
        tubeFIdx: bestFromIdx + 19 < maxCols ? bestFromIdx + 19 : -1,
        tubeF2Idx: -1,
        markFIdx: bestFromIdx + 20 < maxCols ? bestFromIdx + 20 : -1,
        termRIdx: bestFromIdx + 21 < maxCols ? bestFromIdx + 21 : -1,
        noteRIdx: bestFromIdx + 22 < maxCols ? bestFromIdx + 22 : -1,
        dcRIdx: bestFromIdx + 23 < maxCols ? bestFromIdx + 23 : -1,
        accR1Idx: bestFromIdx + 24 < maxCols ? bestFromIdx + 24 : -1,
        accR2Idx: bestFromIdx + 25 < maxCols ? bestFromIdx + 25 : -1,
        tubeRIdx: bestFromIdx + 26 < maxCols ? bestFromIdx + 26 : -1,
        tubeR2Idx: -1,
        markRIdx: bestFromIdx + 27 < maxCols ? bestFromIdx + 27 : -1,
        legacyTermIdx: -1,
        isPPCSFormat: true,
        formatLabel: 'PPCS'
    };
}

function detectSimpleTablePaste(matrix) {
    const sampleRows = matrix
        .filter((r) => Array.isArray(r) && r.length >= 2 && r.some((c) => String(c || '').trim() !== ''))
        .slice(0, 20);
    if (sampleRows.length === 0) return null;

    const maxCols = sampleRows.reduce((m, r) => Math.max(m, r.length), 0);
    if (maxCols < 2 || maxCols > 8) return null;

    const scoreEndpointPair = (idxA, idxB) => {
        let score = 0;
        for (const r of sampleRows) {
            const a = cleanCellStr(r[idxA]).toUpperCase();
            const b = cleanCellStr(r[idxB]).toUpperCase();
            if (!a && !b) continue;
            if (a.includes('\n') || b.includes('\n')) {
                score -= 2;
                continue;
            }
            const aTokens = splitEndpointTokens(a);
            const bTokens = splitEndpointTokens(b);
            if (aTokens.some(isJointCode) || bTokens.some(isJointCode)) score += 3;
            if (a.length <= 14 && b.length <= 14) score += 1;
        }
        return score;
    };

    // Check [Term-F, From, To, Term-R, Color, J-Dwg] vs [From, To, Term-F, Term-R, Color, J-Dwg]
    const appTableScore = maxCols >= 3 ? scoreEndpointPair(1, 2) : -999;
    const fromFirstScore = scoreEndpointPair(0, 1);

    if (appTableScore >= fromFirstScore && appTableScore > 0 && maxCols >= 3) {
        return {
            startRowIdx: 0,
            termFIdx: 0,
            fromIdx: 1,
            toIdx: 2,
            termRIdx: maxCols >= 4 ? 3 : -1,
            colorIdx: maxCols >= 5 ? 4 : -1,
            jDwgIdx: maxCols >= 6 ? 5 : -1,
            cctIdx: -1,
            kindIdx: -1,
            sizeIdx: -1,
            wireIdx: -1,
            lenIdx: -1,
            tubeFIdx: -1,
            tubeF2Idx: -1,
            tubeRIdx: -1,
            tubeR2Idx: -1,
            accF1Idx: -1,
            accF2Idx: -1,
            accR1Idx: -1,
            accR2Idx: -1,
            noteFIdx: -1,
            noteRIdx: -1,
            legacyTermIdx: -1,
            isPPCSFormat: false,
            formatLabel: 'TABLE'
        };
    }

    if (fromFirstScore > 0) {
        return {
            startRowIdx: 0,
            fromIdx: 0,
            toIdx: 1,
            termFIdx: maxCols >= 3 ? 2 : -1,
            termRIdx: maxCols >= 4 ? 3 : -1,
            colorIdx: maxCols >= 5 ? 4 : -1,
            jDwgIdx: maxCols >= 6 ? 5 : -1,
            cctIdx: -1,
            kindIdx: -1,
            sizeIdx: -1,
            wireIdx: -1,
            lenIdx: -1,
            tubeFIdx: -1,
            tubeF2Idx: -1,
            tubeRIdx: -1,
            tubeR2Idx: -1,
            accF1Idx: -1,
            accF2Idx: -1,
            accR1Idx: -1,
            accR2Idx: -1,
            noteFIdx: -1,
            noteRIdx: -1,
            legacyTermIdx: -1,
            isPPCSFormat: false,
            formatLabel: 'TABLE'
        };
    }

    return null;
}

function findSpreadsheetLayout(matrix, allowHeaderlessFallback = false) {
    if (!Array.isArray(matrix) || matrix.length === 0) return null;
    const searchLimit = Math.min(matrix.length, 60);

    for (let r = 0; r < searchLimit; r++) {
        const rowCells = matrix[r];
        if (!Array.isArray(rowCells)) continue;

        const tempMap = {};
        rowCells.forEach((cell, cIdx) => {
            const norm = normalizeHeaderCell(cell);
            if (norm && tempMap[norm] === undefined) {
                tempMap[norm] = cIdx;
            }
        });

        if (tempMap['FROM'] !== undefined && tempMap['TO'] !== undefined) {
            const findCol = (candidates) => {
                for (const name of candidates) {
                    if (tempMap[name] !== undefined) return tempMap[name];
                }
                return -1;
            };
            const findColPrefix = (prefix) => {
                const key = Object.keys(tempMap).find((k) => k.startsWith(prefix));
                return key !== undefined ? tempMap[key] : -1;
            };

            const termFIdx = findCol(['TERM-F', 'TERMF', 'TERM F', 'TERM_F']);
            const termRIdx = findCol(['TERM-R', 'TERMR', 'TERM R', 'TERM_R']);
            const legacyTermKey = Object.keys(tempMap).find((k) => k.includes('TERMINAL'));
            const cctIdx = findCol(['CCT NO', 'CCT', 'CIRCUIT', 'NO CCT']);
            const lenIdx = findCol(['C-LENGTH', 'LENGTH', 'C LENGTH', 'C_LENGTH']);
            const wireIdx = findCol(['WIRE']);
            const kindIdx = findCol(['KIND']);
            const sizeIdx = findCol(['SIZE']);
            let colorIdx = findCol(['WIRE COLOR', 'WIRE_COLOR', 'COLOR', 'COLOP', 'WARNA']);
            if (colorIdx === -1) colorIdx = findColPrefix('COLO');

            const isPPCSFormat = cctIdx !== -1 || wireIdx !== -1 || lenIdx !== -1;

            return {
                headerRowIdx: r,
                startRowIdx: r + 1,
                noIdx: findCol(['NO', 'NO.']),
                assyNoIdx: findCol(['ASSY NO', 'ASSY_NO', 'ASSY']),
                fromIdx: tempMap['FROM'],
                toIdx: tempMap['TO'],
                baseIdx: findCol(['BASE']),
                jDwgIdx: findCol(['J-DWG', 'JDWG', 'J DWG', 'J_DWG']),
                sDwgIdx: findCol(['S-DWG', 'SDWG', 'S DWG']),
                wireShieldIdx: findCol(['WIRE SHIELD', 'WIRESHIELD', 'SHIELD']),
                hDwgIdx: findCol(['H-DWG', 'HDWG', 'H DWG']),
                twistIdx: findCol(['TWIST']),
                termFIdx,
                termRIdx,
                legacyTermIdx: legacyTermKey ? tempMap[legacyTermKey] : -1,
                cctIdx,
                lenIdx,
                wireIdx,
                kindIdx,
                sizeIdx,
                colorIdx,
                tubeFIdx: findCol(['TUBE-F1', 'TUBE-F', 'TUBE F1', 'TUBEF1']),
                tubeF2Idx: findCol(['TUBE-F2', 'TUBE F2', 'TUBEF2']),
                tubeRIdx: findCol(['TUBE-R1', 'TUBE-R', 'TUBE R1', 'TUBER1']),
                tubeR2Idx: findCol(['TUBE-R2', 'TUBE R2', 'TUBER2']),
                accF1Idx: findCol(['ACC-F1', 'ACCF1', 'ACC F1', 'ACC-F', 'ACCF']),
                accF2Idx: findCol(['ACC-F2', 'ACCF2', 'ACC F2']),
                accR1Idx: findCol(['ACC-R1', 'ACCR1', 'ACC R1', 'ACC-R', 'ACCR']),
                accR2Idx: findCol(['ACC-R2', 'ACCR2', 'ACC R2']),
                noteFIdx: findCol(['NOTE-F', 'NOTE F']),
                noteRIdx: findCol(['NOTE-R', 'NOTE R', 'NOTE-P']),
                dcFIdx: findCol(['DC-F', 'DC F']),
                dcRIdx: findCol(['DC-R', 'DC R', 'DC-P']),
                markFIdx: findCol(['MARK-F', 'MARK F']),
                markRIdx: findCol(['MARK-R', 'MARK R', 'MARK-P']),
                isPPCSFormat,
                formatLabel: isPPCSFormat ? 'PPCS' : 'EXCEL'
            };
        }
    }

    if (allowHeaderlessFallback) {
        return detectHeaderlessPpcsLayout(matrix) || detectSimpleTablePaste(matrix);
    }
    return null;
}

function parseSpreadsheetSingleRow(rowCells, layout) {
    if (!Array.isArray(rowCells)) return null;
    const {
        noIdx = -1,
        assyNoIdx = -1,
        fromIdx,
        toIdx,
        baseIdx = -1,
        jDwgIdx,
        sDwgIdx = -1,
        wireShieldIdx = -1,
        hDwgIdx = -1,
        twistIdx = -1,
        termFIdx,
        termRIdx,
        legacyTermIdx,
        cctIdx,
        lenIdx,
        wireIdx,
        kindIdx,
        sizeIdx,
        colorIdx,
        tubeFIdx,
        tubeF2Idx = -1,
        tubeRIdx,
        tubeR2Idx = -1,
        accF1Idx = -1,
        accF2Idx = -1,
        accR1Idx = -1,
        accR2Idx = -1,
        noteFIdx,
        noteRIdx,
        dcFIdx = -1,
        dcRIdx = -1,
        markFIdx = -1,
        markRIdx = -1,
        isPPCSFormat
    } = layout;

    const from = cleanCellStr(rowCells[fromIdx]).toUpperCase();
    const to = cleanCellStr(rowCells[toIdx]).toUpperCase();
    const jDwg = jDwgIdx !== -1 ? cleanCellStr(rowCells[jDwgIdx]).toUpperCase() : '';

    if (!from && !to) return null;
    if (from === 'FROM' && to === 'TO') return null;

    const fTokens = splitEndpointTokens(from);
    const tTokens = splitEndpointTokens(to);
    const hasEndpointJoint = fTokens.some(isJointCode) || tTokens.some(isJointCode);

    // Accept rows that reference any joint code (including J0!) in FROM or TO even when J-Dwg column is blank
    if (jDwgIdx !== -1 && !jDwg && !hasEndpointJoint) {
        return null;
    }

    const effectiveJDwg = jDwg || (hasEndpointJoint ? [...fTokens, ...tTokens].filter(isJointCode).join(',') : '');

    let termF = termFIdx !== -1 ? cleanCellStr(rowCells[termFIdx]) : '';
    let termR = termRIdx !== -1 ? cleanCellStr(rowCells[termRIdx]) : '';
    let wireColor = colorIdx !== -1 ? cleanCellStr(rowCells[colorIdx]) : '';
    let bridgeSpec = '';
    let rowMeta = null;

    const swapTermSides = shouldSwapTerminalSides(from, to, termF, termR);
    if (swapTermSides) {
        const tmpTerm = termF;
        termF = termR;
        termR = tmpTerm;
    }

    if (isPPCSFormat) {
        const noVal = noIdx !== -1 ? cleanCellStr(rowCells[noIdx]) : '';
        const assyNo = assyNoIdx !== -1 ? cleanCellStr(rowCells[assyNoIdx]) : '';
        const baseVal = baseIdx !== -1 ? cleanCellStr(rowCells[baseIdx]) : '';
        const sDwg = sDwgIdx !== -1 ? cleanCellStr(rowCells[sDwgIdx]) : '';
        const wireShield = wireShieldIdx !== -1 ? cleanCellStr(rowCells[wireShieldIdx]) : '';
        const hDwg = hDwgIdx !== -1 ? cleanCellStr(rowCells[hDwgIdx]) : '';
        const twist = twistIdx !== -1 ? cleanCellStr(rowCells[twistIdx]) : '';
        const cct = cctIdx !== -1 ? cleanCellStr(rowCells[cctIdx]) : '';
        const cLen = lenIdx !== -1 ? cleanCellStr(rowCells[lenIdx]) : '';
        let kind = kindIdx !== -1 ? cleanCellStr(rowCells[kindIdx]) : '';
        let size = sizeIdx !== -1 ? cleanCellStr(rowCells[sizeIdx]) : '';
        const wireColVal = wireIdx !== -1 ? cleanCellStr(rowCells[wireIdx]) : '';
        const wireCombined = [kind, size, wireColor].filter(Boolean).join(' ');
        const wire = wireCombined || wireColVal;

        if ((!kind || !size || !wireColor) && wireColVal) {
            const wParts = wireColVal.split(/\s+/).filter(Boolean);
            if (!kind && wParts[0]) kind = wParts[0];
            if (!size && wParts[1] && WIRE_SIZE_TOKEN_RE.test(wParts[1])) size = wParts[1];
            if (!wireColor && wParts.length >= 2) {
                const candidateColor = wParts.slice(2).join(' ') || wParts[wParts.length - 1];
                if (candidateColor && parseWireColorSpec(candidateColor).matched) {
                    wireColor = candidateColor;
                }
            }
        }

        let accF1 = accF1Idx !== -1 ? cleanCellStr(rowCells[accF1Idx]) : '';
        let accF2 = accF2Idx !== -1 ? cleanCellStr(rowCells[accF2Idx]) : '';
        let accR1 = accR1Idx !== -1 ? cleanCellStr(rowCells[accR1Idx]) : '';
        let accR2 = accR2Idx !== -1 ? cleanCellStr(rowCells[accR2Idx]) : '';
        let tubeF = tubeFIdx !== -1 ? cleanCellStr(rowCells[tubeFIdx]) : '';
        let tubeF2 = tubeF2Idx !== -1 ? cleanCellStr(rowCells[tubeF2Idx]) : '';
        let tubeR = tubeRIdx !== -1 ? cleanCellStr(rowCells[tubeRIdx]) : '';
        let tubeR2 = tubeR2Idx !== -1 ? cleanCellStr(rowCells[tubeR2Idx]) : '';
        let noteF = noteFIdx !== -1 ? cleanCellStr(rowCells[noteFIdx]) : '';
        let noteR = noteRIdx !== -1 ? cleanCellStr(rowCells[noteRIdx]) : '';
        let dcF = dcFIdx !== -1 ? cleanCellStr(rowCells[dcFIdx]) : '';
        let dcR = dcRIdx !== -1 ? cleanCellStr(rowCells[dcRIdx]) : '';
        let markF = markFIdx !== -1 ? cleanCellStr(rowCells[markFIdx]) : '';
        let markR = markRIdx !== -1 ? cleanCellStr(rowCells[markRIdx]) : '';

        if (swapTermSides) {
            [accF1, accR1] = [accR1, accF1];
            [accF2, accR2] = [accR2, accF2];
            [tubeF, tubeR] = [tubeR, tubeF];
            [tubeF2, tubeR2] = [tubeR2, tubeF2];
            [noteF, noteR] = [noteR, noteF];
            [dcF, dcR] = [dcR, dcF];
            [markF, markR] = [markR, markF];
        }

        const cctLenLine = [cct, cLen].filter(Boolean).join(' ');
        const wireLines = [cctLenLine, wire].filter(Boolean);

        const fromIsJoint = fTokens.length > 0 && fTokens.every(isJointCode);
        const toIsJoint = tTokens.length > 0 && tTokens.every(isJointCode);

        const fAccs = [accF1, accF2].filter(Boolean);
        const rAccs = [accR1, accR2].filter(Boolean);
        const fTubes = [tubeF, tubeF2].filter(Boolean);
        const rTubes = [tubeR, tubeR2].filter(Boolean);
        const fNotes = [noteF].filter(Boolean);
        const rNotes = [noteR].filter(Boolean);

        const origTermF = termF;
        const origTermR = termR;

        const fParts = [termF, ...fAccs, ...fTubes, ...fNotes].filter(Boolean);
        const rParts = [termR, ...rAccs, ...rTubes, ...rNotes].filter(Boolean);

        if (fromIsJoint && toIsJoint) {
            bridgeSpec = wireLines.join('\n');
            // Write CCT No, Length, Kind/Size/Color visibly into the CCT Table for J-J & Self-Loop rows too
            fParts.push(...wireLines);
        } else if (toIsJoint && !fromIsJoint) {
            fParts.push(...wireLines);
        } else if (fromIsJoint && !toIsJoint) {
            rParts.push(...wireLines);
        } else {
            fParts.push(...wireLines);
        }

        termF = fParts.join('\n');
        termR = rParts.join('\n');

        rowMeta = {
            no: noVal,
            assyNo,
            cct,
            len: cLen,
            kind,
            size,
            color: wireColor,
            base: baseVal,
            sDwg,
            wireShield,
            hDwg,
            twist,
            termF: origTermF ? origTermF.split('\n').map((s) => s.trim()).filter(Boolean) : [],
            accF: fAccs,
            tubeF: fTubes,
            noteF: fNotes,
            dcF,
            markF,
            termR: origTermR ? origTermR.split('\n').map((s) => s.trim()).filter(Boolean) : [],
            accR: rAccs,
            tubeR: rTubes,
            noteR: rNotes,
            dcR,
            markR
        };
    } else if (termFIdx === -1 && termRIdx === -1 && legacyTermIdx !== -1) {
        const legacyVal = cleanCellStr(rowCells[legacyTermIdx]);
        const fromIsJoint = fTokens.length > 0 && fTokens.every(isJointCode);
        const toIsJoint = tTokens.length > 0 && tTokens.every(isJointCode);
        if (fromIsJoint && !toIsJoint) {
            termR = legacyVal;
        } else {
            termF = legacyVal;
        }
    }

    return {
        id: generateId(),
        termF,
        from,
        to,
        termR,
        wireColor,
        bridgeSpec,
        jDwg: effectiveJDwg,
        meta: rowMeta,
        completed: false
    };
}

async function parseSpreadsheetMatrixToRows(matrix, options = {}) {
    const { isClipboardPaste = false, jobId = null, isCancelled = null } = options;
    if (!Array.isArray(matrix) || matrix.length === 0) {
        return { rows: [], formatLabel: '', hasJDwgCol: false, headerMissing: true };
    }

    const layout = findSpreadsheetLayout(matrix, isClipboardPaste);
    if (!layout) {
        return { rows: [], formatLabel: '', hasJDwgCol: false, headerMissing: true };
    }

    const parsedRows = [];
    for (let r = layout.startRowIdx; r < matrix.length; r++) {
        if (jobId !== null && (r - layout.startRowIdx) % 80 === 0) {
            const cancelled = typeof isCancelled === 'function' ? isCancelled(jobId) : (jobId !== appState.importJobId);
            if (cancelled) {
                return { rows: [], formatLabel: layout.formatLabel, hasJDwgCol: layout.jDwgIdx !== -1, cancelled: true };
            }
            await yieldToMain(0);
        }
        const parsedRow = parseSpreadsheetSingleRow(matrix[r], layout);
        if (parsedRow) parsedRows.push(parsedRow);
    }

    return {
        rows: parsedRows,
        formatLabel: layout.formatLabel,
        hasJDwgCol: layout.jDwgIdx !== -1,
        headerMissing: false
    };
}

function extractPpcsTemplateFromMatrix(matrix, layout, sheetName = 'PPCS') {
    if (!layout || layout.headerRowIdx === undefined || layout.headerRowIdx < 0) return null;
    const rawHeaders = Array.isArray(matrix[layout.headerRowIdx]) ? matrix[layout.headerRowIdx] : [];
    const headers = rawHeaders.map((c) => String(c ?? '').trim());
    if (headers.length < 6) return null;
    const bannerRows = matrix.slice(0, layout.headerRowIdx).map((r) =>
        Array.isArray(r) ? r.map((c) => (c === undefined || c === null ? '' : String(c))) : []
    );
    return {
        sheetName: String(sheetName || 'PPCS').trim() || 'PPCS',
        bannerRows,
        headers
    };
}

async function parseAndStreamMatrixIncrementally(matrix, jobId, sourceLabel = '') {
    const layout = findSpreadsheetLayout(matrix, false);
    if (!layout) {
        hideImportProgressModal();
        showToast('HEADER KOLOM FROM & TO TIDAK DITEMUKAN');
        return;
    }

    appState.ppcsTemplate = extractPpcsTemplateFromMatrix(matrix, layout, 'PPCS');

    const totalMatrixRows = Math.max(1, matrix.length - layout.startRowIdx);
    const batchMatrixSize = Math.max(18, Math.min(45, Math.ceil(totalMatrixRows / 14)));

    appState.rows = [];
    appState.selectedSectionCode = null;
    appState.selectedRowId = null;
    appState.hoveredCctTarget = null;
    appState.collapsedGroups.clear();

    let totalParsedCount = 0;
    let lastSectionCount = 0;
    let redrawTick = 0;

    for (let r = layout.startRowIdx; r < matrix.length; r += batchMatrixSize) {
        if (jobId !== appState.importJobId) return;

        const batchEnd = Math.min(matrix.length, r + batchMatrixSize);
        let addedInBatch = 0;
        for (let i = r; i < batchEnd; i++) {
            const parsedRow = parseSpreadsheetSingleRow(matrix[i], layout);
            if (parsedRow) {
                appState.rows.push(parsedRow);
                totalParsedCount++;
                addedInBatch++;
            }
        }

        const doneRows = batchEnd - layout.startRowIdx;
        const pct = 40 + Math.round((doneRows / totalMatrixRows) * 58);

        if (addedInBatch > 0) {
            const { jointsList, jointCodes, clusters } = parseTableModel();
            const groups = getGroupedTableRows(jointsList, jointCodes, clusters);
            groups.forEach((g) => appState.collapsedGroups.add(g.code));
            lastSectionCount = groups.length;

            renderTableRows();
            updateTitleBlockAndWatermark();
            redrawTick++;
            if (redrawTick % 2 === 1 || batchEnd >= matrix.length) {
                fitView();
            }

            updateImportProgressModal(
                `Mem-parse & menampilkan bertahap (${totalParsedCount} CCT)...`,
                `Page ${lastSectionCount} Section · Baris ${doneRows}/${totalMatrixRows}`,
                pct
            );
        } else {
            updateImportProgressModal(
                `Memindai baris ${doneRows}/${totalMatrixRows}...`,
                `Page ${lastSectionCount} Section`,
                pct
            );
        }

        await yieldToMain(0);
    }

    if (jobId !== appState.importJobId) return;

    if (totalParsedCount === 0) {
        clearAllData(true);
        hideImportProgressModal();
        showToast(layout.jDwgIdx !== -1 ? 'TIDAK ADA BARIS DENGAN VALUE J-DWG / JOINT' : 'FORMAT KOLOM TIDAK SESUAI');
        return;
    }

    updateImportProgressModal('Finalisasi schematic...', `Total ${lastSectionCount} Section · ${totalParsedCount} CCT`, 100);
    collapseAllTableGroups(false);
    updateTitleBlockAndWatermark();
    fitView();
    syncTableSearchHighlights();
    syncTableSelectionHighlights();
    saveWorkspaceToStorage();
    await yieldToMain(40);
    hideImportProgressModal();

    const suffix = sourceLabel ? ` (${sourceLabel})` : '';
    showToast(`IMPORTED ${totalParsedCount} JOINT ROWS · ${lastSectionCount} SECTIONS${suffix}`);
}

async function readAndStreamWorksheetIncrementally(worksheet, sheetLabel, jobId) {
    if (!worksheet || !worksheet['!ref']) {
        hideImportProgressModal();
        showToast('SHEET EXCEL KOSONG');
        return;
    }

    const fullRange = XLSX.utils.decode_range(worksheet['!ref']);
    const headerScanEnd = Math.min(fullRange.e.r, fullRange.s.r + 59);
    const headerMatrix = XLSX.utils.sheet_to_json(worksheet, {
        header: 1,
        defval: '',
        range: { s: { r: fullRange.s.r, c: fullRange.s.c }, e: { r: headerScanEnd, c: fullRange.e.c } }
    });

    const layout = findSpreadsheetLayout(headerMatrix, false);
    if (!layout) {
        hideImportProgressModal();
        showToast('HEADER KOLOM FROM & TO TIDAK DITEMUKAN');
        return;
    }

    const rawSheetTitle = String(sheetLabel || 'PPCS').replace(/^Sheet:\s*/i, '').trim() || 'PPCS';
    appState.ppcsTemplate = extractPpcsTemplateFromMatrix(headerMatrix, layout, rawSheetTitle);

    const firstDataAbsRow = fullRange.s.r + layout.startRowIdx;
    const totalExcelRows = Math.max(1, fullRange.e.r - firstDataAbsRow + 1);
    const chunkHeight = Math.max(24, Math.min(60, Math.ceil(totalExcelRows / 14)));

    appState.rows = [];
    appState.selectedSectionCode = null;
    appState.selectedRowId = null;
    appState.hoveredCctTarget = null;
    appState.collapsedGroups.clear();

    let totalParsedCount = 0;
    let lastSectionCount = 0;

    for (let absR = firstDataAbsRow; absR <= fullRange.e.r; absR += chunkHeight) {
        if (jobId !== appState.importJobId) return;

        const absEnd = Math.min(fullRange.e.r, absR + chunkHeight - 1);
        const chunkMatrix = XLSX.utils.sheet_to_json(worksheet, {
            header: 1,
            defval: '',
            range: { s: { r: absR, c: fullRange.s.c }, e: { r: absEnd, c: fullRange.e.c } }
        });

        let addedInBatch = 0;
        chunkMatrix.forEach((rowCells) => {
            const parsedRow = parseSpreadsheetSingleRow(rowCells, layout);
            if (parsedRow) {
                appState.rows.push(parsedRow);
                totalParsedCount++;
                addedInBatch++;
            }
        });

        const doneRows = absEnd - firstDataAbsRow + 1;
        const pct = 35 + Math.round((doneRows / totalExcelRows) * 63);

        if (addedInBatch > 0) {
            const { jointsList, jointCodes, clusters } = parseTableModel();
            const groups = getGroupedTableRows(jointsList, jointCodes, clusters);
            groups.forEach((g) => appState.collapsedGroups.add(g.code));
            lastSectionCount = groups.length;

            renderTableRows();
            updateTitleBlockAndWatermark();
            fitView();
        }

        updateImportProgressModal(
            `Parsing & merender bertahap (${totalParsedCount} CCT)...`,
            `Page ${lastSectionCount} Section · Baris ${doneRows}/${totalExcelRows}`,
            pct
        );
        await yieldToMain(0);
    }

    if (jobId !== appState.importJobId) return;

    if (totalParsedCount === 0) {
        clearAllData(true);
        hideImportProgressModal();
        showToast(layout.jDwgIdx !== -1 ? 'TIDAK ADA BARIS DENGAN VALUE J-DWG / JOINT' : 'FORMAT KOLOM TIDAK SESUAI');
        return;
    }

    updateImportProgressModal('Finalisasi schematic...', `Total ${lastSectionCount} Section · ${totalParsedCount} CCT`, 100);
    collapseAllTableGroups(false);
    updateTitleBlockAndWatermark();
    fitView();
    syncTableSearchHighlights();
    syncTableSelectionHighlights();
    saveWorkspaceToStorage();
    await yieldToMain(40);
    hideImportProgressModal();
    showToast(`IMPORTED ${totalParsedCount} JOINT ROWS · ${lastSectionCount} SECTIONS${sheetLabel ? ` (${sheetLabel})` : ''}`);
}

function handleExcelUpload(event) {
    const file = event.target.files[0];
    if (!file) return;
    const isEjdFile = /\.ejd$/i.test(file.name || '');
    const isCsvFile = /\.csv$/i.test(file.name || '');
    if (!isCsvFile && !isEjdFile && typeof XLSX === 'undefined') return;

    const importedDwgName = extractBaseNameFromFilename(file.name);
    const jobId = ++appState.importJobId;
    showImportProgressModal(
        isEjdFile ? 'Membuka File .ejd' : 'Membaca File Import',
        `Membuka ${file.name}...`,
        isEjdFile ? 'Mengurai proyek...' : 'Page 0 / ?',
        8
    );

    const reader = new FileReader();
    reader.onload = async function (e) {
        try {
            updateImportProgressModal('Membaca data file...', 'Menyiapkan parser...', 14);
            await yieldToMain(10);
            if (jobId !== appState.importJobId) return;

            if (isEjdFile) {
                const bytes = new Uint8Array(e.target.result);
                await importEjdFileBytes(bytes, file.name, importedDwgName);
                hideImportProgressModal();
            } else if (isCsvFile && typeof e.target.result === 'string') {
                const matrix = await parseCsvToMatrixChunked(e.target.result, jobId, (pct) => {
                    if (jobId !== appState.importJobId) return;
                    updateImportProgressModal('Membaca struktur CSV...', 'Membaca baris...', 10 + Math.round(pct * 28));
                });
                if (!matrix || jobId !== appState.importJobId) return;
                if (matrix.length === 0) {
                    hideImportProgressModal();
                    showToast('FILE CSV KOSONG');
                    return;
                }
                if (importedDwgName) setDwgName(importedDwgName, false);
                await parseAndStreamMatrixIncrementally(matrix, jobId, file.name);
            } else if (typeof XLSX !== 'undefined') {
                updateImportProgressModal('Membuka workbook Excel...', 'Mendeteksi sheet JOINT / PPCS...', 20);
                await yieldToMain(0);
                if (jobId !== appState.importJobId) return;

                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, {
                    type: 'array',
                    cellStyles: false,
                    cellHTML: false,
                    cellFormula: false,
                    sheetStubs: false
                });
                const { sheetName, isAutoDetected } = selectWorkbookTargetSheet(workbook);
                if (!sheetName) {
                    hideImportProgressModal();
                    showToast('FILE EXCEL TIDAK MEMILIKI SHEET');
                    return;
                }
                const detectedSheetLabel = isAutoDetected ? `Sheet: ${sheetName}` : sheetName;
                updateImportProgressModal(`Sheet terdeteksi: ${sheetName}`, 'Memulai parser bertahap...', 32);
                await yieldToMain(0);
                if (jobId !== appState.importJobId) return;

                if (importedDwgName) setDwgName(importedDwgName, false);
                const worksheet = workbook.Sheets[sheetName];
                await readAndStreamWorksheetIncrementally(worksheet, detectedSheetLabel, jobId);
            }
        } catch (err) {
            console.error(err);
            hideImportProgressModal();
            showToast(isEjdFile ? 'GAGAL MEMBACA FILE .EJD' : 'GAGAL MEMBACA FILE EXCEL / CSV');
        } finally {
            event.target.value = '';
        }
    };

    if (isCsvFile && typeof reader.readAsText === 'function') {
        reader.readAsText(file);
    } else {
        reader.readAsArrayBuffer(file);
    }
}

async function handleTablePaste(event) {
    const activeEl = document.activeElement;
    if (activeEl && (activeEl.id === 'canvasFindInput' || activeEl.id === 'exportFilenameInput' || activeEl.id === 'dwgNameInput')) {
        return;
    }

    const rawText = event.clipboardData?.getData('text/plain') || '';
    if (!rawText || !rawText.includes('\t')) {
        return;
    }

    const matrix = parseTsvToMatrix(rawText);
    if (matrix.length === 0) return;

    const result = await parseSpreadsheetMatrixToRows(matrix, { isClipboardPaste: true });
    if (result.headerMissing || result.rows.length === 0) {
        if (matrix.length >= 2 && matrix.some((r) => r.length >= 4)) {
            event.preventDefault();
            showToast('FORMAT PASTE EXCEL TIDAK DIKENALI (PASTIKAN ADA FROM & TO)');
        }
        return;
    }

    event.preventDefault();
    const parsedRows = result.rows;
    const isEffectivelyEmpty = appState.rows.length === 0 || appState.rows.every((r) =>
        !String(r.from || '').trim() &&
        !String(r.to || '').trim() &&
        !String(r.termF || '').trim() &&
        !String(r.termR || '').trim()
    );

    if (isEffectivelyEmpty && parsedRows.length > 100) {
        const jobId = ++appState.importJobId;
        showImportProgressModal('Memproses Paste Excel', 'Mengelompokkan section...', 'Menyiapkan...', 15);
        await streamImportedRowsProgressively(parsedRows, jobId, `Paste ${result.formatLabel}`);
        return;
    }

    if (isEffectivelyEmpty) {
        appState.rows = parsedRows;
        appState.selectedRowId = null;
        appState.selectedSectionCode = null;
        collapseAllTableGroups(false);
        refreshUI();
        fitView();
        saveWorkspaceToStorage();
    } else {
        appState.rows.push(...parsedRows);
        refreshUI();
        saveWorkspaceToStorage();
        const firstPasted = parsedRows[0];
        if (firstPasted) {
            const firstTr = document.querySelector(`#cctTableBody tr[data-row-id="${firstPasted.id}"]`);
            const groupCode = firstTr?.dataset.groupCode || null;
            selectRowFromTable(firstPasted.id, groupCode);
            firstTr?.scrollIntoView({ behavior: 'smooth', block: 'center' });
        }
    }

    showToast(`PASTED ${parsedRows.length} BARIS (${result.formatLabel || 'EXCEL'})`);
}

// ==========================================
// TABLE RENDERING & KEYBOARD NAVIGATION
// ==========================================
function updateClearMarksUI() {
    const count = (appState.rows || []).filter((r) => Boolean(r?.completed)).length;
    const btn = document.getElementById('btnClearMarks');
    const label = document.getElementById('clearMarksLabel');
    if (btn) {
        btn.classList.toggle('has-marks', count > 0);
        btn.setAttribute('aria-label', count > 0 ? `Hapus ${count} tanda checklist complete` : 'Hapus semua tanda checklist complete');
    }
    if (label) {
        label.textContent = count > 0 ? `Clear Marks (${count})` : 'Clear Marks';
    }
}

function updateTitleBlockAndWatermark() {
    const { jointsList } = parseTableModel();
    const emptyCanvasHint = document.getElementById('emptyCanvasHint');
    if (emptyCanvasHint) {
        emptyCanvasHint.classList.toggle('hidden', jointsList.length > 0);
    }
    updateClearMarksUI();
}

function refreshUI() {
    renderTableRows();
    updateTitleBlockAndWatermark();
    renderDiagram();
    syncTableSearchHighlights();
    syncTableSelectionHighlights();
}

function autoResizeTextarea(el) {
    el.style.height = 'auto';
    el.style.height = Math.max(28, el.scrollHeight) + 'px';
}

function naturalJointCompare(a, b) {
    if (a === b) return 0;
    if (a === 'UNASSIGNED') return 1;
    if (b === 'UNASSIGNED') return -1;
    const firstA = String(a || '').split(',')[0].trim();
    const firstB = String(b || '').split(',')[0].trim();
    const ma = firstA.match(/^J(\d+)([A-Z]*)$/i);
    const mb = firstB.match(/^J(\d+)([A-Z]*)$/i);
    if (ma && mb) {
        const na = parseInt(ma[1], 10);
        const nb = parseInt(mb[1], 10);
        if (na !== nb) return na - nb;
        const cmp = ma[2].localeCompare(mb[2]);
        if (cmp !== 0) return cmp;
    }
    return String(a).localeCompare(String(b), undefined, { numeric: true });
}

function getGroupedTableRows(jointsList, jointCodes, clusters = [], rowsInput = appState.rows) {
    const sourceRows = Array.isArray(rowsInput) ? rowsInput : appState.rows;
    const jointsLookup = new Map(jointsList.map((j) => [j.code, j]));
    const jointToSection = new Map();
    const sectionInfo = new Map();

    clusters.forEach((comp) => {
        const secCode = comp.sectionLabel || comp.map((j) => j.code).join(',');
        const uniqueTerms = [...new Set(comp.map((j) => j.terminal).filter(Boolean))];
        sectionInfo.set(secCode, {
            primaryCode: comp[0]?.code || secCode,
            terminal: uniqueTerms.join(' / ') || '-'
        });
        comp.forEach((j) => jointToSection.set(j.code, secCode));
    });

    const resolveSection = (jCode) => jointToSection.get(jCode) || jCode;
    const defaultCode = clusters[0]?.sectionLabel || jointsList[0]?.code || 'UNASSIGNED';
    const groupsMap = new Map();
    let currentExplicitContext = null;

    sourceRows.forEach((row) => {
        const f = (row.from || '').trim().toUpperCase();
        const t = (row.to || '').trim().toUpperCase();
        const fTokens = splitEndpointTokens(f);
        const tTokens = splitEndpointTokens(t);
        const jDwgTokens = splitEndpointTokens(row.jDwg || '').filter((tok) => jointCodes.has(tok) || isJointCode(tok));

        let groupCode = null;
        if (f && t && f === t) {
            groupCode = resolveSection(f);
            currentExplicitContext = groupCode;
        } else {
            const fJoints = fTokens.filter((tok) => jointCodes.has(tok) || isJointCode(tok));
            const tJoints = tTokens.filter((tok) => jointCodes.has(tok) || isJointCode(tok));
            if (fJoints.length > 0 && fJoints.length === fTokens.length) {
                groupCode = resolveSection(fJoints[0]);
            } else if (tJoints.length > 0 && tJoints.length === tTokens.length) {
                groupCode = resolveSection(tJoints[0]);
            } else if (jDwgTokens.length > 0) {
                groupCode = resolveSection(jDwgTokens[0]);
            } else {
                groupCode = currentExplicitContext || defaultCode || 'UNASSIGNED';
            }
        }

        if (!groupsMap.has(groupCode)) {
            groupsMap.set(groupCode, []);
        }
        groupsMap.get(groupCode).push(row);
    });

    const sortedCodes = Array.from(groupsMap.keys()).sort(naturalJointCompare);
    return sortedCodes.map((code) => {
        const info = sectionInfo.get(code);
        return {
            code,
            primaryCode: info?.primaryCode || splitEndpointTokens(code)[0] || code,
            terminal: info?.terminal || jointsLookup.get(code)?.terminal || '-',
            rows: groupsMap.get(code)
        };
    });
}

function createGroupHeaderRowEl(group, isCollapsed, animateIn = false) {
    const headerTr = document.createElement('tr');
    headerTr.className = animateIn ? 'group-header-row is-streaming-in' : 'group-header-row';
    headerTr.dataset.groupCode = group.code;
    const doneInGroup = group.rows.filter((r) => Boolean(r?.completed)).length;
    const countLabel = doneInGroup > 0
        ? `${group.rows.length} CCT · ✓ ${doneInGroup}`
        : `${group.rows.length} CCT`;
    headerTr.innerHTML = `
        <td colspan="8">
            <div class="group-header-inner">
                <div class="group-header-left">
                    <button type="button" class="btn-group-toggle" data-group-toggle="${escapeHtml(group.code)}" title="Expand / Collapse Section">
                        <span>${isCollapsed ? '▸' : '▾'}</span>
                        <span class="group-badge">${escapeHtml(group.code)}</span>
                    </button>
                    <span class="group-term-label font-mono-tech">${escapeHtml(group.terminal)}</span>
                    <span class="group-count-pill">${countLabel}</span>
                </div>
                <div class="group-header-actions">
                    <button type="button" class="btn-group-mini btn-group-switch" data-group-switch="${escapeHtml(group.code)}" title="Switch FROM ↔ TO semua CCT di Section ${escapeHtml(group.code)}">⇄ SWITCH</button>
                    ${group.code !== 'UNASSIGNED' ? `<button type="button" class="btn-group-mini" data-group-locate="${escapeHtml(group.primaryCode)}" title="Fokus ke ${escapeHtml(group.code)} di Canvas">LOCATE</button>` : ''}
                    <button type="button" class="btn-group-mini" data-group-add="${escapeHtml(group.code)}" title="Tambah CCT ke Section ${escapeHtml(group.code)}">+ CCT</button>
                </div>
            </div>
        </td>
    `;
    return headerTr;
}

function createDataRowEl(row, idxInGroup, group, jointCodes, isLastRow, animateIn = false) {
    const kind = getRowKind(row, jointCodes);
    const tr = document.createElement('tr');
    tr.dataset.rowId = row.id;
    tr.dataset.groupCode = group.code;
    tr.dataset.lastRow = String(isLastRow);
    if (kind === 'center') tr.classList.add('row-center');
    if (kind === 'midstrip') tr.classList.add('row-midstrip');
    if (kind === 'loop') tr.classList.add('row-loop');
    if (row.completed) tr.classList.add('is-cct-completed');
    if (animateIn) tr.classList.add('is-streaming-in');

    const rowNumInner = row.completed
        ? '<span class="cct-done-check" title="Complete">✓</span>'
        : String(idxInGroup + 1);

    tr.innerHTML = `
        <td class="td-row-num" data-row-index="${idxInGroup + 1}" title="Klik untuk highlight baris di canvas (Klik kanan di canvas untuk tandai complete)">${rowNumInner}</td>
        <td>
            <div class="terminal-cell-inner">
                <textarea
                    rows="1"
                    placeholder="${idxInGroup === 0 ? 'Term / Wire (From)' : 'Term-F'}"
                    class="terminal-input term-f-input"
                >${escapeHtml(row.termF !== undefined ? row.termF : (row.terminal || ''))}</textarea>
                <span class="row-tag row-tag-joint ${kind === 'center' ? '' : 'hidden'}">JOINT</span>
                <span class="row-tag row-tag-mid ${kind === 'midstrip' ? '' : 'hidden'}">MID</span>
                <span class="row-tag row-tag-loop ${kind === 'loop' ? '' : 'hidden'}">LOOP</span>
            </div>
        </td>
        <td>
            <input type="text"
                value="${escapeHtml(row.from)}"
                placeholder="${idxInGroup === 0 ? escapeHtml(group.code === 'UNASSIGNED' ? 'J1' : group.code) : '1'}"
                class="from-input">
        </td>
        <td class="td-center td-action-cell">
            <button type="button" class="btn-row-icon btn-switch" title="Tukar From & To">
                ${ICON_SWITCH_SVG}
            </button>
        </td>
        <td>
            <input type="text"
                value="${escapeHtml(row.to)}"
                placeholder="${escapeHtml(group.code === 'UNASSIGNED' ? 'J1' : group.code)}"
                class="to-input">
        </td>
        <td>
            <textarea
                rows="1"
                placeholder="Term / Spec (To)"
                class="term-r-input"
            >${escapeHtml(row.termR || '')}</textarea>
        </td>
        <td>
            <div class="color-cell-inner">
                <span class="color-swatch" style="background:${getWireSwatchCss(row.wireColor)}"></span>
                <input type="text"
                    list="wireColorOptions"
                    value="${escapeHtml(row.wireColor || '')}"
                    placeholder="${kind === 'center' ? '-' : 'B / W'}"
                    class="color-input">
            </div>
        </td>
        <td class="td-center td-action-cell">
            <button type="button" class="btn-row-icon btn-delete" title="Hapus">
                ${ICON_DELETE_SVG}
            </button>
        </td>
    `;
    return tr;
}

function renderTableRows() {
    const tbody = document.getElementById('cctTableBody');
    if (!tbody) return;
    tbody.innerHTML = '';

    const { jointsList, jointCodes, clusters } = parseTableModel();
    const groups = getGroupedTableRows(jointsList, jointCodes, clusters);
    const lastRowId = appState.rows[appState.rows.length - 1]?.id;
    const textareasToResize = [];
    const frag = document.createDocumentFragment();

    groups.forEach((group) => {
        const isCollapsed = appState.collapsedGroups.has(group.code);
        frag.appendChild(createGroupHeaderRowEl(group, isCollapsed, false));
        if (isCollapsed) return;

        group.rows.forEach((row, idxInGroup) => {
            const tr = createDataRowEl(row, idxInGroup, group, jointCodes, row.id === lastRowId, false);
            frag.appendChild(tr);
            const taF = tr.querySelector('.term-f-input');
            const taR = tr.querySelector('.term-r-input');
            if (taF) textareasToResize.push(taF);
            if (taR) textareasToResize.push(taR);
        });
    });

    tbody.appendChild(frag);
    textareasToResize.forEach(autoResizeTextarea);
}

function expandAllTableGroups(shouldSave = true) {
    if (appState.collapsedGroups.size === 0) return;
    appState.collapsedGroups.clear();
    renderTableRows();
    syncTableSearchHighlights();
    syncTableSelectionHighlights(false);
    if (shouldSave) saveWorkspaceToStorage();
    showToast('SEMUA SECTION DIBUKA');
}

function collapseAllTableGroups(shouldSave = true) {
    const { jointsList, jointCodes, clusters } = parseTableModel();
    const groups = getGroupedTableRows(jointsList, jointCodes, clusters);
    groups.forEach((g) => appState.collapsedGroups.add(g.code));
    renderTableRows();
    syncTableSearchHighlights();
    syncTableSelectionHighlights(false);
    if (shouldSave) saveWorkspaceToStorage();
}

// ==========================================
// CANVAS SCHEMATIC ENGINE
// ==========================================
function syncZoomUI() {
    const pct = Math.round(appState.zoom * 100);
    const label = document.getElementById('zoomLevelLabel');
    if (label) label.textContent = pct + '%';
    const slider = document.getElementById('zoomSlider');
    if (slider) slider.value = String(Math.min(250, Math.max(10, pct)));
}

function resizeCanvas() {
    const rect = canvasWrapper.getBoundingClientRect();
    const cssW = Math.max(1, Math.round(rect.width));
    const cssH = Math.max(1, Math.round(rect.height));
    const dpr = Math.max(window.devicePixelRatio || 1, 2);

    canvas.width = Math.round(cssW * dpr);
    canvas.height = Math.round(cssH * dpr);
    appState.canvasDpr = dpr;
    renderDiagram();
}

function changeZoom(delta) {
    appState.zoom = Math.min(2.5, Math.max(0.1, +(appState.zoom + delta).toFixed(2)));
    syncZoomUI();
    renderDiagram();
}

function setZoomPercent(pct) {
    const clampedPct = Math.min(250, Math.max(10, Number(pct) || 100));
    appState.zoom = +(clampedPct / 100).toFixed(2);
    syncZoomUI();
    renderDiagram();
}

function resetView() {
    appState.zoom = 1.0;
    appState.panX = 0;
    appState.panY = 0;
    syncZoomUI();
    renderDiagram();
}

function fitView() {
    const { jointsList, clusters } = parseTableModel();
    if (jointsList.length === 0) {
        resetView();
        return;
    }

    const { positioned } = buildClusterGridLayout(clusters);
    if (positioned.length === 0) {
        resetView();
        return;
    }

    let minX = Infinity;
    let maxX = -Infinity;
    let minY = Infinity;
    let maxY = -Infinity;
    positioned.forEach((p) => {
        if (p.boxX < minX) minX = p.boxX;
        if (p.boxX + p.boxW > maxX) maxX = p.boxX + p.boxW;
        if (p.boxY < minY) minY = p.boxY;
        if (p.boxY + p.boxH > maxY) maxY = p.boxY + p.boxH;
    });

    const contentW = Math.max(1, maxX - minX);
    const contentH = Math.max(1, maxY - minY);
    const rect = canvasWrapper.getBoundingClientRect();
    const viewW = Math.max(200, rect.width - 70);
    const viewH = Math.max(200, rect.height - 90);

    const fitScale = Math.min(1.0, Math.max(0.12, Math.min(viewW / contentW, viewH / contentH)));
    appState.zoom = +fitScale.toFixed(2);
    appState.panX = 0;
    appState.panY = 0;

    syncZoomUI();
    renderDiagram();
}

function measureTextWidthPx(textOrLines, font) {
    const lines = Array.isArray(textOrLines)
        ? textOrLines
        : String(textOrLines || '').split('\n');
    const nonEmpty = lines.map((l) => String(l || '').trim()).filter(Boolean);
    if (nonEmpty.length === 0) return 0;

    if (!ctx || typeof ctx.measureText !== 'function') {
        return Math.ceil(Math.max(...nonEmpty.map((l) => l.length * 7.5)) * 1.06 + 6);
    }

    ctx.save();
    ctx.font = font;
    let maxW = 0;
    nonEmpty.forEach((line) => {
        const w = ctx.measureText(line).width;
        if (w > maxW) maxW = w;
    });
    ctx.restore();
    return Math.ceil(maxW * 1.06 + 6);
}

function getJointBoxWidth(joint) {
    const termW = measureTextWidthPx(joint?.terminal || 'B1', '700 11px "Inter", -apple-system, BlinkMacSystemFont, sans-serif');
    return Math.max(56, termW + 16);
}

function getBranchItemMetrics(row, sideField) {
    const raw = (row[sideField] || '').trim();
    const lines = raw ? raw.split('\n').filter((l) => l.trim()) : [];
    const lineCount = Math.max(1, lines.length);
    const measureFont = row?.isCrossSection
        ? '700 12px "Inter", -apple-system, BlinkMacSystemFont, sans-serif'
        : '600 12px "Inter", -apple-system, BlinkMacSystemFont, sans-serif';
    const textW = measureTextWidthPx(lines, measureFont);
    // Include clearance for point circle above wire (branchY - 27) and multi-line text height
    const halfH = Math.max(36, Math.ceil((lineCount * 15) / 2) + 20);
    return { row, lines, textW, halfH };
}

function getSelfLoopItemMetrics(row) {
    const raw = (row.loopSpec || '').trim();
    const lines = raw ? raw.split('\n').filter((l) => l.trim()) : ['LOOP'];
    const branchFont = '500 12px "Inter", -apple-system, BlinkMacSystemFont, sans-serif';
    const tagFont = '700 9px "Inter", -apple-system, BlinkMacSystemFont, sans-serif';
    const textW = Math.max(
        measureTextWidthPx('[LOOP]', tagFont),
        measureTextWidthPx(lines, branchFont)
    );
    const totalLines = lines.length + 1; // include [LOOP] tag above spec
    const halfH = Math.max(30, Math.ceil((totalLines * 15) / 2) + 14);
    return { row, lines, textW, halfH, isSelfLoop: true };
}

function buildSelfLoopPoints(edgeX, jY, loopY, side = 'right') {
    const dir = side === 'left' ? -1 : 1;
    const kneeX = edgeX + dir * 46;
    const tipX = edgeX + dir * 106;
    const loopR = 11;
    const pts = [
        [edgeX, jY - 3],
        [kneeX, loopY - loopR],
        [tipX, loopY - loopR]
    ];
    // Smooth 180-degree U-turn arc around (tipX, loopY)
    const steps = 6;
    for (let i = 1; i < steps; i++) {
        const t = i / steps;
        const angle = side === 'left'
            ? (-Math.PI / 2 - t * Math.PI)
            : (-Math.PI / 2 + t * Math.PI);
        pts.push([
            +(tipX + Math.cos(angle) * loopR).toFixed(2),
            +(loopY + Math.sin(angle) * loopR).toFixed(2)
        ]);
    }
    pts.push(
        [tipX, loopY + loopR],
        [kneeX, loopY + loopR],
        [edgeX, jY + 3]
    );
    return { pts, dir, kneeX, tipX, loopR };
}

function computeSideBranchOffsets(items, side, centerY, mode) {
    // mode: 'normal' | 'reserveCenter' | 'belowCenter' | 'bridgeTop' | 'bridgeBottom'
    if (items.length === 0) {
        return { ys: [], topExtent: 0, bottomExtent: 0 };
    }

    const gap = 14;
    const ys = new Array(items.length);

    if (mode === 'belowCenter') {
        let curY = centerY + 52 + items[0].halfH;
        for (let i = 0; i < items.length; i++) {
            if (i > 0) curY += items[i - 1].halfH + items[i].halfH + gap;
            ys[i] = curY;
        }
    } else if (mode === 'bridgeTop') {
        // Reserve top lane above centerY for upward/top bridge; stack CCTs cleanly downward below centerY
        let curY = centerY + 22 + items[0].halfH;
        for (let i = 0; i < items.length; i++) {
            if (i > 0) curY += items[i - 1].halfH + items[i].halfH + gap;
            ys[i] = curY;
        }
    } else if (mode === 'bridgeBottom') {
        // Reserve bottom lane below centerY for downward/bottom bridge; stack CCTs cleanly upward above centerY
        ys[items.length - 1] = centerY - 22 - items[items.length - 1].halfH;
        for (let i = items.length - 2; i >= 0; i--) {
            ys[i] = ys[i + 1] - items[i + 1].halfH - items[i].halfH - gap;
        }
    } else if (items.length === 1) {
        if (mode === 'reserveCenter') {
            if (side === 'left') {
                ys[0] = centerY - Math.max(88, items[0].halfH + 48);
            } else {
                ys[0] = centerY + Math.max(98, items[0].halfH + 54);
            }
        } else {
            // Single branch on this side: prioritize a clean straight horizontal wire
            ys[0] = centerY;
        }
    } else if (mode === 'reserveCenter') {
        const bridgeBandHalf = 48;
        const topCount = Math.ceil(items.length / 2);

        // Top group stacked upward from centerY - bridgeBandHalf
        ys[topCount - 1] = centerY - bridgeBandHalf - items[topCount - 1].halfH;
        for (let i = topCount - 2; i >= 0; i--) {
            ys[i] = ys[i + 1] - items[i + 1].halfH - items[i].halfH - gap;
        }

        // Bottom group stacked downward from centerY + bridgeBandHalf
        ys[topCount] = centerY + bridgeBandHalf + items[topCount].halfH;
        for (let i = topCount + 1; i < items.length; i++) {
            ys[i] = ys[i - 1] + items[i - 1].halfH + items[i].halfH + gap;
        }
    } else {
        const relY = [0];
        for (let i = 1; i < items.length; i++) {
            relY.push(relY[i - 1] + items[i - 1].halfH + items[i].halfH + gap);
        }
        const topEdge = relY[0] - items[0].halfH;
        const botEdge = relY[items.length - 1] + items[items.length - 1].halfH;
        const midShift = (topEdge + botEdge) / 2;
        for (let i = 0; i < items.length; i++) {
            ys[i] = centerY + (relY[i] - midShift);
        }
    }

    let topExtent = 0;
    let bottomExtent = 0;
    for (let i = 0; i < items.length; i++) {
        topExtent = Math.max(topExtent, centerY - (ys[i] - items[i].halfH));
        bottomExtent = Math.max(bottomExtent, (ys[i] + items[i].halfH) - centerY);
    }

    return { ys, topExtent, bottomExtent };
}

function computeMidStripOffsets(midStrips, centerY) {
    if (!midStrips || midStrips.length === 0) {
        return { ys: [], halfHeights: [], topExtent: 0, bottomExtent: 0 };
    }
    const ys = [];
    const halfHeights = midStrips.map((mRow) => {
        const { leftDisplayLines, rightDisplayLines } = parseMidStripLengths(mRow);
        const lH = Math.ceil(((leftDisplayLines.length + 1) * 14) / 2) + 14;
        const rH = Math.ceil((rightDisplayLines.length * 14) / 2) + 14;
        return Math.max(36, lH, rH);
    });

    ys.push(centerY);
    for (let i = 1; i < midStrips.length; i++) {
        const prevY = ys[i - 1];
        const minStep = halfHeights[i - 1] + halfHeights[i] + 18;
        ys.push(prevY - Math.max(76, minStep));
    }

    const topExtent = centerY - (ys[ys.length - 1] - halfHeights[ys.length - 1]);
    const bottomExtent = halfHeights[0];
    return { ys, halfHeights, topExtent, bottomExtent };
}

/**
 * Compute clean horizontal & vertical metrics for a single Joint Node
 * using real measured text widths and exact dynamic line heights so text NEVER overlaps.
 */
function measureJointLayout(joint, hasLeftBridge = false, hasRightBridge = false, bridgeAlign = 'top') {
    const branchFont = '500 12px "Inter", -apple-system, BlinkMacSystemFont, sans-serif';
    const tagFont = '700 9px "Inter", -apple-system, BlinkMacSystemFont, sans-serif';
    const midCount = joint.midStrips.length;
    const specLines = joint.spec ? joint.spec.split('\n').filter((l) => l.trim()).length : 0;
    const jointBoxW = getJointBoxWidth(joint);
    const halfBoxW = jointBoxW / 2;

    const inItems = joint.incoming.map((r) => getBranchItemMetrics(r, 'termF'));
    const outItems = joint.outgoing.map((r) => getBranchItemMetrics(r, 'termR'));
    const loopItems = (joint.selfLoops || []).map((r) => getSelfLoopItemMetrics(r));

    // Place self-loops on the majority side of terminal point branches in this joint section
    // (e.g. if 5 of 6 CCTs have point ends on LEFT/FROM and joint on RIGHT/TO, loop goes on LEFT)
    let loopSide = 'right';
    if (loopItems.length > 0) {
        const leftPointCount = joint.incoming.filter((r) => !r.isCrossSection).length;
        const rightPointCount = joint.outgoing.filter((r) => !r.isCrossSection).length;
        if (leftPointCount > rightPointCount) {
            loopSide = 'left';
        } else if (rightPointCount > leftPointCount) {
            loopSide = 'right';
        } else if (inItems.length > outItems.length) {
            loopSide = 'left';
        } else if (outItems.length > inItems.length) {
            loopSide = 'right';
        } else {
            loopSide = (!hasLeftBridge && hasRightBridge) ? 'left' : 'right';
        }
    }

    const leftAllItems = loopSide === 'left' ? [...inItems, ...loopItems] : inItems;
    const rightAllItems = loopSide === 'right' ? [...outItems, ...loopItems] : outItems;

    let leftMode = 'normal';
    let rightMode = 'normal';
    if (midCount > 1) {
        leftMode = 'belowCenter';
        rightMode = 'belowCenter';
    } else if (midCount === 1) {
        leftMode = 'reserveCenter';
        rightMode = 'reserveCenter';
    } else if (bridgeAlign === 'top') {
        leftMode = hasLeftBridge ? 'bridgeBottom' : 'normal';
        rightMode = hasRightBridge ? 'bridgeTop' : 'normal';
    } else if (bridgeAlign === 'bottom') {
        leftMode = hasLeftBridge ? 'bridgeTop' : 'normal';
        rightMode = hasRightBridge ? 'bridgeBottom' : 'normal';
    } else {
        leftMode = hasLeftBridge ? 'reserveCenter' : 'normal';
        rightMode = hasRightBridge ? 'reserveCenter' : 'normal';
    }

    const inLayout = computeSideBranchOffsets(leftAllItems, 'left', 0, leftMode);
    const outLayout = computeSideBranchOffsets(rightAllItems, 'right', 0, rightMode);
    const midLayout = computeMidStripOffsets(joint.midStrips, 0);

    const inRelYs = inLayout.ys.slice(0, inItems.length);
    const outRelYs = outLayout.ys.slice(0, outItems.length);
    const loopRelYs = loopSide === 'left'
        ? inLayout.ys.slice(inItems.length)
        : outLayout.ys.slice(outItems.length);

    const specBottom = 16 + specLines * 13 + 18;
    const nodeTop = 58;

    const topExtent = Math.max(76, nodeTop, inLayout.topExtent, outLayout.topExtent, midLayout.topExtent);
    const bottomExtent = Math.max(76, specBottom, inLayout.bottomExtent, outLayout.bottomExtent, midLayout.bottomExtent);

    // Measure horizontal text spans so borders NEVER overlap text
    const branchArmLen = 160;
    const loopArmLen = 122;
    const textGap = 18;
    let maxInExtent = leftAllItems.length > 0 ? (halfBoxW + branchArmLen + textGap) : (halfBoxW + 62);
    inItems.forEach((it) => {
        const span = halfBoxW + branchArmLen + textGap + it.textW;
        if (span > maxInExtent) maxInExtent = span;
    });
    if (loopSide === 'left') {
        loopItems.forEach((it) => {
            const span = halfBoxW + loopArmLen + textGap + it.textW;
            if (span > maxInExtent) maxInExtent = span;
        });
    }

    let maxOutExtent = rightAllItems.length > 0 ? (halfBoxW + branchArmLen + textGap) : (halfBoxW + 62);
    outItems.forEach((it) => {
        const span = halfBoxW + branchArmLen + textGap + it.textW;
        if (span > maxOutExtent) maxOutExtent = span;
    });
    if (loopSide === 'right') {
        loopItems.forEach((it) => {
            const span = halfBoxW + loopArmLen + textGap + it.textW;
            if (span > maxOutExtent) maxOutExtent = span;
        });
    }

    let maxMidLeftExtent = 0;
    let maxMidRightExtent = 0;
    joint.midStrips.forEach((mRow) => {
        const spans = getMidStripVisualSpans(mRow);
        const { leftDisplayLines, rightDisplayLines } = parseMidStripLengths(mRow);
        const leftW = Math.max(
            measureTextWidthPx('[MID-STRIP]', tagFont),
            measureTextWidthPx(leftDisplayLines, branchFont)
        );
        const rightW = measureTextWidthPx(rightDisplayLines, branchFont);
        const lTot = spans.leftSpan + 18 + leftW;
        const rTot = spans.rightSpan + (rightW > 0 ? 18 + rightW : 16);
        if (lTot > maxMidLeftExtent) maxMidLeftExtent = lTot;
        if (rTot > maxMidRightExtent) maxMidRightExtent = rTot;
    });

    const specW = joint.spec ? measureTextWidthPx(joint.spec, '500 9.5px "Inter", -apple-system, BlinkMacSystemFont, sans-serif') / 2 + 12 : 0;
    const borderPadX = 48;
    const reqLeft = Math.max(maxInExtent, maxMidLeftExtent, halfBoxW + 74, specW) + borderPadX;
    const reqRight = Math.max(maxOutExtent, maxMidRightExtent, halfBoxW + 74, specW) + borderPadX;

    return {
        jointBoxW,
        topExtent,
        bottomExtent,
        reqLeft,
        reqRight,
        inItems,
        outItems,
        loopItems,
        loopSide,
        leftMode,
        rightMode,
        inRelYs,
        outRelYs,
        loopRelYs,
        midRelYs: midLayout.ys
    };
}

/**
 * Parses mid-strip split lengths from Terminal/Spec text.
 * Supported formats in spec:
 * - "J=300/700" or "300/700" or "300:700" (From side / To side)
 * - "TO=700" or "<toCode>=700" (derives From side from total CCT length)
 * - "FROM=300" or "<fromCode>=300" (derives To side from total CCT length)
 */
function parseMidStripLengths(row) {
    const rawFromLines = (row.termF || '').split('\n');
    const rawToLines = (row.termR || '').split('\n');
    const allLines = [...rawFromLines, ...rawToLines];
    const fromCode = (row.from || '').trim().toUpperCase();
    const toCode = (row.to || '').trim().toUpperCase();

    let totalLen = null;
    let leftLen = null;
    let rightLen = null;
    const leftDisplayLines = [];
    const rightDisplayLines = [];

    // First detect total CCT length (e.g. "101 1000" or "L=1000")
    allLines.forEach((line) => {
        const trimmed = line.trim();
        if (!trimmed) return;
        const lMatch = trimmed.match(/^L\s*=\s*(\d+(?:\.\d+)?)$/i);
        if (lMatch) {
            totalLen = parseFloat(lMatch[1]);
        } else {
            const cctMatch = trimmed.match(/^\S+\s+(\d+(?:\.\d+)?)$/);
            if (cctMatch && totalLen === null) {
                totalLen = parseFloat(cctMatch[1]);
            }
        }
    });

    function consumeSplitLine(trimmed) {
        const pairMatch = trimmed.match(/^(?:(?:J|MID|STRIP)\s*[=:]\s*)?(\d+(?:\.\d+)?)\s*[/:-]\s*(\d+(?:\.\d+)?)$/i);
        if (pairMatch) {
            leftLen = parseFloat(pairMatch[1]);
            rightLen = parseFloat(pairMatch[2]);
            if (totalLen === null) totalLen = leftLen + rightLen;
            return true;
        }

        const sideMatch = trimmed.match(/^([A-Z0-9_-]+)\s*[=:]\s*(\d+(?:\.\d+)?)$/i);
        if (sideMatch) {
            const key = sideMatch[1].toUpperCase();
            const val = parseFloat(sideMatch[2]);
            if (key === 'FROM' || (fromCode && key === fromCode)) {
                leftLen = val;
                if (totalLen !== null && totalLen > val) rightLen = +(totalLen - val).toFixed(2);
                return true;
            }
            if (key === 'TO' || (toCode && key === toCode)) {
                rightLen = val;
                if (totalLen !== null && totalLen > val) leftLen = +(totalLen - val).toFixed(2);
                return true;
            }
        }
        return false;
    }

    rawFromLines.forEach((line) => {
        const trimmed = line.trim();
        if (!trimmed) return;
        if (!consumeSplitLine(trimmed)) leftDisplayLines.push(trimmed);
    });

    rawToLines.forEach((line) => {
        const trimmed = line.trim();
        if (!trimmed) return;
        if (!consumeSplitLine(trimmed)) rightDisplayLines.push(trimmed);
    });

    return { leftLen, rightLen, totalLen, leftDisplayLines, rightDisplayLines };
}

function getMidStripVisualSpans(row) {
    const { leftLen, rightLen } = parseMidStripLengths(row);
    if (leftLen !== null && rightLen !== null && (leftLen + rightLen) > 0) {
        const totalVisualW = 460;
        const rawRatio = leftLen / (leftLen + rightLen);
        const ratio = Math.min(0.76, Math.max(0.24, rawRatio));
        return {
            leftSpan: Math.round(totalVisualW * ratio),
            rightSpan: Math.round(totalVisualW * (1 - ratio)),
            leftLen,
            rightLen
        };
    }
    return { leftSpan: 188, rightSpan: 188, leftLen, rightLen };
}

/**
 * Compute non-overlapping cluster-local bridge routes (relative to startX = 0, centerY = 0)
 * shared identically by Canvas, PDF/PNG exports, and Excel DrawingML exports.
 * - Adjacent bridges (|colR - colL| === 1): clean top/middle/bottom channel routing with label in open space.
 * - Multi-hop bridges (|colR - colL| > 1): dedicated overhead/underneath highway lanes that NEVER cross intermediate joints.
 */
function computeClusterBridgeRoutes(comp, colMetrics, colOffsets, jointColIdx, bridgeAlign = 'top') {
    const localPos = {};
    const localMetrics = {};
    colMetrics.forEach((cm, cIdx) => {
        const colX = colOffsets[cIdx];
        cm.stack.forEach((j, sIdx) => {
            localPos[j.code] = { x: colX, y: cm.yOffsets[sIdx], colIdx: cIdx, joint: j };
            localMetrics[j.code] = cm.jMetrics[sIdx];
        });
    });

    // Collect unique bridge records (supporting multiple parallel bridges with distinct row IDs)
    const rawBridges = [];
    const seenKeys = new Set();
    comp.forEach((joint) => {
        joint.bridges.forEach((b, bIdx) => {
            const pFrom = localPos[joint.code];
            const pTo = localPos[b.to];
            if (!pFrom || !pTo) return;
            const dedupeKey = b.id ? `${joint.code}->${b.to}#${b.id}` : `${joint.code}->${b.to}#${bIdx}`;
            if (seenKeys.has(dedupeKey)) return;
            seenKeys.add(dedupeKey);

            const colA = pFrom.colIdx;
            const colB = pTo.colIdx;
            const leftCode = colA <= colB ? joint.code : b.to;
            const rightCode = colA <= colB ? b.to : joint.code;
            const colL = Math.min(colA, colB);
            const colR = Math.max(colA, colB);
            const pairId = `${leftCode}|${rightCode}`;
            const bridgeText = extractWireSpecLinesFromRow(b);

            rawBridges.push({
                bridge: b,
                fromCode: joint.code,
                toCode: b.to,
                leftCode,
                rightCode,
                colL,
                colR,
                span: colR - colL,
                pairId,
                bridgeText
            });
        });
    });

    // Group parallel bridges between the same pair of joints
    const pairBuckets = new Map();
    rawBridges.forEach((item) => {
        if (!pairBuckets.has(item.pairId)) pairBuckets.set(item.pairId, []);
        pairBuckets.get(item.pairId).push(item);
    });

    const routes = [];
    let minRouteY = Infinity;
    let maxRouteY = -Infinity;

    const recordYRange = (y) => {
        if (y - 34 < minRouteY) minRouteY = y - 34;
        if (y + 34 > maxRouteY) maxRouteY = y + 34;
    };

    // 1. Adjacent bridges (span === 1) and same-column vertical bridges (span === 0)
    const span1Items = rawBridges.filter((item) => item.span === 1);
    const corridorGroups = new Map();
    span1Items.forEach((item) => {
        const cKey = `${item.colL}|${item.colR}`;
        if (!corridorGroups.has(cKey)) corridorGroups.set(cKey, []);
        corridorGroups.get(cKey).push(item);
    });

    // Separate bridges sharing the same adjacent column corridor (especially when >2 joints merge to/from one side)
    const corridorLayoutMap = new Map();
    corridorGroups.forEach((cItems) => {
        const distinctPairs = new Set(cItems.map((it) => it.pairId)).size;
        cItems.forEach((item) => {
            const pL = localPos[item.leftCode];
            const pR = localPos[item.rightCode];
            const bucket = pairBuckets.get(item.pairId) || [item];
            const pIdx = bucket.indexOf(item);
            const pCount = bucket.length;
            const pOff = pCount > 1 ? (pIdx - (pCount - 1) / 2) * 50 : 0;

            let idealLaneY;
            if (distinctPairs > 1) {
                idealLaneY = (pL.y + pR.y) / 2 + pOff;
            } else if (bridgeAlign === 'top') {
                idealLaneY = Math.min(pL.y, pR.y) + pOff;
            } else if (bridgeAlign === 'bottom') {
                idealLaneY = Math.max(pL.y, pR.y) + pOff;
            } else {
                idealLaneY = (pL.y + pR.y) / 2 + pOff;
            }
            corridorLayoutMap.set(item, {
                idealLaneY,
                laneY: idealLaneY,
                distinctPairs,
                pIdx,
                pCount,
                pOff,
                corridorRank: 0,
                corridorCount: cItems.length
            });
        });

        if (cItems.length > 1) {
            const sortedC = cItems.slice().sort((a, b) => {
                const pLa = localPos[a.leftCode];
                const pRa = localPos[a.rightCode];
                const pLb = localPos[b.leftCode];
                const pRb = localPos[b.rightCode];
                const la = corridorLayoutMap.get(a);
                const lb = corridorLayoutMap.get(b);
                return (la.idealLaneY - lb.idealLaneY) ||
                    (((pLa.y + pRa.y) - (pLb.y + pRb.y))) ||
                    (pLa.y - pLb.y) ||
                    (pRa.y - pRb.y) ||
                    (la.pIdx - lb.pIdx);
            });

            const minLaneGap = 48;
            for (let i = 1; i < sortedC.length; i++) {
                const prevMeta = corridorLayoutMap.get(sortedC[i - 1]);
                const curMeta = corridorLayoutMap.get(sortedC[i]);
                if (curMeta.laneY - prevMeta.laneY < minLaneGap) {
                    curMeta.laneY = prevMeta.laneY + minLaneGap;
                }
            }
            // Re-center adjusted group around average ideal laneY when shifted
            const idealAvg = sortedC.reduce((s, it) => s + corridorLayoutMap.get(it).idealLaneY, 0) / sortedC.length;
            const curAvg = sortedC.reduce((s, it) => s + corridorLayoutMap.get(it).laneY, 0) / sortedC.length;
            const shift = distinctPairs > 1 ? (idealAvg - curAvg) : 0;
            sortedC.forEach((it, rank) => {
                const meta = corridorLayoutMap.get(it);
                meta.laneY += shift;
                meta.corridorRank = rank;
            });
        }
    });

    rawBridges.forEach((item) => {
        if (item.span > 1) return;
        const pL = localPos[item.leftCode];
        const pR = localPos[item.rightCode];
        const mL = localMetrics[item.leftCode];
        const mR = localMetrics[item.rightCode];
        const bucket = pairBuckets.get(item.pairId) || [item];
        const pIdx = bucket.indexOf(item);

        if (item.span === 0) {
            // Vertical bridge between two comma-stacked joints inside the same column
            const xEdge = pL.x + Math.max(mL.jointBoxW, mR.jointBoxW) / 2;
            const bulgeX = xEdge + 46 + pIdx * 28;
            const yTop = Math.min(pL.y, pR.y);
            const yBot = Math.max(pL.y, pR.y);
            const midY = (yTop + yBot) / 2;
            routes.push({
                ...item,
                xL: xEdge,
                xR: xEdge,
                yL: pL.y,
                yR: pR.y,
                laneY: midY,
                points: [[xEdge, pL.y], [bulgeX, pL.y], [bulgeX, pR.y], [xEdge, pR.y]],
                labelX: bulgeX + 8,
                labelY: midY,
                labelAlign: 'left',
                hitW: Math.max(96, measureTextWidthPx(item.bridgeText, '500 12px "Inter", -apple-system, BlinkMacSystemFont, sans-serif') + 20)
            });
            recordYRange(midY);
            return;
        }

        const cMeta = corridorLayoutMap.get(item);
        const xL = pL.x + mL.jointBoxW / 2;
        const xR = pR.x - mR.jointBoxW / 2;
        const yL = pL.y;
        const yR = pR.y;
        const staggerStep = cMeta.corridorCount > 1
            ? (cMeta.corridorRank - (cMeta.corridorCount - 1) / 2) * 14
            : 0;
        const knee1X = xL + Math.max(38, 65 + staggerStep);
        const knee2X = xR - Math.max(38, 65 + staggerStep);
        const laneY = cMeta.laneY;
        const singlePairStraight = cMeta.distinctPairs === 1 && Math.abs(cMeta.pOff) < 0.5;

        let points;
        let segStartX;
        let segEndX;

        if (singlePairStraight && bridgeAlign === 'top' && yR < yL - 0.5) {
            points = [[xL, yL], [knee1X, yR], [xR, yR]];
            segStartX = knee1X;
            segEndX = xR;
        } else if (singlePairStraight && bridgeAlign === 'bottom' && yR > yL + 0.5) {
            points = [[xL, yL], [knee1X, yR], [xR, yR]];
            segStartX = knee1X;
            segEndX = xR;
        } else if (Math.abs(yL - laneY) < 0.5 && Math.abs(yR - laneY) < 0.5) {
            points = [[xL, yL], [xR, yR]];
            segStartX = xL;
            segEndX = xR;
        } else {
            points = [[xL, yL], [knee1X, laneY], [knee2X, laneY], [xR, yR]];
            segStartX = knee1X;
            segEndX = knee2X;
        }

        const leftCorridorEdge = pL.x + colMetrics[item.colL].reqRight - 20;
        const rightCorridorEdge = pR.x - colMetrics[item.colR].reqLeft + 20;
        const corridorMidX = (leftCorridorEdge + rightCorridorEdge) / 2;
        const labelX = Math.max(segStartX + 34, Math.min(segEndX - 34, corridorMidX));

        routes.push({
            ...item,
            xL,
            xR,
            yL,
            yR,
            knee1X,
            knee2X,
            laneY,
            points,
            labelX,
            labelY: laneY,
            labelAlign: 'center',
            hitW: Math.max(110, segEndX - segStartX - 16)
        });
        recordYRange(laneY);
    });

    // 2. Non-adjacent / Multi-hop bridges (span > 1): route on dedicated highway lanes clear of ALL intermediate joints
    const multiHop = rawBridges
        .filter((item) => item.span > 1)
        .sort((a, b) => (a.span - b.span) || (a.colL - b.colL));

    const useBottomHighway = bridgeAlign === 'bottom';
    const highwayLanes = []; // each lane: [{ colL, colR, y }]

    multiHop.forEach((item) => {
        const pL = localPos[item.leftCode];
        const pR = localPos[item.rightCode];
        const mL = localMetrics[item.leftCode];
        const mR = localMetrics[item.rightCode];

        let spanTopY = Infinity;
        let spanBotY = -Infinity;
        for (let c = item.colL; c <= item.colR; c++) {
            if (colMetrics[c].colTopY < spanTopY) spanTopY = colMetrics[c].colTopY;
            if (colMetrics[c].colBotY > spanBotY) spanBotY = colMetrics[c].colBotY;
        }

        let laneIdx = 0;
        while (laneIdx < highwayLanes.length) {
            const conflicts = highwayLanes[laneIdx].some(
                (occ) => !(item.colR <= occ.colL || item.colL >= occ.colR)
            );
            if (!conflicts) break;
            laneIdx++;
        }
        if (!highwayLanes[laneIdx]) highwayLanes[laneIdx] = [];

        const laneGap = 54;
        const laneY = useBottomHighway
            ? (spanBotY + 42 + laneIdx * laneGap)
            : (spanTopY - 42 - laneIdx * laneGap);

        highwayLanes[laneIdx].push({ colL: item.colL, colR: item.colR, y: laneY });

        const xL = pL.x + mL.jointBoxW / 2;
        const xR = pR.x - mR.jointBoxW / 2;
        const hasRightBranchesOnL = mL.outItems.length > 0 || (mL.loopSide === 'right' && mL.loopItems.length > 0);
        const hasLeftBranchesOnR = mR.inItems.length > 0 || (mR.loopSide === 'left' && mR.loopItems.length > 0);

        const safeExitKneeX = hasRightBranchesOnL
            ? Math.max(xL + 36, pL.x + colMetrics[item.colL].reqRight - 14)
            : (xL + 36);
        const safeEnterKneeX = hasLeftBranchesOnR
            ? Math.min(xR - 36, pR.x - colMetrics[item.colR].reqLeft + 14)
            : (xR - 36);

        const canUseOuterCorridor = safeExitKneeX + 48 < safeEnterKneeX;
        const points = [];
        let segStartX;
        let segEndX;

        if (canUseOuterCorridor) {
            const exitBendX = hasRightBranchesOnL ? safeExitKneeX + 22 : safeExitKneeX;
            const enterBendX = hasLeftBranchesOnR ? safeEnterKneeX - 22 : safeEnterKneeX;
            points.push([xL, pL.y]);
            if (hasRightBranchesOnL) points.push([safeExitKneeX, pL.y]);
            points.push([exitBendX, laneY], [enterBendX, laneY]);
            if (hasLeftBranchesOnR) points.push([safeEnterKneeX, pR.y]);
            points.push([xR, pR.y]);
            segStartX = exitBendX;
            segEndX = enterBendX;
        } else {
            const exitKneeX = xL + 36;
            const enterKneeX = xR - 36;
            points.push([xL, pL.y], [exitKneeX, laneY], [enterKneeX, laneY], [xR, pR.y]);
            segStartX = exitKneeX;
            segEndX = enterKneeX;
        }

        const labelX = (segStartX + segEndX) / 2;

        routes.push({
            ...item,
            xL,
            xR,
            yL: pL.y,
            yR: pR.y,
            laneY,
            hasRightBranchesOnL,
            hasLeftBranchesOnR,
            safeExitKneeX,
            safeEnterKneeX,
            canUseOuterCorridor,
            points,
            labelX,
            labelY: laneY,
            labelAlign: 'center',
            hitW: Math.max(120, segEndX - segStartX - 24),
            isMultiHop: true
        });
        recordYRange(laneY);
    });

    // 3. Separate hub-joint bridge attachment ports & crossing-free risers when >=2 bridges share the same joint side
    const leftEdgePorts = new Map();  // rightCode -> routes entering its left edge
    const rightEdgePorts = new Map(); // leftCode -> routes exiting its right edge

    routes.forEach((rt) => {
        if (rt.span === 0) return;
        if (!rightEdgePorts.has(rt.leftCode)) rightEdgePorts.set(rt.leftCode, []);
        rightEdgePorts.get(rt.leftCode).push(rt);
        if (!leftEdgePorts.has(rt.rightCode)) leftEdgePorts.set(rt.rightCode, []);
        leftEdgePorts.get(rt.rightCode).push(rt);
    });

    const sortPortsMonotonic = (list, side) => {
        list.sort((a, b) => {
            if (Math.abs(a.laneY - b.laneY) > 0.5) return a.laneY - b.laneY;
            const ayOther = side === 'right' ? a.yR : a.yL;
            const byOther = side === 'right' ? b.yR : b.yL;
            if (Math.abs(ayOther - byOther) > 0.5) return ayOther - byOther;
            return (b.span - a.span) || ((a.xR - a.xL) - (b.xR - b.xL));
        });
    };

    const jointBoxHMap = {};
    const portAssignL = new Map(); // route -> { dy, rank, count }
    const portAssignR = new Map(); // route -> { dy, rank, count }

    const allJointCodes = new Set([...leftEdgePorts.keys(), ...rightEdgePorts.keys()]);
    allJointCodes.forEach((jc) => {
        const lList = leftEdgePorts.get(jc) || [];
        const rList = rightEdgePorts.get(jc) || [];
        const maxPorts = Math.max(lList.length, rList.length, 1);
        const boxH = maxPorts >= 2 ? Math.min(54, 14 + maxPorts * 8) : 22;
        jointBoxHMap[jc] = boxH;

        if (lList.length >= 2) {
            sortPortsMonotonic(lList, 'left');
            const step = Math.min(9, (boxH - 8) / Math.max(1, lList.length - 1));
            lList.forEach((rt, idx) => {
                portAssignR.set(rt, {
                    dy: (idx - (lList.length - 1) / 2) * step,
                    rank: idx,
                    count: lList.length
                });
            });
        }
        if (rList.length >= 2) {
            sortPortsMonotonic(rList, 'right');
            const step = Math.min(9, (boxH - 8) / Math.max(1, rList.length - 1));
            rList.forEach((rt, idx) => {
                portAssignL.set(rt, {
                    dy: (idx - (rList.length - 1) / 2) * step,
                    rank: idx,
                    count: rList.length
                });
            });
        }
    });

    routes.forEach((rt) => {
        if (rt.span === 0) return;
        const pA_L = portAssignL.get(rt);
        const pA_R = portAssignR.get(rt);
        if (!pA_L && !pA_R) return;

        const yL = rt.yL + (pA_L ? pA_L.dy : 0);
        const yR = rt.yR + (pA_R ? pA_R.dy : 0);

        if (!rt.isMultiHop) {
            const k1 = rt.knee1X || (rt.xL + 65);
            const k2 = rt.knee2X || (rt.xR - 65);
            if (Math.abs(yL - rt.laneY) < 0.5 && Math.abs(yR - rt.laneY) < 0.5) {
                rt.points = [[rt.xL, yL], [rt.xR, yR]];
                rt.labelY = yL;
            } else {
                rt.points = [[rt.xL, yL], [k1, rt.laneY], [k2, rt.laneY], [rt.xR, yR]];
                rt.labelY = rt.laneY;
            }
            return;
        }

        // Multi-hop bridge with >=2 bridges on left or right port: river-route elbow X so wires never cross
        const riverIdxL = pA_L
            ? (rt.laneY <= rt.yL ? pA_L.rank : (pA_L.count - 1 - pA_L.rank))
            : 0;
        const riverIdxR = pA_R
            ? (rt.laneY <= rt.yR ? pA_R.rank : (pA_R.count - 1 - pA_R.rank))
            : 0;

        let exitBendX = rt.canUseOuterCorridor
            ? (rt.hasRightBranchesOnL ? rt.safeExitKneeX + 22 : rt.safeExitKneeX)
            : (rt.xL + 36);
        let enterBendX = rt.canUseOuterCorridor
            ? (rt.hasLeftBranchesOnR ? rt.safeEnterKneeX - 22 : rt.safeEnterKneeX)
            : (rt.xR - 36);

        let exitKneeX = rt.safeExitKneeX;
        let enterKneeX = rt.safeEnterKneeX;

        if (pA_L && pA_L.count >= 2) {
            if (rt.canUseOuterCorridor && rt.hasRightBranchesOnL) {
                exitKneeX = rt.safeExitKneeX + riverIdxL * 14;
                exitBendX = exitKneeX + 22;
            } else {
                exitBendX = rt.xL + 24 + riverIdxL * 14;
            }
        }
        if (pA_R && pA_R.count >= 2) {
            if (rt.canUseOuterCorridor && rt.hasLeftBranchesOnR) {
                enterKneeX = rt.safeEnterKneeX - riverIdxR * 14;
                enterBendX = enterKneeX - 22;
            } else {
                enterBendX = rt.xR - 24 - riverIdxR * 14;
            }
        }

        // Guard against crossing midpoint on tight spans
        if (exitBendX + 36 < enterBendX) {
            const pts = [[rt.xL, yL]];
            if (rt.canUseOuterCorridor && rt.hasRightBranchesOnL) pts.push([exitKneeX, yL]);
            pts.push([exitBendX, rt.laneY], [enterBendX, rt.laneY]);
            if (rt.canUseOuterCorridor && rt.hasLeftBranchesOnR) pts.push([enterKneeX, yR]);
            pts.push([rt.xR, yR]);
            rt.points = pts;
            rt.labelX = (exitBendX + enterBendX) / 2;
            rt.hitW = Math.max(120, enterBendX - exitBendX - 24);
        } else {
            rt.points[0][1] = yL;
            rt.points[rt.points.length - 1][1] = yR;
            if (rt.points.length >= 6) {
                rt.points[1][1] = yL;
                rt.points[rt.points.length - 2][1] = yR;
            }
        }
    });

    return { routes, minRouteY, maxRouteY, jointBoxHMap };
}

function computeClusterSharedWireRoutes(comp, jointPositions, jointMetricLookup, isLeftSide) {
    const sharedList = isLeftSide ? (comp.sharedIn || []) : (comp.sharedOut || []);
    if (sharedList.length === 0) return [];

    const branchField = isLeftSide ? 'termF' : 'termR';
    const edgeSign = isLeftSide ? -1 : 1;

    const occupiedBands = [];
    let maxMemberArmTextSpan = 0;

    comp.forEach((joint) => {
        const p = jointPositions[joint.code];
        const jm = jointMetricLookup[joint.code];
        if (!p || !jm) return;

        const sideRows = isLeftSide ? joint.incoming : joint.outgoing;
        const sideRelYs = isLeftSide ? jm.inRelYs : jm.outRelYs;
        sideRows.forEach((row, rIdx) => {
            const relY = sideRelYs[rIdx];
            if (!Number.isFinite(relY)) return;
            const m = getBranchItemMetrics(row, branchField);
            occupiedBands.push({
                colX: p.x,
                y: p.y + relY,
                halfH: m.halfH
            });
            const armSpan = jm.jointBoxW / 2 + 160 + 18 + m.textW;
            if (armSpan > maxMemberArmTextSpan) maxMemberArmTextSpan = armSpan;
        });

        if (jm.loopSide === (isLeftSide ? 'left' : 'right')) {
            (joint.selfLoops || []).forEach((lRow, lIdx) => {
                const relY = jm.loopRelYs?.[lIdx];
                if (!Number.isFinite(relY)) return;
                const m = getSelfLoopItemMetrics(lRow);
                occupiedBands.push({
                    colX: p.x,
                    y: p.y + relY,
                    halfH: m.halfH
                });
            });
        }

        (joint.midStrips || []).forEach((mRow, mIdx) => {
            const relY = jm.midRelYs?.[mIdx];
            if (!Number.isFinite(relY)) return;
            occupiedBands.push({
                colX: p.x,
                y: p.y + relY,
                halfH: jm.midHalfHeights?.[mIdx] || 36
            });
        });
    });

    const items = sharedList.map((sw, origIdx) => {
        const anchors = sw.joints
            .map((jc) => {
                const p = jointPositions[jc];
                const jm = jointMetricLookup[jc];
                if (!p || !jm) return null;
                return {
                    jointCode: jc,
                    x: p.x + edgeSign * (jm.jointBoxW / 2),
                    y: p.y,
                    colX: p.x,
                    halfBoxW: jm.jointBoxW / 2
                };
            })
            .filter(Boolean);

        const metrics = getBranchItemMetrics(sw.row, branchField);
        const idealY = anchors.length > 0
            ? anchors.reduce((sum, a) => sum + a.y, 0) / anchors.length
            : 0;

        return { sw, origIdx, anchors, metrics, idealY, branchY: idealY, kneeX: 0, endX: 0 };
    });

    const validItems = items.filter((it) => it.anchors.length > 0);
    if (validItems.length === 0) return [];

    const sorted = validItems.slice().sort((a, b) => (a.idealY - b.idealY) || (a.origIdx - b.origIdx));
    const extremeEdgeX = isLeftSide
        ? Math.min(...sorted.flatMap((it) => it.anchors.map((a) => a.x)))
        : Math.max(...sorted.flatMap((it) => it.anchors.map((a) => a.x)));

    const relevantBands = occupiedBands.filter((b) =>
        sorted.some((it) => it.anchors.some((a) => Math.abs(a.colX - b.colX) < 120))
    );

    const resolveConflictWithOccupied = (yVal, halfH, preferDir = 0) => {
        let curY = yVal;
        for (let iter = 0; iter < 8; iter++) {
            const hit = relevantBands.find((b) => Math.abs(curY - b.y) < (b.halfH + halfH + 10));
            if (!hit) break;
            const upY = hit.y - (hit.halfH + halfH + 12);
            const downY = hit.y + (hit.halfH + halfH + 12);
            if (preferDir < 0) curY = upY;
            else if (preferDir > 0) curY = downY;
            else curY = Math.abs(upY - yVal) <= Math.abs(downY - yVal) ? upY : downY;
        }
        return curY;
    };

    if (sorted.length === 1) {
        sorted[0].branchY = resolveConflictWithOccupied(sorted[0].idealY, sorted[0].metrics.halfH, -1);
    } else {
        const totalSpan = sorted.reduce((acc, it, i) =>
            acc + (i === 0 ? 0 : sorted[i - 1].metrics.halfH + it.metrics.halfH + 16), 0);
        const avgIdeal = sorted.reduce((acc, it) => acc + it.idealY, 0) / sorted.length;
        let curY = avgIdeal - totalSpan / 2;
        for (let i = 0; i < sorted.length; i++) {
            if (i > 0) {
                const minNext = sorted[i - 1].branchY + sorted[i - 1].metrics.halfH + sorted[i].metrics.halfH + 16;
                if (curY < minNext) curY = minNext;
            }
            let nudged = resolveConflictWithOccupied(curY, sorted[i].metrics.halfH, i === 0 ? -1 : 1);
            if (i > 0) {
                const minNext = sorted[i - 1].branchY + sorted[i - 1].metrics.halfH + sorted[i].metrics.halfH + 16;
                if (nudged < minNext) {
                    nudged = resolveConflictWithOccupied(minNext, sorted[i].metrics.halfH, 1);
                }
            }
            sorted[i].branchY = nudged;
            curY = nudged;
        }
    }

    const hasMemberBranchesOnSide = relevantBands.length > 0;
    const baseKneeOffset = hasMemberBranchesOnSide ? 86 : 72;
    const baseEndOffset = hasMemberBranchesOnSide ? 194 : 168;

    sorted.forEach((it, sortIdx) => {
        const kneeOff = baseKneeOffset + sortIdx * 20;
        const endOff = Math.max(baseEndOffset + sortIdx * 20, kneeOff + 96);
        it.kneeX = extremeEdgeX + edgeSign * kneeOff;
        it.endX = extremeEdgeX + edgeSign * endOff;
    });

    return validItems;
}

/**
 * Arrange clusters into a cleanly left-and-right justified horizontal-rectangle grid:
 * - Supports horizontal bridge columns with Atas/Tengah/Bawah stepping, multi-hop highway lanes,
 *   vertical comma stacks (e.g. J8, J9 in 1 section), and self-loop CCT wires.
 * - Guarantees zero overlap between branches, bridges, joint boxes, and section borders at any zoom level.
 */
function buildClusterGridLayout(clusters) {
    const colGap = 44;
    const rowGap = 44;
    const boxHeaderPad = 46;
    const boxBottomPad = 26;
    const bridgeAlign = appState.bridgeAlign || 'top';

    const measured = clusters.map((comp) => {
        const columns = comp.columns || comp.map((j) => [j]);
        const sharedIn = comp.sharedIn || [];
        const sharedOut = comp.sharedOut || [];

        // Track which joints have incoming/outgoing horizontal bridges so branches clear the bridge lane
        const hasIncomingBridge = new Set();
        const hasOutgoingBridge = new Set();
        const colHasLeftBridge = new Array(columns.length).fill(false);
        const jointColIdx = new Map();
        columns.forEach((stack, cIdx) => stack.forEach((j) => jointColIdx.set(j.code, cIdx)));

        comp.forEach((j) => {
            const cFrom = jointColIdx.get(j.code);
            j.bridges.forEach((b) => {
                const cTo = jointColIdx.get(b.to);
                if (cTo !== undefined && cTo !== cFrom) {
                    if (cFrom < cTo) {
                        hasOutgoingBridge.add(j.code);
                        hasIncomingBridge.add(b.to);
                        colHasLeftBridge[cTo] = true;
                    } else {
                        hasIncomingBridge.add(j.code);
                        hasOutgoingBridge.add(b.to);
                        colHasLeftBridge[cFrom] = true;
                    }
                }
            });
        });

        const borderPadX = 42;
        const sharedInItems = sharedIn.map((sw) => getBranchItemMetrics(sw.row, 'termF'));
        const sharedOutItems = sharedOut.map((sw) => getBranchItemMetrics(sw.row, 'termR'));
        const sharedInSpanH = sharedInItems.reduce((s, it) => s + it.halfH * 2 + 14, 0);
        const sharedOutSpanH = sharedOutItems.reduce((s, it) => s + it.halfH * 2 + 14, 0);
        const dynamicSharedGap = Math.max(36, sharedInSpanH, sharedOutSpanH);

        // Compute horizontal & vertical metrics for each column stack
        // Anchor stack around its joint-node midpoint so relative Y stepping between columns is strictly preserved
        const colMetrics = columns.map((stack) => {
            const jMetrics = stack.map((j) =>
                measureJointLayout(j, hasIncomingBridge.has(j.code), hasOutgoingBridge.has(j.code), bridgeAlign)
            );

            // Compute vertical offsets inside the stack
            const yOffsets = [0];
            for (let i = 1; i < stack.length; i++) {
                const sharedExtra = (sharedIn.length > 0 || sharedOut.length > 0) ? dynamicSharedGap : 24;
                yOffsets.push(yOffsets[i - 1] + jMetrics[i - 1].bottomExtent + jMetrics[i].topExtent + sharedExtra);
            }

            const nodeMid = (yOffsets[0] + yOffsets[stack.length - 1]) / 2;
            const anchoredYOffsets = yOffsets.map((y) => y - nodeMid);
            const colTopY = anchoredYOffsets[0] - jMetrics[0].topExtent;
            const colBotY = anchoredYOffsets[stack.length - 1] + jMetrics[stack.length - 1].bottomExtent;

            const reqLeftBase = Math.max(...jMetrics.map((m) => m.reqLeft));
            const reqRightBase = Math.max(...jMetrics.map((m) => m.reqRight));

            return {
                stack,
                jMetrics,
                yOffsets: anchoredYOffsets,
                topExtent: -colTopY,
                bottomExtent: colBotY,
                colTopY,
                colBotY,
                reqLeft: reqLeftBase,
                reqRight: reqRightBase
            };
        });

        // Apply clean vertical stepping across bridged columns when bridgeAlign is 'top' or 'bottom':
        // - 'top' (Atas): J1 sits lower-left, J2 steps UP to upper-right with its own vertical zone
        // - 'bottom' (Bawah): J1 sits upper-left, J2 steps DOWN to lower-right with its own vertical zone
        // - 'middle' (Tengah): bridged columns stay horizontally centered on the exact same axis
        const colStepY = [0];
        if (colMetrics.length > 1 && (bridgeAlign === 'top' || bridgeAlign === 'bottom')) {
            const stepSign = bridgeAlign === 'top' ? -1 : 1;
            const stepDelta = 112;
            for (let c = 1; c < colMetrics.length; c++) {
                colStepY.push(colHasLeftBridge[c] ? colStepY[c - 1] + stepSign * stepDelta : colStepY[c - 1]);
            }
        } else {
            for (let c = 1; c < colMetrics.length; c++) colStepY.push(0);
        }

        // Center the whole cluster uniformly vertically while preserving exact relative joint Y positions
        let rawMinY = Infinity;
        let rawMaxY = -Infinity;
        colMetrics.forEach((cm, c) => {
            const topY = colStepY[c] + cm.colTopY;
            const botY = colStepY[c] + cm.colBotY;
            if (topY < rawMinY) rawMinY = topY;
            if (botY > rawMaxY) rawMaxY = botY;
        });
        const clusterMidY = (rawMinY + rawMaxY) / 2;

        colMetrics.forEach((cm, c) => {
            const dy = colStepY[c] - clusterMidY;
            cm.yOffsets = cm.yOffsets.map((y) => y + dy);
            cm.colTopY += dy;
            cm.colBotY += dy;
        });

        let maxTop = 84;
        let maxBottom = 84;
        colMetrics.forEach((cm) => {
            if (-cm.colTopY > maxTop) maxTop = -cm.colTopY;
            if (cm.colBotY > maxBottom) maxBottom = cm.colBotY;
        });

        // Account for separated shared comma wire horizontal width & vertical bounds before corridor spacing
        if (sharedIn.length > 0 || sharedOut.length > 0) {
            const tempPos = {};
            const tempMetrics = {};
            colMetrics.forEach((cm, cIdx) => {
                cm.stack.forEach((j, sIdx) => {
                    tempPos[j.code] = { x: cIdx * 460, y: cm.yOffsets[sIdx], colIdx: cIdx };
                    tempMetrics[j.code] = cm.jMetrics[sIdx];
                });
            });

            if (sharedIn.length > 0) {
                const routesIn = computeClusterSharedWireRoutes(comp, tempPos, tempMetrics, true);
                routesIn.forEach((rt) => {
                    const targetCols = [...new Set(rt.sw.joints.map((jc) => jointColIdx.get(jc)).filter((c) => c !== undefined))];
                    const minCol = targetCols.length > 0 ? Math.min(...targetCols) : 0;
                    const minColX = minCol * 460;
                    const span = (minColX - rt.endX) + 18 + rt.metrics.textW + borderPadX;
                    if (span > colMetrics[minCol].reqLeft) colMetrics[minCol].reqLeft = span;
                    const topY = rt.branchY - rt.metrics.halfH - 12;
                    const botY = rt.branchY + rt.metrics.halfH + 12;
                    if (-topY > maxTop) maxTop = -topY;
                    if (botY > maxBottom) maxBottom = botY;
                });
            }

            if (sharedOut.length > 0) {
                const routesOut = computeClusterSharedWireRoutes(comp, tempPos, tempMetrics, false);
                routesOut.forEach((rt) => {
                    const srcCols = [...new Set(rt.sw.joints.map((jc) => jointColIdx.get(jc)).filter((c) => c !== undefined))];
                    const maxCol = srcCols.length > 0 ? Math.max(...srcCols) : colMetrics.length - 1;
                    const maxColX = maxCol * 460;
                    const span = (rt.endX - maxColX) + 18 + rt.metrics.textW + borderPadX;
                    if (span > colMetrics[maxCol].reqRight) colMetrics[maxCol].reqRight = span;
                    const topY = rt.branchY - rt.metrics.halfH - 12;
                    const botY = rt.branchY + rt.metrics.halfH + 12;
                    if (-topY > maxTop) maxTop = -topY;
                    if (botY > maxBottom) maxBottom = botY;
                });
            }
        }

        // Compute horizontal column offsets ensuring bridge labels & adjacent branch labels NEVER overlap
        const colOffsets = [0];
        for (let c = 1; c < colMetrics.length; c++) {
            let maxBridgeTextW = 0;
            comp.forEach((j) => {
                const cFrom = jointColIdx.get(j.code);
                j.bridges.forEach((b) => {
                    const cTo = jointColIdx.get(b.to);
                    if ((cFrom === c - 1 && cTo === c) || (cFrom === c && cTo === c - 1)) {
                        const bText = extractWireSpecLinesFromRow(b);
                        const w = measureTextWidthPx(bText, '500 12px "Inter", -apple-system, BlinkMacSystemFont, sans-serif');
                        if (w > maxBridgeTextW) maxBridgeTextW = w;
                    }
                });
            });

            const leftHalfMax = Math.max(...colMetrics[c - 1].jMetrics.map((m) => m.jointBoxW / 2));
            const rightHalfMax = Math.max(...colMetrics[c].jMetrics.map((m) => m.jointBoxW / 2));
            const minBridgeSpace = leftHalfMax + rightHalfMax + maxBridgeTextW + 132;
            const corridorPad = Math.max(64, maxBridgeTextW + 68);
            const pairSpacing = Math.max(
                460,
                colMetrics[c - 1].reqRight + colMetrics[c].reqLeft + corridorPad,
                minBridgeSpace
            );
            colOffsets.push(colOffsets[c - 1] + pairSpacing);
        }

        // Compute exact bridge routes (including multi-hop highway lanes & hub ports) and expand vertical bounds
        const { routes: bridgeRoutes, minRouteY, maxRouteY, jointBoxHMap } = computeClusterBridgeRoutes(
            comp,
            colMetrics,
            colOffsets,
            jointColIdx,
            bridgeAlign
        );
        if (Number.isFinite(minRouteY) && -minRouteY > maxTop) {
            maxTop = -minRouteY;
        }
        if (Number.isFinite(maxRouteY) && maxRouteY > maxBottom) {
            maxBottom = maxRouteY;
        }
        // Ensure top/bottom clearance if any hub joint box expanded vertically
        colMetrics.forEach((cm) => {
            cm.stack.forEach((j, sIdx) => {
                const bH = jointBoxHMap?.[j.code] || 22;
                if (bH > 22) {
                    const yC = cm.yOffsets[sIdx];
                    const extraTop = bH / 2 + 40;
                    const specCnt = j.spec ? j.spec.split('\n').filter((l) => l.trim()).length : 0;
                    const extraBot = bH / 2 + 16 + specCnt * 13;
                    if (-(yC - extraTop) > maxTop) maxTop = -(yC - extraTop);
                    if ((yC + extraBot) > maxBottom) maxBottom = yC + extraBot;
                }
            });
        });

        const leftMargin = colMetrics[0].reqLeft;
        const rightMargin = colMetrics[colMetrics.length - 1].reqRight;
        const titleJoints = comp.orderedJoints || comp;
        const titleLabel = titleJoints.map((j) => `${j.code} [${j.terminal}]`).join(' — ');
        const minTitleW = measureTextWidthPx(titleLabel, '700 10px "Inter", -apple-system, BlinkMacSystemFont, sans-serif') + 48;

        let boxW = leftMargin + colOffsets[colOffsets.length - 1] + rightMargin;
        let adjustedLeftMargin = leftMargin;
        if (boxW < minTitleW) {
            const diff = minTitleW - boxW;
            boxW = minTitleW;
            adjustedLeftMargin += diff / 2;
        }

        const boxH = boxHeaderPad + maxTop + maxBottom + boxBottomPad;

        return {
            comp,
            columns,
            colMetrics,
            colOffsets,
            bridgeRoutes,
            jointBoxHMap,
            sharedIn,
            sharedOut,
            sharedInItems,
            sharedOutItems,
            jointColIdx,
            boxW,
            boxH,
            leftMargin: adjustedLeftMargin,
            topExtent: maxTop,
            bottomExtent: maxBottom
        };
    });

    // Distribute items evenly across an optimal horizontal-rectangle grid
    const totalCount = measured.length;
    let visualRows = [];

    if (totalCount <= 1) {
        visualRows = totalCount === 1 ? [measured] : [];
    } else {
        const targetAspect = 1.85;
        let bestScore = Infinity;
        let bestRows = [measured];

        const minCols = totalCount === 2 ? 2 : Math.min(3, totalCount);
        const maxCols = Math.min(7, totalCount);

        for (let cols = minCols; cols <= maxCols; cols++) {
            const numRows = Math.ceil(totalCount / cols);
            const baseCount = Math.floor(totalCount / numRows);
            const remainder = totalCount % numRows;

            const candidateRows = [];
            let cursor = 0;
            for (let r = 0; r < numRows; r++) {
                const count = baseCount + (r < remainder ? 1 : 0);
                candidateRows.push(measured.slice(cursor, cursor + count));
                cursor += count;
            }

            const estW = Math.max(...candidateRows.map((row) =>
                row.reduce((s, it) => s + it.boxW, 0) + Math.max(0, row.length - 1) * colGap
            ));
            const estH = candidateRows.reduce((s, row) =>
                s + Math.max(...row.map((it) => it.boxH)), 0
            ) + Math.max(0, candidateRows.length - 1) * rowGap;

            const aspect = estW / Math.max(1, estH);
            // Penalize portrait layouts so the overall layout stays a horizontal rectangle
            const portraitPenalty = aspect < 1.15 ? 10 : 0;
            const score = Math.abs(aspect - targetAspect) + portraitPenalty;

            if (score < bestScore) {
                bestScore = score;
                bestRows = candidateRows;
            }
        }
        visualRows = bestRows;
    }

    // Justify left & right outer borders evenly across every row
    const rowNaturalWidths = visualRows.map((items) =>
        items.reduce((sum, it) => sum + it.boxW, 0) + Math.max(0, items.length - 1) * colGap
    );
    const gridWidth = rowNaturalWidths.length > 0 ? Math.max(...rowNaturalWidths) : 0;

    // Equalize row heights across columns for crisp alignment
    const rowMetrics = visualRows.map((items, idx) => ({
        items,
        rowH: Math.max(...items.map((it) => it.boxH)),
        naturalW: rowNaturalWidths[idx]
    }));

    const totalH = rowMetrics.reduce((sum, r) => sum + r.rowH, 0) + Math.max(0, rowMetrics.length - 1) * rowGap;
    const positioned = [];

    let currentY = -totalH / 2;
    rowMetrics.forEach((row) => {
        const extraTotal = Math.max(0, gridWidth - row.naturalW);
        const extraPerBox = extraTotal / row.items.length;
        let currentX = -gridWidth / 2;

        row.items.forEach((item) => {
            const targetW = item.boxW + extraPerBox;
            positioned.push({
                ...item,
                boxX: currentX,
                boxY: currentY,
                boxW: targetW,
                boxH: row.rowH,
                leftMargin: item.leftMargin + extraPerBox / 2,
                centerY: currentY + boxHeaderPad + item.topExtent + (row.rowH - item.boxH) / 2
            });
            currentX += targetW + colGap;
        });
        currentY += row.rowH + rowGap;
    });

    return { positioned };
}

function renderClusterToCanvas(layout, showDoubleBox, jointCodes, collectSearchable, collectHit, collectCctHover = null) {
    const {
        comp,
        colMetrics,
        colOffsets,
        sharedIn = [],
        sharedOut = [],
        sharedInItems = [],
        sharedOutItems = [],
        boxX,
        boxY,
        boxW,
        boxH,
        centerY
    } = layout;

    const isExport = !collectHit && !collectCctHover;
    const sectionCode = comp.sectionLabel || comp.map((j) => j.code).join(',');
    const titleJoints = comp.orderedJoints || comp;
    const titleLabel = titleJoints.map((j) => `${j.code} [${j.terminal}]`).join(' — ');

    if (showDoubleBox) {
        drawDoubleLineBox(boxX, boxY, boxW, boxH, titleLabel);

        if (collectHit) {
            const tagW = measureTextWidthPx(titleLabel, '700 10px "Inter", -apple-system, BlinkMacSystemFont, sans-serif') + 18;
            collectHit({
                type: 'section',
                sectionCode,
                jointCode: comp[0]?.code || sectionCode,
                rowId: null,
                x0: boxX + 4,
                y0: boxY + 4,
                x1: boxX + 5 + tagW,
                y1: boxY + 26,
                boxBounds: { x: boxX, y: boxY, w: boxW, h: boxH },
                priority: 6
            });
        }
    }

    const startX = boxX + layout.leftMargin;
    const jointPositions = {};
    const jointMetricLookup = {};

    colMetrics.forEach((cm, cIdx) => {
        const colX = startX + colOffsets[cIdx];
        cm.stack.forEach((j, sIdx) => {
            const jY = centerY + cm.yOffsets[sIdx];
            jointPositions[j.code] = { x: colX, y: jY, joint: j, colIdx: cIdx };
            jointMetricLookup[j.code] = cm.jMetrics[sIdx];
        });
    });

    const pal = getCanvasThemePalette();
    const bridgeRoutes = layout.bridgeRoutes || [];

    // 1. Bridges between joined Joint Centers (pre-routed non-overlapping adjacent & multi-hop highway lanes)
    bridgeRoutes.forEach((route) => {
        const b = route.bridge;
        const swapAnim = !isExport ? getRowSwapAnimState(b?.id) : null;
        const fromCol = jointPositions[route.fromCode]?.colIdx ?? 0;
        const toCol = jointPositions[route.toCode]?.colIdx ?? 0;
        const animSlideX = swapAnim ? Math.round((fromCol <= toCol ? -1 : 1) * swapAnim.slideFactor * 36) : 0;
        const worldPts = route.points.map(([lx, ly]) => [startX + lx, centerY + ly]);
        const midX = startX + route.labelX + animSlideX;
        const midY = centerY + route.labelY;

        ctx.save();
        if (swapAnim) {
            ctx.globalAlpha = 0.5 + 0.5 * swapAnim.ease;
        }
        drawColoredWirePath(worldPts, b.wireColor, swapAnim ? 2.9 : 2.2);

        const bridgeText = route.bridgeText;
        if (bridgeText) {
            const lines = bridgeText.split('\n');
            const tokenLines = tokenizeCanvasLines(lines, b, { side: 'bridge' });
            const align = route.labelAlign || 'center';
            const branchFont = '500 12px "Inter", -apple-system, BlinkMacSystemFont, sans-serif';
            const l1W = tokenLines.length > 0 ? measureTextWidthPx(lines[0], branchFont) : 0;
            const l2W = lines.length > 1 ? measureTextWidthPx(lines.slice(1).join(' '), branchFont) : 0;
            const boxW = Math.max(32, l1W, l2W) + 10;
            const boxX = align === 'left' ? (midX - 5) : (midX - boxW / 2);
            const hasLine2 = tokenLines.length > 1;
            const boxY = midY - 20;
            const boxH = hasLine2 ? 40 : 20;
            const bridgeSide = fromCol <= toCol ? 'bridge-left' : 'bridge-right';

            renderCctLabelWithCompletion({
                row: b,
                side: bridgeSide,
                boxX,
                boxY,
                boxW,
                boxH,
                isExport,
                collectCctHover,
                drawContentFn: () => {
                    if (tokenLines.length > 0) {
                        drawColoredTextTokensLine(tokenLines[0], midX, midY - 11, align, 12, pal, '500');
                    }
                    if (tokenLines.length > 1) {
                        const combinedRest = tokenLines.slice(1).flat();
                        drawColoredTextTokensLine(combinedRest, midX, midY + 11, align, 12, pal, '500');
                    }
                }
            });
        }
        ctx.restore();

        if (collectSearchable) {
            collectSearchable({
                x: midX,
                y: midY,
                w: Math.max(110, route.hitW || 120),
                h: 44,
                text: [b.from, b.to, bridgeText, b.termF, b.termR, b.wireColor].filter(Boolean).join(' '),
                rowId: b.id,
                jointCode: route.fromCode,
                sectionCode
            });
        }

        if (collectHit && b.id) {
            const bTxtW = measureTextWidthPx(bridgeText, '500 12px "Inter", -apple-system, BlinkMacSystemFont, sans-serif');
            const halfW = Math.max(58, bTxtW / 2 + 12);
            collectHit({
                type: 'cct',
                sectionCode,
                jointCode: route.fromCode,
                rowId: b.id,
                x0: midX - halfW,
                y0: midY - 22,
                x1: midX + halfW,
                y1: midY + 22,
                priority: 4
            });
        }
    });

    comp.forEach((joint) => {
        const jCode = joint.code;
        const pos = jointPositions[jCode];
        const jm = jointMetricLookup[jCode];
        const centerX = pos.x;
        const jY = pos.y;
        const halfBoxW = jm.jointBoxW / 2;

        // 2. Middle Stripping Circuits
        const midCount = joint.midStrips.length;
        if (midCount > 0) {
            if (midCount > 1) {
                const topMidY = jY + jm.midRelYs[midCount - 1];
                const badgeRadius = joint.code.length > 2 ? 13 : 11;
                const badgeTopY = jY - 24 - badgeRadius;

                ctx.beginPath();
                ctx.strokeStyle = pal.ink;
                ctx.lineWidth = 1.6;
                ctx.moveTo(centerX, topMidY);
                ctx.lineTo(centerX, badgeTopY);
                ctx.stroke();
            }

            joint.midStrips.forEach((mRow, mIdx) => {
                const branchY = jY + jm.midRelYs[mIdx];
                drawMiddleStripBranch(centerX, branchY, mRow, mIdx === 0, jm.jointBoxW, collectCctHover, isExport);

                const spans = getMidStripVisualSpans(mRow);
                if (collectSearchable) {
                    collectSearchable({
                        x: centerX,
                        y: branchY,
                        w: spans.leftSpan + spans.rightSpan + 180,
                        h: 48,
                        text: [mRow.from, mRow.to, mRow.termF, mRow.termR, mRow.wireColor].filter(Boolean).join(' '),
                        rowId: mRow.id,
                        jointCode: jCode,
                        sectionCode
                    });
                }

                if (collectHit && mRow.id) {
                    const { leftDisplayLines, rightDisplayLines } = parseMidStripLengths(mRow);
                    const leftW = Math.max(
                        measureTextWidthPx('[MID-STRIP]', '700 9px "Inter", -apple-system, BlinkMacSystemFont, sans-serif'),
                        measureTextWidthPx(leftDisplayLines, '500 12px "Inter", -apple-system, BlinkMacSystemFont, sans-serif')
                    );
                    const rightW = measureTextWidthPx(rightDisplayLines, '500 12px "Inter", -apple-system, BlinkMacSystemFont, sans-serif');
                    const leftHalfH = Math.max(28, Math.ceil(((leftDisplayLines.length + 1) * 14) / 2) + 8);
                    const rightHalfH = Math.max(28, Math.ceil((Math.max(1, rightDisplayLines.length) * 14) / 2) + 8);
                    const leftEndX = centerX - spans.leftSpan;
                    const rightEndX = centerX + spans.rightSpan;

                    collectHit({
                        type: 'cct',
                        sectionCode,
                        jointCode: jCode,
                        rowId: mRow.id,
                        x0: leftEndX - 24 - leftW,
                        y0: branchY - leftHalfH,
                        x1: leftEndX + 34,
                        y1: branchY + leftHalfH,
                        priority: 4
                    });
                    collectHit({
                        type: 'cct',
                        sectionCode,
                        jointCode: jCode,
                        rowId: mRow.id,
                        x0: rightEndX - 34,
                        y0: branchY - rightHalfH,
                        x1: rightEndX + 24 + Math.max(24, rightW),
                        y1: branchY + rightHalfH,
                        priority: 4
                    });
                }
            });
        }

        // 3. Incoming Branches (Left -> Joint Center)
        joint.incoming.forEach((row, rIdx) => {
            const branchY = jY + jm.inRelYs[rIdx];
            drawLeftBranch(centerX - halfBoxW, jY, branchY, row, jointCodes, collectCctHover, isExport);

            const txtW = measureTextWidthPx(row.termF, '500 12px "Inter", -apple-system, BlinkMacSystemFont, sans-serif');
            if (collectSearchable) {
                const hlW = Math.max(150, txtW + 90);
                collectSearchable({
                    x: centerX - halfBoxW - 140 - txtW / 2,
                    y: branchY,
                    w: hlW,
                    h: 52,
                    text: [row.from, row.termF, row.wireColor].filter(Boolean).join(' '),
                    rowId: row.id,
                    jointCode: jCode,
                    sectionCode
                });
            }

            if (collectHit && row.id) {
                const endX = centerX - halfBoxW - 160;
                const lineCnt = (row.termF || '').trim() ? row.termF.trim().split('\n').length : 1;
                const halfH = Math.max(28, Math.ceil((lineCnt * 15) / 2) + 8);
                collectHit({
                    type: 'cct',
                    sectionCode,
                    jointCode: jCode,
                    rowId: row.id,
                    x0: endX - 24 - txtW,
                    y0: branchY - Math.max(30, halfH),
                    x1: endX + 36,
                    y1: branchY + halfH,
                    priority: 4
                });
            }
        });

        // 4. Outgoing Branches (Joint Center -> Right)
        joint.outgoing.forEach((row, rIdx) => {
            const branchY = jY + jm.outRelYs[rIdx];
            drawRightBranch(centerX + halfBoxW, jY, branchY, row, jointCodes, collectCctHover, isExport);

            const txtW = measureTextWidthPx(row.termR, '500 12px "Inter", -apple-system, BlinkMacSystemFont, sans-serif');
            if (collectSearchable) {
                const hlW = Math.max(150, txtW + 90);
                collectSearchable({
                    x: centerX + halfBoxW + 140 + txtW / 2,
                    y: branchY,
                    w: hlW,
                    h: 52,
                    text: [row.to, row.termR, row.wireColor].filter(Boolean).join(' '),
                    rowId: row.id,
                    jointCode: jCode,
                    sectionCode
                });
            }

            if (collectHit && row.id) {
                const endX = centerX + halfBoxW + 160;
                const lineCnt = (row.termR || '').trim() ? row.termR.trim().split('\n').length : 1;
                const halfH = Math.max(28, Math.ceil((lineCnt * 15) / 2) + 8);
                collectHit({
                    type: 'cct',
                    sectionCode,
                    jointCode: jCode,
                    rowId: row.id,
                    x0: endX - 36,
                    y0: branchY - Math.max(30, halfH),
                    x1: endX + 24 + txtW,
                    y1: branchY + halfH,
                    priority: 4
                });
            }
        });

        // 4b. Same-Joint Self-Loop CCTs (e.g. FROM = J1, TO = J1: exits outward and loops back into the same terminal)
        (joint.selfLoops || []).forEach((loopRow, lIdx) => {
            const loopY = jY + (jm.loopRelYs?.[lIdx] || 0);
            const side = jm.loopSide || 'right';
            const edgeX = side === 'left' ? (centerX - halfBoxW) : (centerX + halfBoxW);
            const geom = drawSelfLoopBranch(edgeX, jY, loopY, loopRow, side, collectCctHover, isExport);

            const txtW = measureTextWidthPx(loopRow.loopSpec || 'LOOP', '500 12px "Inter", -apple-system, BlinkMacSystemFont, sans-serif');
            const labelAnchorX = geom.tipX + geom.dir * (geom.loopR + 14);
            if (collectSearchable) {
                const hlW = Math.max(130, txtW + 84);
                collectSearchable({
                    x: side === 'left' ? (labelAnchorX - txtW / 2) : (labelAnchorX + txtW / 2),
                    y: loopY,
                    w: hlW,
                    h: 48,
                    text: ['LOOP', loopRow.from, loopRow.to, loopRow.loopSpec, loopRow.termF, loopRow.termR, loopRow.wireColor].filter(Boolean).join(' '),
                    rowId: loopRow.id,
                    jointCode: jCode,
                    sectionCode
                });
            }

            if (collectHit && loopRow.id) {
                const lineCnt = (loopRow.loopSpec || '').trim() ? loopRow.loopSpec.trim().split('\n').length + 1 : 2;
                const halfH = Math.max(26, Math.ceil((lineCnt * 15) / 2) + 8);
                collectHit({
                    type: 'cct',
                    sectionCode,
                    jointCode: jCode,
                    rowId: loopRow.id,
                    x0: side === 'left' ? (labelAnchorX - txtW - 14) : (geom.kneeX - 10),
                    y0: loopY - halfH,
                    x1: side === 'left' ? (geom.kneeX + 10) : (labelAnchorX + txtW + 14),
                    y1: loopY + halfH,
                    priority: 4
                });
            }
        });

        // 5. Center Joint Node
        const customBoxH = layout.jointBoxHMap?.[jCode] || 22;
        drawJointNode(centerX, jY, joint, jm.jointBoxW, customBoxH);

        if (collectSearchable) {
            collectSearchable({
                x: centerX,
                y: jY - 6,
                w: Math.max(84, jm.jointBoxW + 24),
                h: Math.max(72, customBoxH + 50),
                text: [joint.code, joint.terminal, joint.spec].filter(Boolean).join(' '),
                rowId: null,
                jointCode: jCode,
                sectionCode
            });
        }

        if (collectHit) {
            const specLines = joint.spec ? joint.spec.split('\n').filter((l) => l.trim()).length : 0;
            const specHalfW = joint.spec ? measureTextWidthPx(joint.spec, '500 9.5px "Inter", -apple-system, BlinkMacSystemFont, sans-serif') / 2 : 0;
            const nodeHalfW = Math.max(halfBoxW + 6, specHalfW + 6, 34);
            const nodeHalfH = customBoxH / 2;
            collectHit({
                type: 'section',
                sectionCode,
                jointCode: jCode,
                rowId: null,
                centerRowId: joint.centerRowId || null,
                x0: centerX - nodeHalfW,
                y0: jY - (nodeHalfH + 29),
                x1: centerX + nodeHalfW,
                y1: jY + nodeHalfH + 3 + specLines * 12 + 8,
                boxBounds: { x: boxX, y: boxY, w: boxW, h: boxH },
                priority: 5
            });
        }
    });

    // 6. Shared Multi-Terminal Comma Incoming Wires (e.g., 44 -> J8,J9 in 1 section)
    if (sharedIn.length > 0) {
        const sharedRoutesIn = computeClusterSharedWireRoutes(comp, jointPositions, jointMetricLookup, true);
        sharedRoutesIn.forEach((rt) => {
            const { sw, anchors, branchY, kneeX, endX } = rt;
            drawSharedLeftBranch(anchors, kneeX, endX, branchY, sw.row, jointCodes, collectCctHover, isExport);

            const txtW = measureTextWidthPx(sw.row.termF, '500 12px "Inter", -apple-system, BlinkMacSystemFont, sans-serif');
            if (collectSearchable) {
                collectSearchable({
                    x: endX - txtW / 2,
                    y: branchY,
                    w: Math.max(160, txtW + 90),
                    h: 56,
                    text: [sw.row.from, sw.row.to, sw.row.termF, sw.row.wireColor].filter(Boolean).join(' '),
                    rowId: sw.row.id,
                    jointCode: sw.joints[0],
                    sectionCode
                });
            }

            if (collectHit && sw.row.id) {
                const lineCnt = (sw.row.termF || '').trim() ? sw.row.termF.trim().split('\n').length : 1;
                const halfH = Math.max(28, Math.ceil((lineCnt * 15) / 2) + 8);
                collectHit({
                    type: 'cct',
                    sectionCode,
                    jointCode: sw.joints[0],
                    rowId: sw.row.id,
                    x0: endX - 24 - txtW,
                    y0: branchY - Math.max(30, halfH),
                    x1: endX + 36,
                    y1: branchY + halfH,
                    priority: 4
                });
            }
        });
    }

    // 7. Shared Multi-Terminal Comma Outgoing Wires (e.g., J8,J9 -> 44 in 1 section)
    if (sharedOut.length > 0) {
        const sharedRoutesOut = computeClusterSharedWireRoutes(comp, jointPositions, jointMetricLookup, false);
        sharedRoutesOut.forEach((rt) => {
            const { sw, anchors, branchY, kneeX, endX } = rt;
            drawSharedRightBranch(anchors, kneeX, endX, branchY, sw.row, jointCodes, collectCctHover, isExport);

            const txtW = measureTextWidthPx(sw.row.termR, '500 12px "Inter", -apple-system, BlinkMacSystemFont, sans-serif');
            if (collectSearchable) {
                collectSearchable({
                    x: endX + txtW / 2,
                    y: branchY,
                    w: Math.max(160, txtW + 90),
                    h: 56,
                    text: [sw.row.from, sw.row.to, sw.row.termR, sw.row.wireColor].filter(Boolean).join(' '),
                    rowId: sw.row.id,
                    jointCode: sw.joints[0],
                    sectionCode
                });
            }

            if (collectHit && sw.row.id) {
                const lineCnt = (sw.row.termR || '').trim() ? sw.row.termR.trim().split('\n').length : 1;
                const halfH = Math.max(28, Math.ceil((lineCnt * 15) / 2) + 8);
                collectHit({
                    type: 'cct',
                    sectionCode,
                    jointCode: sw.joints[0],
                    rowId: sw.row.id,
                    x0: endX - 36,
                    y0: branchY - Math.max(30, halfH),
                    x1: endX + 24 + txtW,
                    y1: branchY + halfH,
                    priority: 4
                });
            }
        });
    }
}

function getRowSwapAnimState(rowId) {
    const anim = appState.activeSwapAnim;
    if (!anim || !rowId) {
        return null;
    }
    const matchesRow = anim.rowId === rowId || (anim.rowIds && anim.rowIds.has(rowId));
    if (!matchesRow) {
        return null;
    }
    const elapsed = performance.now() - anim.startTime;
    const dur = Math.max(1, anim.duration || 480);
    const t = Math.min(1, Math.max(0, elapsed / dur));
    const ease = 1 - Math.pow(1 - t, 3);
    return {
        active: true,
        t,
        ease,
        pulse: Math.sin(t * Math.PI),
        slideFactor: 1 - ease
    };
}

function drawSearchMatchOverlays(matches, activeIndex) {
    const pal = getCanvasThemePalette();
    matches.forEach((m, idx) => {
        const isActive = idx === activeIndex;
        const x = m.x - m.w / 2;
        const y = m.y - m.h / 2;

        ctx.save();
        ctx.fillStyle = isActive ? 'rgba(251, 191, 36, 0.34)' : 'rgba(254, 240, 138, 0.25)';
        ctx.fillRect(x, y, m.w, m.h);

        ctx.strokeStyle = isActive ? '#d97706' : '#f59e0b';
        ctx.lineWidth = isActive ? 2.6 : 1.5;
        if (!isActive) ctx.setLineDash([5, 4]);
        ctx.strokeRect(x, y, m.w, m.h);
        ctx.setLineDash([]);

        if (isActive) {
            ctx.fillStyle = pal.tagBg;
            ctx.fillRect(x, y - 16, 46, 15);
            ctx.font = '700 9px "Inter", -apple-system, BlinkMacSystemFont, sans-serif';
            ctx.fillStyle = pal.tagText;
            ctx.textAlign = 'center';
            ctx.textBaseline = 'middle';
            ctx.fillText(`#${idx + 1}`, x + 23, y - 8.5);
        }
        ctx.restore();
    });
}

function drawCanvasSelectionOverlay(positioned, hitTargets) {
    if (!appState.selectedRowId && !appState.selectedSectionCode) return;
    const pal = getCanvasThemePalette();
    const swapAnim = getRowSwapAnimState(appState.selectedRowId);

    ctx.save();
    if (appState.selectedRowId) {
        const selectedHits = hitTargets.filter((h) =>
            (h.type === 'cct' && h.rowId === appState.selectedRowId) ||
            (h.centerRowId && h.centerRowId === appState.selectedRowId)
        );
        if (selectedHits.length > 0) {
            selectedHits.forEach((h) => {
                const padExtra = swapAnim ? swapAnim.pulse * 7 : 0;
                const rx = h.x0 - 5 - padExtra;
                const ry = h.y0 - 3 - padExtra * 0.5;
                const rw = (h.x1 - h.x0) + 10 + padExtra * 2;
                const rh = (h.y1 - h.y0) + 6 + padExtra;
                ctx.fillStyle = pal.accentSoft;
                ctx.fillRect(rx, ry, rw, rh);
                ctx.strokeStyle = pal.accentHalo;
                ctx.lineWidth = swapAnim ? 6 + swapAnim.pulse * 4 : 5;
                ctx.strokeRect(rx, ry, rw, rh);
                ctx.strokeStyle = pal.accent;
                ctx.lineWidth = 2;
                ctx.strokeRect(rx, ry, rw, rh);
            });
        } else if (appState.selectedSectionCode) {
            const secLayout = positioned.find((p) => {
                const code = p.comp.sectionLabel || p.comp.map((j) => j.code).join(',');
                return code === appState.selectedSectionCode;
            });
            if (secLayout) {
                ctx.fillStyle = pal.accentSoft;
                ctx.fillRect(secLayout.boxX, secLayout.boxY, secLayout.boxW, secLayout.boxH);
                ctx.strokeStyle = pal.accent;
                ctx.lineWidth = 2;
                ctx.strokeRect(secLayout.boxX - 2, secLayout.boxY - 2, secLayout.boxW + 4, secLayout.boxH + 4);
            }
        }
    } else if (appState.selectedSectionCode) {
        const secLayout = positioned.find((p) => {
            const code = p.comp.sectionLabel || p.comp.map((j) => j.code).join(',');
            return code === appState.selectedSectionCode;
        });
        if (secLayout) {
            ctx.fillStyle = pal.accentSoft;
            ctx.fillRect(secLayout.boxX, secLayout.boxY, secLayout.boxW, secLayout.boxH);
            ctx.strokeStyle = pal.accent;
            ctx.lineWidth = 2.5;
            ctx.strokeRect(secLayout.boxX - 2, secLayout.boxY - 2, secLayout.boxW + 4, secLayout.boxH + 4);
        }
    }
    ctx.restore();
}

function renderDiagram(isExport = false) {
    const dpr = appState.canvasDpr || Math.max(window.devicePixelRatio || 1, 2);
    const width = canvas.width / dpr;
    const height = canvas.height / dpr;

    const { jointsList, jointCodes, clusters } = parseTableModel();

    // Measure and compute layout BEFORE applying zoom transform so text metrics stay 100% zoom-invariant
    const { positioned } = jointsList.length > 0 ? buildClusterGridLayout(clusters) : { positioned: [] };
    const pal = getCanvasThemePalette();

    ctx.save();
    ctx.scale(dpr, dpr);

    // Background (live canvas theme, or white when forceWhiteCanvas is active)
    ctx.fillStyle = pal.bg;
    ctx.fillRect(0, 0, width, height);

    // Subtle CAD / Cutting Mat / Blueprint Grid
    const showGrid = !isExport && appState.showGrid;
    if (showGrid) {
        drawGrid(width, height);
    }

    if (jointsList.length === 0) {
        appState.findMatches = [];
        appState.hitTargets = [];
        appState.cctHoverTargets = [];
        updateFindCounterUI();
        ctx.restore();
        return;
    }

    // Apply Camera Transform (snapped to integer pixels for crisp strokes & text)
    ctx.translate(Math.round(width / 2 + appState.panX), Math.round(height / 2 + appState.panY));
    ctx.scale(appState.zoom, appState.zoom);

    const showDoubleBox = clusters.length > 1;
    const searchableItems = [];
    const hitTargets = [];
    const cctHoverTargets = [];

    positioned.forEach((layout) => {
        renderClusterToCanvas(
            layout,
            showDoubleBox,
            jointCodes,
            !isExport ? (item) => searchableItems.push(item) : null,
            !isExport ? (hit) => hitTargets.push(hit) : null,
            !isExport ? (hoverItem) => cctHoverTargets.push(hoverItem) : null
        );
    });

    if (!isExport) {
        appState.hitTargets = hitTargets;
        appState.cctHoverTargets = cctHoverTargets;
        drawCanvasSelectionOverlay(positioned, hitTargets);

        const q = (appState.findQuery || '').trim().toLowerCase();
        if (q) {
            appState.findMatches = searchableItems.filter((it) => it.text.toLowerCase().includes(q));
            if (appState.findMatches.length === 0) {
                appState.findIndex = -1;
            } else if (appState.findIndex < 0 || appState.findIndex >= appState.findMatches.length) {
                appState.findIndex = 0;
            }
            drawSearchMatchOverlays(appState.findMatches, appState.findIndex);
        } else {
            appState.findMatches = [];
            appState.findIndex = -1;
        }
        updateFindCounterUI();
    }

    ctx.restore();
}

function drawRoundedRectPath(x, y, w, h, r = 5) {
    const rad = Math.max(0, Math.min(r, w / 2, h / 2));
    ctx.beginPath();
    ctx.moveTo(x + rad, y);
    ctx.lineTo(x + w - rad, y);
    ctx.quadraticCurveTo(x + w, y, x + w, y + rad);
    ctx.lineTo(x + w, y + h - rad);
    ctx.quadraticCurveTo(x + w, y + h, x + w - rad, y + h);
    ctx.lineTo(x + rad, y + h);
    ctx.quadraticCurveTo(x, y + h, x, y + h - rad);
    ctx.lineTo(x, y + rad);
    ctx.quadraticCurveTo(x, y, x + rad, y);
    ctx.closePath();
}

function drawCompletedCctBackdrop(x, y, w, h, badgeSide = 'right') {
    const pal = getCanvasThemePalette();
    const comp = pal.completed || THEME_CANVAS_PALETTES.white.completed;
    const bx = x - 3.5;
    const by = y - 2;
    const bw = w + 7;
    const bh = h + 4;

    ctx.save();
    // Soft outer halo so marked CCT immediately pops on canvas
    if (comp.boxOuterGlow) {
        drawRoundedRectPath(bx - 3.5, by - 3.5, bw + 7, bh + 7, 8);
        ctx.fillStyle = comp.boxOuterGlow;
        ctx.fill();
    }

    // Vibrant green highlighter box UNDER label text
    drawRoundedRectPath(bx, by, bw, bh, 5.5);
    ctx.fillStyle = comp.boxBg;
    ctx.fill();
    ctx.lineWidth = 2.2;
    ctx.strokeStyle = comp.boxBorder;
    ctx.stroke();

    // Accent strip along outer edge for quick scanning
    if (comp.boxAccent) {
        const stripW = 3.5;
        const stripX = badgeSide === 'left' ? bx + 1.5 : (bx + bw - stripW - 1.5);
        drawRoundedRectPath(stripX, by + 2.5, stripW, Math.max(4, bh - 5), 2);
        ctx.fillStyle = comp.boxAccent;
        ctx.fill();
    }
    ctx.restore();
}

function drawCctCheckBadge(cx, cy, radius = 10.5, isCompleted = false, overBadge = false) {
    const pal = getCanvasThemePalette();
    const comp = pal.completed || THEME_CANVAS_PALETTES.white.completed;
    ctx.save();

    if (isCompleted) {
        ctx.beginPath();
        ctx.arc(cx, cy, radius + (overBadge ? 4.5 : 3), 0, Math.PI * 2);
        ctx.fillStyle = comp.badgeHalo || 'rgba(22, 163, 74, 0.30)';
        ctx.fill();

        ctx.beginPath();
        ctx.arc(cx, cy, radius, 0, Math.PI * 2);
        ctx.fillStyle = comp.badgeFill;
        ctx.fill();
        ctx.lineWidth = overBadge ? 2.8 : 2.4;
        ctx.strokeStyle = comp.badgeStroke;
        ctx.stroke();

        ctx.beginPath();
        ctx.moveTo(cx - radius * 0.44, cy + radius * 0.04);
        ctx.lineTo(cx - radius * 0.08, cy + radius * 0.40);
        ctx.lineTo(cx + radius * 0.48, cy - radius * 0.34);
        ctx.lineCap = 'round';
        ctx.lineJoin = 'round';
        ctx.lineWidth = 2.6;
        ctx.strokeStyle = comp.badgeCheck;
        ctx.stroke();
    } else {
        ctx.beginPath();
        ctx.arc(cx, cy, radius, 0, Math.PI * 2);
        ctx.fillStyle = overBadge ? comp.badgeFill : comp.ghostFill;
        ctx.fill();
        ctx.lineWidth = overBadge ? 2.1 : 1.35;
        ctx.strokeStyle = overBadge ? comp.badgeStroke : comp.ghostStroke;
        ctx.stroke();

        ctx.beginPath();
        ctx.moveTo(cx - radius * 0.44, cy + radius * 0.04);
        ctx.lineTo(cx - radius * 0.08, cy + radius * 0.40);
        ctx.lineTo(cx + radius * 0.48, cy - radius * 0.34);
        ctx.lineCap = 'round';
        ctx.lineJoin = 'round';
        ctx.lineWidth = overBadge ? 2.2 : 1.65;
        ctx.strokeStyle = overBadge ? comp.badgeCheck : comp.ghostCheck;
        ctx.stroke();
    }

    ctx.restore();
}

function renderCctLabelWithCompletion({ row, side, boxX, boxY, boxW, boxH, isExport, collectCctHover, drawContentFn }) {
    const isCompleted = Boolean(row?.completed);
    const rowId = row?.id || null;
    const isHovered = !isExport && Boolean(
        rowId &&
        appState.hoveredCctTarget &&
        appState.hoveredCctTarget.rowId === rowId &&
        appState.hoveredCctTarget.side === side
    );
    const overBadge = Boolean(isHovered && appState.hoveredCctTarget?.overBadge);

    const badgeSide = (side === 'left' || side === 'mid-left' || side === 'loop-left' || side === 'bridge-left')
        ? 'left'
        : 'right';
    const badgeR = 10.5;
    const badgeX = badgeSide === 'left' ? (boxX - 16) : (boxX + boxW + 16);
    const badgeY = boxY + boxH / 2;

    // Layer 1 (UNDER text): Prominent green highlight box when marked complete
    if (isCompleted) {
        drawCompletedCctBackdrop(boxX, boxY, boxW, boxH, badgeSide);
    }

    // Layer 2: CCT label text tokens
    if (typeof drawContentFn === 'function') {
        drawContentFn();
    }

    // Layer 3: Checkmark circle badge (solid white/green when complete, or faint button on hover)
    if (isCompleted || isHovered) {
        drawCctCheckBadge(badgeX, badgeY, badgeR, isCompleted, overBadge);
    }

    // Register interactive hover & badge bounds on live canvas
    if (!isExport && typeof collectCctHover === 'function' && rowId) {
        collectCctHover({
            rowId,
            side,
            boxX,
            boxY,
            boxW,
            boxH,
            badgeX,
            badgeY,
            badgeR: 12,
            hoverX0: Math.min(boxX - 4, badgeX - 14) - 2,
            hoverY0: Math.min(boxY - 3, badgeY - 14) - 2,
            hoverX1: Math.max(boxX + boxW + 4, badgeX + 14) + 2,
            hoverY1: Math.max(boxY + boxH + 3, badgeY + 14) + 2
        });
    }
}

function drawDoubleLineBox(x, y, w, h, titleLabel) {
    const gap = 5;
    const pal = getCanvasThemePalette();

    ctx.save();
    // Outer solid border
    ctx.strokeStyle = pal.boxBorder;
    ctx.lineWidth = 1.8;
    ctx.strokeRect(x, y, w, h);

    // Inner double-line border
    ctx.lineWidth = 1.1;
    ctx.strokeRect(x + gap, y + gap, w - gap * 2, h - gap * 2);

    // Section Header Tag on Top-Left of Double-Lined Box
    if (titleLabel) {
        ctx.font = '700 10px "Inter", -apple-system, BlinkMacSystemFont, sans-serif';
        const textW = ctx.measureText(titleLabel).width;
        const tagW = textW + 16;
        const tagH = 19;

        ctx.fillStyle = pal.tagBg;
        ctx.fillRect(x + gap, y + gap, tagW, tagH);

        ctx.fillStyle = pal.tagText;
        ctx.textAlign = 'left';
        ctx.textBaseline = 'middle';
        ctx.fillText(titleLabel, x + gap + 8, y + gap + tagH / 2 + 0.5);
    }
    ctx.restore();
}

/**
 * Draws a Middle Stripping wire as a 100% straight point-to-point line
 * (no diagonal bends) with proportional left/right lengths.
 * When isPrimaryOnCenter is true, the Joint Center rectangle sits directly on the splice cut.
 */
function drawMiddleStripBranch(jointX, branchY, row, isPrimaryOnCenter = true, jointBoxW = 56, collectCctHover = null, isExport = false) {
    const pal = getCanvasThemePalette();
    const { leftSpan, rightSpan, leftLen, rightLen } = getMidStripVisualSpans(row);
    const { leftDisplayLines, rightDisplayLines } = parseMidStripLengths(row);
    const leftEndX = jointX - leftSpan;
    const rightEndX = jointX + rightSpan;
    const halfBoxW = jointBoxW / 2;

    ctx.save();

    // 1. Straight horizontal point-to-point wire (NEVER bent), rendered in Wire Color
    drawColoredWirePath([[leftEndX, branchY], [rightEndX, branchY]], row.wireColor, 2.4);

    // 2. Insulation mid-strip cut indicators
    if (isPrimaryOnCenter) {
        const cutOffset = halfBoxW + 5;
        ctx.beginPath();
        ctx.lineWidth = 1.5;
        ctx.strokeStyle = pal.crossInk;
        ctx.moveTo(jointX - cutOffset, branchY - 6);
        ctx.lineTo(jointX - cutOffset, branchY + 6);
        ctx.moveTo(jointX + cutOffset, branchY - 6);
        ctx.lineTo(jointX + cutOffset, branchY + 6);
        ctx.stroke();
    } else {
        ctx.beginPath();
        ctx.lineWidth = 1.4;
        ctx.strokeStyle = pal.crossInk;
        ctx.moveTo(jointX - 12, branchY - 5);
        ctx.lineTo(jointX - 12, branchY + 5);
        ctx.moveTo(jointX + 12, branchY - 5);
        ctx.lineTo(jointX + 12, branchY + 5);
        ctx.stroke();

        ctx.beginPath();
        ctx.arc(jointX, branchY, 4.2, 0, Math.PI * 2);
        ctx.fillStyle = pal.ink;
        ctx.fill();
    }

    // 3. Proportional segment length labels (e.g., L=300 on left span, L=700 on right span)
    if (leftLen !== null && rightLen !== null) {
        const leftMidX = isPrimaryOnCenter
            ? (leftEndX + (jointX - halfBoxW)) / 2
            : (leftEndX + jointX) / 2;
        const rightMidX = isPrimaryOnCenter
            ? ((jointX + halfBoxW) + rightEndX) / 2
            : (jointX + rightEndX) / 2;

        ctx.font = '700 10px "Inter", -apple-system, BlinkMacSystemFont, sans-serif';
        ctx.fillStyle = (pal.tokens && pal.tokens.length) || pal.crossInk;
        ctx.textAlign = 'center';
        ctx.textBaseline = 'top';
        ctx.fillText(`L=${leftLen}`, leftMidX, branchY + 7);
        ctx.fillText(`L=${rightLen}`, rightMidX, branchY + 7);
    }

    ctx.restore();

    // 4. Left Point Circle (From)
    if (row.from) {
        drawPointCircle(leftEndX + 14, branchY - 15, row.from);
    }

    // 5. Right Point Circle (To)
    if (row.to) {
        drawPointCircle(rightEndX - 14, branchY - 15, row.to);
    }

    // 6. Left side (TERM-F) spec + [MID-STRIP] tag with completion backdrop + badge
    const branchFont = '500 12px "Inter", -apple-system, BlinkMacSystemFont, sans-serif';
    const tagFont = '700 9px "Inter", -apple-system, BlinkMacSystemFont, sans-serif';
    const leftTextX = leftEndX - 18;
    const leftLineCount = leftDisplayLines.length + 1;
    const leftTotalH = leftLineCount * 14;
    const leftStartY = branchY - leftTotalH / 2 + 7;
    const leftBoxW = Math.max(
        28,
        measureTextWidthPx('[MID-STRIP]', tagFont),
        measureTextWidthPx(leftDisplayLines, branchFont)
    ) + 8;
    const leftBoxX = leftTextX - leftBoxW + 4;
    const leftBoxY = branchY - leftTotalH / 2 - 3;
    const leftBoxH = leftTotalH + 6;

    renderCctLabelWithCompletion({
        row,
        side: 'mid-left',
        boxX: leftBoxX,
        boxY: leftBoxY,
        boxW: leftBoxW,
        boxH: leftBoxH,
        isExport,
        collectCctHover,
        drawContentFn: () => {
            ctx.save();
            ctx.font = tagFont;
            ctx.fillStyle = (pal.tokens && pal.tokens.midTag) || pal.crossInk;
            ctx.textAlign = 'right';
            ctx.textBaseline = 'middle';
            ctx.fillText('[MID-STRIP]', leftTextX, leftStartY);

            const leftTokenLines = tokenizeCanvasLines(leftDisplayLines, row, { side: 'F' });
            leftTokenLines.forEach((toks, i) => {
                drawColoredTextTokensLine(toks, leftTextX, leftStartY + (i + 1) * 14, 'right', 12, pal, '500');
            });
            ctx.restore();
        }
    });

    // 7. Right side (TERM-R) spec if provided
    if (rightDisplayLines.length > 0) {
        const rightTextX = rightEndX + 18;
        const rightTotalH = rightDisplayLines.length * 14;
        const rightStartY = branchY - rightTotalH / 2 + 7;
        const rightBoxW = Math.max(24, measureTextWidthPx(rightDisplayLines, branchFont)) + 8;
        const rightBoxX = rightTextX - 4;
        const rightBoxY = branchY - rightTotalH / 2 - 3;
        const rightBoxH = rightTotalH + 6;

        renderCctLabelWithCompletion({
            row,
            side: 'mid-right',
            boxX: rightBoxX,
            boxY: rightBoxY,
            boxW: rightBoxW,
            boxH: rightBoxH,
            isExport,
            collectCctHover,
            drawContentFn: () => {
                const rightTokenLines = tokenizeCanvasLines(rightDisplayLines, row, { side: 'R' });
                rightTokenLines.forEach((toks, i) => {
                    drawColoredTextTokensLine(toks, rightTextX, rightStartY + i * 14, 'left', 12, pal, '500');
                });
            }
        });
    }
}

function drawLeftBranch(jointEdgeX, jointY, branchY, row, jointCodes, collectCctHover = null, isExport = false) {
    const pal = getCanvasThemePalette();
    const anim = getRowSwapAnimState(row?.id);
    const slideShift = anim ? Math.round(anim.slideFactor * 88) : 0;
    const kneeX = jointEdgeX - 65 + Math.round(slideShift * 0.45);
    const endX = jointEdgeX - 160 + slideShift;
    const wirePts = Math.abs(branchY - jointY) < 0.5
        ? [[jointEdgeX, jointY], [endX, jointY]]
        : [[jointEdgeX, jointY], [kneeX, branchY], [endX, branchY]];

    ctx.save();
    if (anim) {
        ctx.globalAlpha = 0.45 + 0.55 * anim.ease;
    }

    drawColoredWirePath(wirePts, row.wireColor, anim ? 2.8 : 2.2);

    const pointLabel = (row.from && (!jointCodes.has(row.from) || row.isCrossSection)) ? row.from : '';
    if (pointLabel) {
        drawPointCircle(endX + 14, branchY - 15, pointLabel);
    }

    const leftText = (row.termF || '').trim();
    const textX = endX - 18;
    if (leftText) {
        const lines = leftText.split('\n');
        const totalHeight = lines.length * 15;
        const startTextY = branchY - totalHeight / 2 + 7;
        const txtW = Math.max(24, measureTextWidthPx(lines, '500 12px "Inter", -apple-system, BlinkMacSystemFont, sans-serif'));
        const boxW = txtW + 8;
        const boxX = textX - boxW + 4;
        const boxY = branchY - totalHeight / 2 - 3;
        const boxH = totalHeight + 6;
        const tokenLines = tokenizeCanvasLines(lines, row, { side: 'F', isCrossSection: row.isCrossSection });

        renderCctLabelWithCompletion({
            row,
            side: 'left',
            boxX,
            boxY,
            boxW,
            boxH,
            isExport,
            collectCctHover,
            drawContentFn: () => {
                tokenLines.forEach((toks, i) => {
                    drawColoredTextTokensLine(toks, textX, startTextY + i * 15, 'right', 12, pal, '500');
                });
            }
        });
    } else if (row?.id) {
        renderCctLabelWithCompletion({
            row,
            side: 'left',
            boxX: endX - 54,
            boxY: branchY - 12,
            boxW: 38,
            boxH: 24,
            isExport,
            collectCctHover,
            drawContentFn: null
        });
    }
    ctx.restore();
}

function drawRightBranch(jointEdgeX, jointY, branchY, row, jointCodes, collectCctHover = null, isExport = false) {
    const pal = getCanvasThemePalette();
    const anim = getRowSwapAnimState(row?.id);
    const slideShift = anim ? Math.round(anim.slideFactor * 88) : 0;
    const kneeX = jointEdgeX + 65 - Math.round(slideShift * 0.45);
    const endX = jointEdgeX + 160 - slideShift;
    const wirePts = Math.abs(branchY - jointY) < 0.5
        ? [[jointEdgeX, jointY], [endX, jointY]]
        : [[jointEdgeX, jointY], [kneeX, branchY], [endX, branchY]];

    ctx.save();
    if (anim) {
        ctx.globalAlpha = 0.45 + 0.55 * anim.ease;
    }

    drawColoredWirePath(wirePts, row.wireColor, anim ? 2.8 : 2.2);

    const pointLabel = (row.to && (!jointCodes.has(row.to) || row.isCrossSection)) ? row.to : '';
    if (pointLabel) {
        drawPointCircle(endX - 14, branchY - 15, pointLabel);
    }

    const rightText = (row.termR || '').trim();
    const textX = endX + 18;
    if (rightText) {
        const lines = rightText.split('\n');
        const totalHeight = lines.length * 15;
        const startTextY = branchY - totalHeight / 2 + 7;
        const txtW = Math.max(24, measureTextWidthPx(lines, '500 12px "Inter", -apple-system, BlinkMacSystemFont, sans-serif'));
        const boxW = txtW + 8;
        const boxX = textX - 4;
        const boxY = branchY - totalHeight / 2 - 3;
        const boxH = totalHeight + 6;
        const tokenLines = tokenizeCanvasLines(lines, row, { side: 'R', isCrossSection: row.isCrossSection });

        renderCctLabelWithCompletion({
            row,
            side: 'right',
            boxX,
            boxY,
            boxW,
            boxH,
            isExport,
            collectCctHover,
            drawContentFn: () => {
                tokenLines.forEach((toks, i) => {
                    drawColoredTextTokensLine(toks, textX, startTextY + i * 15, 'left', 12, pal, '500');
                });
            }
        });
    } else if (row?.id) {
        renderCctLabelWithCompletion({
            row,
            side: 'right',
            boxX: endX + 16,
            boxY: branchY - 12,
            boxW: 38,
            boxH: 24,
            isExport,
            collectCctHover,
            drawContentFn: null
        });
    }
    ctx.restore();
}

function drawSelfLoopBranch(jointEdgeX, jointY, loopY, loopRow, side = 'right', collectCctHover = null, isExport = false) {
    const pal = getCanvasThemePalette();
    const geom = buildSelfLoopPoints(jointEdgeX, jointY, loopY, side);
    drawColoredWirePath(geom.pts, loopRow.wireColor, 2.2);

    // Subtle return arrowhead on the lower return leg pointing back into the joint terminal
    const retMidX = (geom.kneeX + geom.tipX) / 2;
    const retY = loopY + geom.loopR;
    const backDir = -geom.dir;
    ctx.save();
    ctx.beginPath();
    ctx.moveTo(retMidX + backDir * 4.5, retY);
    ctx.lineTo(retMidX - backDir * 3.5, retY - 4);
    ctx.lineTo(retMidX - backDir * 3.5, retY + 4);
    ctx.closePath();
    ctx.fillStyle = (pal.tokens && pal.tokens.loopTag) || pal.loopInk;
    ctx.fill();

    // Spec text with compact [LOOP] tag outside the U-turn
    const rawSpec = (loopRow.loopSpec || '').trim();
    const specLines = rawSpec ? rawSpec.split('\n').filter((l) => l.trim()) : [];
    const totalLines = specLines.length + 1;
    const totalH = totalLines * 14;
    const startY = loopY - totalH / 2 + 7;
    const textX = geom.tipX + geom.dir * (geom.loopR + 14);
    const align = side === 'left' ? 'right' : 'left';
    const tagFont = '700 9px "Inter", -apple-system, BlinkMacSystemFont, sans-serif';
    const branchFont = '500 12px "Inter", -apple-system, BlinkMacSystemFont, sans-serif';
    const txtW = Math.max(
        28,
        measureTextWidthPx('[LOOP]', tagFont),
        measureTextWidthPx(specLines, branchFont)
    );
    const boxW = txtW + 8;
    const boxX = side === 'left' ? (textX - boxW + 4) : (textX - 4);
    const boxY = loopY - totalH / 2 - 3;
    const boxH = totalH + 6;
    const hoverSide = side === 'left' ? 'loop-left' : 'loop-right';
    const tokenLines = tokenizeCanvasLines(specLines, loopRow, { side: 'loop' });

    renderCctLabelWithCompletion({
        row: loopRow,
        side: hoverSide,
        boxX,
        boxY,
        boxW,
        boxH,
        isExport,
        collectCctHover,
        drawContentFn: () => {
            ctx.textAlign = align;
            ctx.textBaseline = 'middle';
            ctx.font = tagFont;
            ctx.fillStyle = (pal.tokens && pal.tokens.loopTag) || pal.loopInk;
            ctx.fillText('[LOOP]', textX, startY);

            tokenLines.forEach((toks, i) => {
                drawColoredTextTokensLine(toks, textX, startY + (i + 1) * 14, align, 12, pal, '500');
            });
        }
    });
    ctx.restore();

    return geom;
}

function drawPointCircle(x, y, label) {
    const pal = getCanvasThemePalette();
    const radius = label.length > 3 ? 14 : (label.length > 2 ? 12 : 10);
    ctx.beginPath();
    ctx.arc(x, y, radius, 0, Math.PI * 2);
    ctx.fillStyle = pal.nodeFill;
    ctx.fill();
    ctx.lineWidth = 1.5;
    ctx.strokeStyle = pal.boxBorder;
    ctx.stroke();

    ctx.font = '700 10px "Inter", -apple-system, BlinkMacSystemFont, sans-serif';
    ctx.fillStyle = pal.ink;
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(label, x, y + 0.5);
}

function drawGrid(width, height) {
    const pal = getCanvasThemePalette();
    const minorStep = 20;
    const majorStep = 100;

    ctx.save();
    // Minor Grid
    ctx.strokeStyle = pal.gridMinor;
    ctx.lineWidth = 1;
    for (let x = 0.5; x <= width; x += minorStep) {
        ctx.beginPath();
        ctx.moveTo(x, 0);
        ctx.lineTo(x, height);
        ctx.stroke();
    }
    for (let y = 0.5; y <= height; y += minorStep) {
        ctx.beginPath();
        ctx.moveTo(0, y);
        ctx.lineTo(width, y);
        ctx.stroke();
    }

    // Major Grid
    ctx.strokeStyle = pal.gridMajor;
    ctx.lineWidth = 1;
    for (let x = 0.5; x <= width; x += majorStep) {
        ctx.beginPath();
        ctx.moveTo(x, 0);
        ctx.lineTo(x, height);
        ctx.stroke();
    }
    for (let y = 0.5; y <= height; y += majorStep) {
        ctx.beginPath();
        ctx.moveTo(0, y);
        ctx.lineTo(width, y);
        ctx.stroke();
    }

    // Cutting Mat / Blueprint crosshair ticks at major intersections
    if (pal.gridTick) {
        ctx.strokeStyle = pal.gridTick;
        ctx.lineWidth = 1.2;
        for (let x = 0.5; x <= width; x += majorStep) {
            for (let y = 0.5; y <= height; y += majorStep) {
                ctx.beginPath();
                ctx.moveTo(x - 4, y);
                ctx.lineTo(x + 4, y);
                ctx.moveTo(x, y - 4);
                ctx.lineTo(x, y + 4);
                ctx.stroke();
            }
        }
    }
    ctx.restore();
}

function drawSharedLeftBranch(targets, kneeX, endX, branchY, row, jointCodes, collectCctHover = null, isExport = false) {
    const pal = getCanvasThemePalette();
    const anim = !isExport ? getRowSwapAnimState(row?.id) : null;
    const slideShift = anim ? Math.round(anim.slideFactor * 84) : 0;
    const animKneeX = kneeX + Math.round(slideShift * 0.45);
    const animEndX = endX + slideShift;

    ctx.save();
    if (anim) {
        ctx.globalAlpha = 0.45 + 0.55 * anim.ease;
    }
    drawColoredWirePath([[animEndX, branchY], [animKneeX, branchY]], row.wireColor, anim ? 2.8 : 2.2);
    targets.forEach((t) => {
        drawColoredWirePath([[animKneeX, branchY], [t.x, t.y]], row.wireColor, anim ? 2.8 : 2.2);
    });

    const pointLabel = (row.from && !jointCodes.has(row.from)) ? row.from : '';
    if (pointLabel) {
        drawPointCircle(animEndX + 14, branchY - 15, pointLabel);
    }

    const leftText = (row.termF || '').trim();
    const textX = animEndX - 18;
    if (leftText) {
        const lines = leftText.split('\n');
        const totalHeight = lines.length * 15;
        const startTextY = branchY - totalHeight / 2 + 7;
        const txtW = Math.max(24, measureTextWidthPx(lines, '500 12px "Inter", -apple-system, BlinkMacSystemFont, sans-serif'));
        const boxW = txtW + 8;
        const boxX = textX - boxW + 4;
        const boxY = branchY - totalHeight / 2 - 3;
        const boxH = totalHeight + 6;
        const tokenLines = tokenizeCanvasLines(lines, row, { side: 'F' });

        renderCctLabelWithCompletion({
            row,
            side: 'left',
            boxX,
            boxY,
            boxW,
            boxH,
            isExport,
            collectCctHover,
            drawContentFn: () => {
                tokenLines.forEach((toks, i) => {
                    drawColoredTextTokensLine(toks, textX, startTextY + i * 15, 'right', 12, pal, '500');
                });
            }
        });
    } else if (row?.id) {
        renderCctLabelWithCompletion({
            row,
            side: 'left',
            boxX: animEndX - 54,
            boxY: branchY - 12,
            boxW: 38,
            boxH: 24,
            isExport,
            collectCctHover,
            drawContentFn: null
        });
    }
    ctx.restore();
}

function drawSharedRightBranch(sources, kneeX, endX, branchY, row, jointCodes, collectCctHover = null, isExport = false) {
    const pal = getCanvasThemePalette();
    const anim = !isExport ? getRowSwapAnimState(row?.id) : null;
    const slideShift = anim ? Math.round(anim.slideFactor * 84) : 0;
    const animKneeX = kneeX - Math.round(slideShift * 0.45);
    const animEndX = endX - slideShift;

    ctx.save();
    if (anim) {
        ctx.globalAlpha = 0.45 + 0.55 * anim.ease;
    }
    drawColoredWirePath([[animKneeX, branchY], [animEndX, branchY]], row.wireColor, anim ? 2.8 : 2.2);
    sources.forEach((s) => {
        drawColoredWirePath([[s.x, s.y], [animKneeX, branchY]], row.wireColor, anim ? 2.8 : 2.2);
    });

    const pointLabel = (row.to && !jointCodes.has(row.to)) ? row.to : '';
    if (pointLabel) {
        drawPointCircle(animEndX - 14, branchY - 15, pointLabel);
    }

    const rightText = (row.termR || '').trim();
    const textX = animEndX + 18;
    if (rightText) {
        const lines = rightText.split('\n');
        const totalHeight = lines.length * 15;
        const startTextY = branchY - totalHeight / 2 + 7;
        const txtW = Math.max(24, measureTextWidthPx(lines, '500 12px "Inter", -apple-system, BlinkMacSystemFont, sans-serif'));
        const boxW = txtW + 8;
        const boxX = textX - 4;
        const boxY = branchY - totalHeight / 2 - 3;
        const boxH = totalHeight + 6;
        const tokenLines = tokenizeCanvasLines(lines, row, { side: 'R' });

        renderCctLabelWithCompletion({
            row,
            side: 'right',
            boxX,
            boxY,
            boxW,
            boxH,
            isExport,
            collectCctHover,
            drawContentFn: () => {
                tokenLines.forEach((toks, i) => {
                    drawColoredTextTokensLine(toks, textX, startTextY + i * 15, 'left', 12, pal, '500');
                });
            }
        });
    } else if (row?.id) {
        renderCctLabelWithCompletion({
            row,
            side: 'right',
            boxX: animEndX + 16,
            boxY: branchY - 12,
            boxW: 38,
            boxH: 24,
            isExport,
            collectCctHover,
            drawContentFn: null
        });
    }
    ctx.restore();
}

function drawJointNode(x, y, joint, customBoxW, customBoxH = 22) {
    const pal = getCanvasThemePalette();
    const boxW = customBoxW || getJointBoxWidth(joint);
    const boxH = customBoxH || 22;

    ctx.save();

    // Joint Circle Badge above box (e.g., J43, J4, J1)
    const circleY = y - (boxH / 2 + 13);
    const radius = joint.code.length > 2 ? 13 : 11;
    ctx.beginPath();
    ctx.arc(x, circleY, radius, 0, Math.PI * 2);
    ctx.fillStyle = pal.nodeFill;
    ctx.fill();
    ctx.lineWidth = 1.6;
    ctx.strokeStyle = pal.boxBorder;
    ctx.stroke();

    ctx.font = '700 10px "Inter", -apple-system, BlinkMacSystemFont, sans-serif';
    ctx.fillStyle = pal.ink;
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(joint.code, x, circleY + 0.5);

    // Joint Terminal Rectangle Box (e.g., B-14, B1, 553800)
    ctx.fillStyle = pal.nodeFill;
    ctx.fillRect(x - boxW / 2, y - boxH / 2, boxW, boxH);
    ctx.lineWidth = 2.2;
    ctx.strokeStyle = pal.boxBorder;
    ctx.strokeRect(x - boxW / 2, y - boxH / 2, boxW, boxH);

    ctx.font = '700 11px "Inter", -apple-system, BlinkMacSystemFont, sans-serif';
    ctx.fillStyle = (pal.tokens && pal.tokens.term) || pal.ink;
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(joint.terminal || 'B1', x, y + 0.5);

    // Protection / Sleeve / Accessory Spec below box (e.g., ES2000-3, ACC) with distinct semantic token colors
    if (joint.spec) {
        const specLines = joint.spec.split('\n').filter((l) => l.trim());
        const specTokenLines = tokenizeCanvasLines(specLines, { meta: joint.meta || null }, { side: 'jointSpec' });
        specTokenLines.forEach((toks, idx) => {
            drawColoredTextTokensLine(toks, x, y + boxH / 2 + 10 + idx * 12, 'center', 9.5, pal, '500');
        });
    }

    ctx.restore();
}

// ==========================================
// FIND TEXT ON CANVAS & LOCATE SECTION
// ==========================================
function updateFindCounterUI() {
    const countEl = document.getElementById('canvasFindCount');
    if (!countEl) return;
    if (!appState.findQuery || appState.findMatches.length === 0) {
        countEl.textContent = appState.findQuery ? '0/0' : '0/0';
    } else {
        countEl.textContent = `${appState.findIndex + 1}/${appState.findMatches.length}`;
    }
}

function syncTableSearchHighlights() {
    const activeMatch = appState.findIndex >= 0 ? appState.findMatches[appState.findIndex] : null;
    const matchedRowIds = new Set(appState.findMatches.map((m) => m.rowId).filter(Boolean));
    const activeRowId = activeMatch?.rowId || null;

    document.querySelectorAll('#cctTableBody tr[data-row-id]').forEach((tr) => {
        const id = tr.dataset.rowId;
        tr.classList.toggle('is-search-match', matchedRowIds.has(id));
        tr.classList.toggle('is-search-active', Boolean(activeRowId && id === activeRowId));
    });
}

function setLeftTablePanelVisible(visible) {
    const workspaceMain = document.getElementById('workspaceMain');
    if (!workspaceMain) return;
    const isCurrentlyHidden = workspaceMain.classList.contains('is-panel-hidden');
    const shouldHide = !visible;
    if (isCurrentlyHidden === shouldHide) return;

    workspaceMain.classList.toggle('is-panel-hidden', shouldHide);
    const label = document.getElementById('togglePanelLabel');
    if (label) label.textContent = shouldHide ? 'Show Table' : 'Hide Table';
    const btnTogglePanel = document.getElementById('btnTogglePanel');
    const icon = btnTogglePanel?.querySelector('[data-lucide]');
    if (icon) {
        icon.setAttribute('data-lucide', shouldHide ? 'panel-left-open' : 'panel-left-close');
        if (typeof lucide !== 'undefined') lucide.createIcons();
    }
}

function showLeftTablePanel() {
    setLeftTablePanelVisible(true);
}

function toggleLeftTablePanel() {
    const workspaceMain = document.getElementById('workspaceMain');
    if (!workspaceMain) return;
    const isHidden = workspaceMain.classList.contains('is-panel-hidden');
    setLeftTablePanelVisible(isHidden);
    showToast(isHidden ? 'TABEL CCT DIBUKA (Ctrl+Q)' : 'TABEL CCT DITUTUP (Ctrl+Q)');
}

function syncTableSelectionHighlights(triggerPulse = false) {
    const selSec = appState.selectedSectionCode;
    const selRow = appState.selectedRowId;

    document.querySelectorAll('#cctTableBody tr.group-header-row').forEach((tr) => {
        const code = tr.dataset.groupCode;
        const isSectionSelected = Boolean(selSec && !selRow && code === selSec);
        const isParentOfSelectedRow = Boolean(selSec && selRow && code === selSec);

        tr.classList.toggle('is-canvas-selected', isSectionSelected);
        tr.classList.toggle('is-section-pointed', isParentOfSelectedRow);
        tr.classList.remove('is-pointer-pulse');
        if (triggerPulse && isSectionSelected) {
            void tr.offsetWidth;
            tr.classList.add('is-pointer-pulse');
        }
    });

    document.querySelectorAll('#cctTableBody tr[data-row-id]').forEach((tr) => {
        const isSelected = Boolean(selRow && tr.dataset.rowId === selRow);
        tr.classList.toggle('is-canvas-selected', isSelected);
        tr.classList.remove('is-pointer-pulse');
        if (triggerPulse && isSelected) {
            void tr.offsetWidth;
            tr.classList.add('is-pointer-pulse');
        }
    });
}

function screenToWorld(clientX, clientY) {
    const rect = canvasWrapper.getBoundingClientRect();
    const sx = clientX - rect.left;
    const sy = clientY - rect.top;
    const worldX = (sx - Math.round(rect.width / 2 + appState.panX)) / appState.zoom;
    const worldY = (sy - Math.round(rect.height / 2 + appState.panY)) / appState.zoom;
    return { worldX, worldY };
}

function findHitTargetAtClientPos(clientX, clientY) {
    if (!appState.hitTargets || appState.hitTargets.length === 0) return null;
    const { worldX, worldY } = screenToWorld(clientX, clientY);
    // Add slight tolerance in screen pixels converted to world units so clicking small labels when zoomed out is effortless
    const pad = Math.min(18, 6 / Math.max(0.15, appState.zoom));

    let best = null;
    let bestArea = Infinity;
    for (const h of appState.hitTargets) {
        if (worldX >= h.x0 - pad && worldX <= h.x1 + pad && worldY >= h.y0 - pad && worldY <= h.y1 + pad) {
            const area = Math.max(1, (h.x1 - h.x0) * (h.y1 - h.y0));
            if (!best || h.priority > best.priority || (h.priority === best.priority && area < bestArea)) {
                best = h;
                bestArea = area;
            }
        }
    }
    return best;
}

function selectFromCanvasHit(hit) {
    if (!hit) {
        if (appState.selectedSectionCode || appState.selectedRowId) {
            appState.selectedSectionCode = null;
            appState.selectedRowId = null;
            syncTableSelectionHighlights(false);
            renderDiagram();
        }
        return;
    }

    showLeftTablePanel();

    const sectionCode = hit.sectionCode || hit.jointCode;
    if (sectionCode && appState.collapsedGroups.has(sectionCode)) {
        appState.collapsedGroups.delete(sectionCode);
        renderTableRows();
        syncTableSearchHighlights();
    }

    if (hit.type === 'cct' && hit.rowId) {
        appState.selectedSectionCode = sectionCode;
        appState.selectedRowId = hit.rowId;
        renderDiagram();
        syncTableSelectionHighlights(true);

        const targetTr = document.querySelector(`#cctTableBody tr[data-row-id="${hit.rowId}"]`);
        targetTr?.scrollIntoView({ behavior: 'smooth', block: 'center' });
        showToast(`HIGHLIGHT CCT DI SECTION ${sectionCode}`);
    } else {
        appState.selectedSectionCode = sectionCode;
        appState.selectedRowId = null;
        renderDiagram();
        syncTableSelectionHighlights(true);

        const groupRows = document.querySelectorAll('#cctTableBody tr.group-header-row');
        let targetHeader = null;
        groupRows.forEach((tr) => {
            if (tr.dataset.groupCode === sectionCode) targetHeader = tr;
        });
        targetHeader?.scrollIntoView({ behavior: 'smooth', block: 'center' });
        showToast(`HIGHLIGHT SECTION ${sectionCode}`);
    }
}

function findCctHoverTargetAtClientPos(clientX, clientY) {
    if (!appState.cctHoverTargets || appState.cctHoverTargets.length === 0) return null;
    const { worldX, worldY } = screenToWorld(clientX, clientY);
    const pad = Math.min(12, 4 / Math.max(0.2, appState.zoom));
    const badgePad = Math.min(10, 4 / Math.max(0.2, appState.zoom));

    for (const h of appState.cctHoverTargets) {
        if (worldX >= h.hoverX0 - pad && worldX <= h.hoverX1 + pad && worldY >= h.hoverY0 - pad && worldY <= h.hoverY1 + pad) {
            const distBadge = Math.hypot(worldX - h.badgeX, worldY - h.badgeY);
            return {
                rowId: h.rowId,
                side: h.side,
                overBadge: distBadge <= (h.badgeR + badgePad)
            };
        }
    }
    return null;
}

function toggleRowCompleted(rowId) {
    if (!rowId) return false;
    const row = appState.rows.find((r) => r.id === rowId);
    if (!row) return false;
    row.completed = !row.completed;

    const tr = document.querySelector(`#cctTableBody tr[data-row-id="${rowId}"]`);
    if (tr) {
        tr.classList.toggle('is-cct-completed', Boolean(row.completed));
        const numCell = tr.querySelector('.td-row-num');
        if (numCell) {
            const origIdx = numCell.dataset.rowIndex || '';
            numCell.innerHTML = row.completed
                ? '<span class="cct-done-check" title="Complete">✓</span>'
                : origIdx;
        }
    }

    // Update section group header count pill ("N CCT · ✓ M") even if collapsed
    const { jointsList, jointCodes, clusters } = parseTableModel();
    const groups = getGroupedTableRows(jointsList, jointCodes, clusters);
    document.querySelectorAll('#cctTableBody tr.group-header-row').forEach((headerTr) => {
        const gCode = headerTr.dataset.groupCode;
        const grp = groups.find((g) => g.code === gCode);
        if (!grp) return;
        const pill = headerTr.querySelector('.group-count-pill');
        if (pill) {
            const doneInGroup = grp.rows.filter((r) => Boolean(r?.completed)).length;
            pill.textContent = doneInGroup > 0
                ? `${grp.rows.length} CCT · ✓ ${doneInGroup}`
                : `${grp.rows.length} CCT`;
        }
    });

    updateClearMarksUI();
    renderDiagram();
    saveWorkspaceToStorage();
    showToast(row.completed ? 'CCT DITANDAI COMPLETE (SETTING OK)' : 'TANDA COMPLETE DIHAPUS');
    return true;
}

function clearAllCompletedMarks() {
    const markedCount = (appState.rows || []).filter((r) => Boolean(r?.completed)).length;
    if (markedCount === 0) {
        showToast('BELUM ADA MARK COMPLETE');
        return 0;
    }
    appState.rows.forEach((r) => {
        if (r) r.completed = false;
    });
    appState.hoveredCctTarget = null;
    refreshUI();
    saveWorkspaceToStorage();
    showToast(`SEMUA MARK COMPLETE (${markedCount}) DIHAPUS`);
    return markedCount;
}

function handleCanvasClick(clientX, clientY) {
    const hoverTarget = findCctHoverTargetAtClientPos(clientX, clientY);
    if (hoverTarget && hoverTarget.overBadge) {
        toggleRowCompleted(hoverTarget.rowId);
        return;
    }
    const hit = findHitTargetAtClientPos(clientX, clientY);
    selectFromCanvasHit(hit);
}

function ensureWorldPointVisibleOnCanvas(worldX, worldY) {
    if (!canvasWrapper) return false;
    const rect = canvasWrapper.getBoundingClientRect();
    if (rect.width <= 0 || rect.height <= 0) return false;

    const sx = Math.round(rect.width / 2 + appState.panX) + worldX * appState.zoom;
    const sy = Math.round(rect.height / 2 + appState.panY) + worldY * appState.zoom;
    const margin = 64;
    const isVisible = sx >= margin && sx <= rect.width - margin && sy >= margin && sy <= rect.height - margin;

    if (!isVisible) {
        if (appState.zoom < 0.45) {
            appState.zoom = 0.75;
            syncZoomUI();
        }
        appState.panX = -worldX * appState.zoom;
        appState.panY = -worldY * appState.zoom;
        return true;
    }
    return false;
}

function selectRowFromTable(rowId, groupCode = null) {
    if (!rowId) return;
    appState.selectedRowId = rowId;
    appState.selectedSectionCode = groupCode || null;
    syncTableSelectionHighlights(false);
    renderDiagram();

    const hits = (appState.hitTargets || []).filter((h) =>
        (h.type === 'cct' && h.rowId === rowId) ||
        (h.centerRowId && h.centerRowId === rowId)
    );
    if (hits.length > 0) {
        let minX = Infinity;
        let maxX = -Infinity;
        let minY = Infinity;
        let maxY = -Infinity;
        hits.forEach((h) => {
            if (h.x0 < minX) minX = h.x0;
            if (h.x1 > maxX) maxX = h.x1;
            if (h.y0 < minY) minY = h.y0;
            if (h.y1 > maxY) maxY = h.y1;
        });
        if (ensureWorldPointVisibleOnCanvas((minX + maxX) / 2, (minY + maxY) / 2)) {
            renderDiagram();
        }
    }
}

function selectSectionFromTable(groupCode) {
    if (!groupCode) return;
    appState.selectedRowId = null;
    appState.selectedSectionCode = groupCode;
    syncTableSelectionHighlights(false);
    renderDiagram();

    const secHit = (appState.hitTargets || []).find((h) => h.sectionCode === groupCode && h.boxBounds);
    if (secHit?.boxBounds) {
        const { x, y, w, h } = secHit.boxBounds;
        if (ensureWorldPointVisibleOnCanvas(x + w / 2, y + h / 2)) {
            renderDiagram();
        }
    }
}

function focusMatchByIndex(idx) {
    if (appState.findMatches.length === 0) {
        syncTableSearchHighlights();
        return;
    }
    const len = appState.findMatches.length;
    appState.findIndex = ((idx % len) + len) % len;
    const match = appState.findMatches[appState.findIndex];

    appState.zoom = Math.max(appState.zoom, 0.85);
    appState.panX = -match.x * appState.zoom;
    appState.panY = -match.y * appState.zoom;

    syncZoomUI();

    if (match.jointCode && appState.collapsedGroups.has(match.jointCode)) {
        appState.collapsedGroups.delete(match.jointCode);
        renderTableRows();
        if (typeof lucide !== 'undefined') lucide.createIcons();
    }

    renderDiagram();
    syncTableSearchHighlights();

    if (match.rowId) {
        const targetTr = document.querySelector(`#cctTableBody tr[data-row-id="${match.rowId}"]`);
        targetTr?.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }
}

function runCanvasSearch(queryText, autoFocusFirst = true) {
    appState.findQuery = queryText.trim();
    appState.findIndex = 0;
    renderDiagram();
    if (autoFocusFirst && appState.findMatches.length > 0) {
        focusMatchByIndex(0);
    } else {
        syncTableSearchHighlights();
    }
}

function locateJointOnCanvas(jCode) {
    const { positioned } = buildClusterGridLayout(parseTableModel().clusters);
    for (const layout of positioned) {
        const cIdx = layout.colMetrics.findIndex((cm) => cm.stack.some((j) => j.code === jCode));
        if (cIdx !== -1) {
            const cm = layout.colMetrics[cIdx];
            const sIdx = cm.stack.findIndex((j) => j.code === jCode);
            const worldX = layout.boxX + layout.leftMargin + layout.colOffsets[cIdx];
            const worldY = layout.centerY + cm.yOffsets[sIdx];
            appState.zoom = Math.max(appState.zoom, 0.85);
            appState.panX = -worldX * appState.zoom;
            appState.panY = -worldY * appState.zoom;
            syncZoomUI();
            renderDiagram();
            showToast(`FOKUS KE SECTION ${jCode}`);
            return;
        }
    }
}

// ==========================================
// PER-SECTION EXPORTS (XLSX, PDF, PNG ZIP)
// ==========================================
function renderSingleClusterOffscreenCanvas(cluster, jointCodes, pageNum, totalPages) {
    const { positioned } = buildClusterGridLayout([cluster]);
    const layout = positioned[0];
    const padX = 48;
    const padTop = 52;
    const padBottom = 68;
    const dpr = 2;

    const logicalW = Math.max(820, Math.ceil(layout.boxW + padX * 2));
    const logicalH = Math.max(480, Math.ceil(layout.boxH + padTop + padBottom));

    const offCanvas = document.createElement('canvas');
    offCanvas.width = logicalW * dpr;
    offCanvas.height = logicalH * dpr;
    const offCtx = offCanvas.getContext('2d');

    const prevCtx = ctx;
    const prevForceWhite = appState.forceWhiteCanvas;
    ctx = offCtx;
    appState.forceWhiteCanvas = true;
    try {
        ctx.save();
        ctx.scale(dpr, dpr);

        // Clean white sheet + crisp engineering frame
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, logicalW, logicalH);
        ctx.strokeStyle = '#0f172a';
        ctx.lineWidth = 2;
        ctx.strokeRect(10, 10, logicalW - 20, logicalH - 20);

        // Shift layout centered cleanly inside page
        const centeredLayout = {
            ...layout,
            boxX: (logicalW - layout.boxW) / 2,
            boxY: padTop,
            centerY: padTop + (layout.centerY - layout.boxY)
        };
        renderClusterToCanvas(centeredLayout, true, jointCodes, null);

        ctx.restore();
    } finally {
        appState.forceWhiteCanvas = prevForceWhite;
        ctx = prevCtx;
    }

    return offCanvas;
}

function escapeXml(str) {
    return String(str ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&apos;');
}

function normalizeExcelHex(color, fallback = '0F172A') {
    const clean = String(color || '').trim().replace(/^#/, '').toUpperCase();
    if (/^[0-9A-F]{6}$/.test(clean)) return clean;
    if (/^[0-9A-F]{3}$/.test(clean)) {
        return clean.split('').map((c) => c + c).join('');
    }
    return fallback;
}

function createExcelDrawingBuilder() {
    const CELL_PX = 20;
    const EMU_PER_PX = 9525;
    let nextId = 2;
    const anchors = [];

    const toCellPos = (px) => {
        const clamped = Math.max(0, Number(px) || 0);
        const idx = Math.floor(clamped / CELL_PX);
        const off = Math.round((clamped - idx * CELL_PX) * EMU_PER_PX);
        return { idx, off };
    };

    const makeAnchorWrap = (x0, y0, x1, y1, bodyXml) => {
        const fromX = toCellPos(Math.min(x0, x1));
        const fromY = toCellPos(Math.min(y0, y1));
        const toX = toCellPos(Math.max(x0, x1));
        const toY = toCellPos(Math.max(y0, y1));
        return `<xdr:twoCellAnchor editAs="absolute">`
            + `<xdr:from><xdr:col>${fromX.idx}</xdr:col><xdr:colOff>${fromX.off}</xdr:colOff><xdr:row>${fromY.idx}</xdr:row><xdr:rowOff>${fromY.off}</xdr:rowOff></xdr:from>`
            + `<xdr:to><xdr:col>${toX.idx}</xdr:col><xdr:colOff>${toX.off}</xdr:colOff><xdr:row>${toY.idx}</xdr:row><xdr:rowOff>${toY.off}</xdr:rowOff></xdr:to>`
            + bodyXml
            + `<xdr:clientData/></xdr:twoCellAnchor>`;
    };

    const makeTxBody = (lines, opts = {}) => {
        const textHex = normalizeExcelHex(opts.textHex || '0F172A');
        const sz = Math.round((opts.fontSizePt || 9) * 100);
        const algn = opts.align === 'right' ? 'r' : (opts.align === 'left' ? 'l' : 'ctr');
        const anchor = opts.vAlign === 'top' ? 't' : (opts.vAlign === 'bottom' ? 'b' : 'ctr');
        const wrap = opts.wrap ? 'square' : 'none';
        const lIns = opts.padX !== undefined ? Math.round(opts.padX * EMU_PER_PX) : 0;
        const tIns = opts.padY !== undefined ? Math.round(opts.padY * EMU_PER_PX) : 0;
        const whiteToks = THEME_CANVAS_PALETTES.white.tokens || {};

        let paras = '';
        if (Array.isArray(opts.richLines) && opts.richLines.length > 0) {
            paras = opts.richLines.map((toks) => {
                if (!toks || toks.length === 0) {
                    return `<a:p><a:pPr algn="${algn}"/><a:endParaRPr lang="en-US"/></a:p>`;
                }
                const runs = toks.map((tok, ti) => {
                    const roleHex = normalizeExcelHex(whiteToks[tok.role] || textHex);
                    const isBoldRole = tok.role === 'cctNo' || tok.role === 'crossHeader' || tok.role === 'loopTag' || tok.role === 'midTag' || tok.role === 'term';
                    const tokBold = (opts.bold || isBoldRole) ? '1' : '0';
                    const runTxt = ti < toks.length - 1 ? `${tok.text} ` : tok.text;
                    return `<a:r><a:rPr lang="en-US" sz="${sz}" b="${tokBold}" dirty="0"><a:solidFill><a:srgbClr val="${roleHex}"/></a:solidFill><a:latin typeface="Arial"/><a:ea typeface="Arial"/><a:cs typeface="Arial"/></a:rPr><a:t xml:space="preserve">${escapeXml(runTxt)}</a:t></a:r>`;
                }).join('');
                return `<a:p><a:pPr algn="${algn}"/>${runs}</a:p>`;
            }).join('');
        } else {
            const safeLines = (Array.isArray(lines) ? lines : [String(lines || '')]);
            paras = safeLines.map((line, lineIdx) => {
                const lineBold = (opts.bold || (opts.boldFirstLine && lineIdx === 0)) ? '1' : '0';
                const lineHex = (opts.firstLineHex && lineIdx === 0) ? normalizeExcelHex(opts.firstLineHex) : textHex;
                return `<a:p><a:pPr algn="${algn}"/><a:r><a:rPr lang="en-US" sz="${sz}" b="${lineBold}" dirty="0"><a:solidFill><a:srgbClr val="${lineHex}"/></a:solidFill><a:latin typeface="Arial"/><a:ea typeface="Arial"/><a:cs typeface="Arial"/></a:rPr><a:t>${escapeXml(line)}</a:t></a:r></a:p>`;
            }).join('');
        }

        return `<xdr:txBody><a:bodyPr wrap="${wrap}" lIns="${lIns}" tIns="${tIns}" rIns="${lIns}" bIns="${tIns}" anchor="${anchor}"><a:noAutofit/></a:bodyPr><a:lstStyle/>${paras}</xdr:txBody>`;
    };

    const addShape = (prst, x, y, w, h, opts = {}) => {
        const id = nextId++;
        const fillXml = opts.fillHex
            ? `<a:solidFill><a:srgbClr val="${normalizeExcelHex(opts.fillHex)}"/></a:solidFill>`
            : `<a:noFill/>`;
        const lnXml = opts.strokeHex && (opts.strokePt || 0) > 0
            ? `<a:ln w="${Math.round(opts.strokePt * 12700)}"><a:solidFill><a:srgbClr val="${normalizeExcelHex(opts.strokeHex)}"/></a:solidFill></a:ln>`
            : `<a:ln><a:noFill/></a:ln>`;
        const txAttr = opts.txBox ? ' txBox="1"' : '';
        const hasText = (opts.richLines && opts.richLines.length > 0) || (opts.lines && opts.lines.length > 0);
        const txXml = hasText ? makeTxBody(opts.lines, opts) : '';

        const spXml = `<xdr:sp macro="" textlink="">`
            + `<xdr:nvSpPr><xdr:cNvPr id="${id}" name="${escapeXml(opts.name || `${prst}_${id}`)}"/><xdr:cNvSpPr${txAttr}/></xdr:nvSpPr>`
            + `<xdr:spPr>`
            + `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${Math.max(1, Math.round(w * EMU_PER_PX))}" cy="${Math.max(1, Math.round(h * EMU_PER_PX))}"/></a:xfrm>`
            + `<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>`
            + fillXml + lnXml
            + `</xdr:spPr>`
            + txXml
            + `</xdr:sp>`;

        anchors.push(makeAnchorWrap(x, y, x + w, y + h, spXml));
    };

    const addRect = (x, y, w, h, opts = {}) => addShape('rect', x, y, w, h, opts);
    const addEllipse = (cx, cy, r, opts = {}) => addShape('ellipse', cx - r, cy - r, r * 2, r * 2, opts);
    const addTextBox = (x, y, w, h, lines, opts = {}) => addShape('rect', x, y, w, h, {
        ...opts,
        fillHex: opts.fillHex || null,
        strokeHex: opts.strokeHex || null,
        strokePt: opts.strokePt || 0,
        txBox: true,
        lines
    });

    const addLine = (x1, y1, x2, y2, opts = {}) => {
        const id = nextId++;
        const dx = Math.abs(x2 - x1);
        const dy = Math.abs(y2 - y1);
        if (dx < 0.25 && dy < 0.25) return;
        const flipH = x2 < x1 ? ' flipH="1"' : '';
        const flipV = y2 < y1 ? ' flipV="1"' : '';
        const hex = normalizeExcelHex(opts.strokeHex || '0F172A');
        const wEmu = Math.round((opts.strokePt || 1.6) * 12700);
        const cap = opts.cap || 'rnd';
        const dashXml = opts.dash ? `<a:prstDash val="${opts.dash}"/>` : '';

        const cxnXml = `<xdr:cxnSp macro="">`
            + `<xdr:nvCxnSpPr><xdr:cNvPr id="${id}" name="Wire_${id}"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>`
            + `<xdr:spPr>`
            + `<a:xfrm${flipH}${flipV}><a:off x="0" y="0"/><a:ext cx="${Math.round(dx * EMU_PER_PX)}" cy="${Math.round(dy * EMU_PER_PX)}"/></a:xfrm>`
            + `<a:prstGeom prst="line"><a:avLst/></a:prstGeom>`
            + `<a:ln w="${wEmu}" cap="${cap}"><a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>${dashXml}</a:ln>`
            + `</xdr:spPr>`
            + `</xdr:cxnSp>`;

        anchors.push(makeAnchorWrap(x1, y1, x2, y2, cxnXml));
    };

    const addColoredWire = (pts, wireColorCode, strokePt = 1.8) => {
        if (!pts || pts.length < 2) return;
        const spec = parseWireColorSpec(wireColorCode);
        const hasStripe = Boolean(spec.stripeHex);
        const basePt = hasStripe ? (strokePt + 1.1) : strokePt;

        for (let i = 0; i < pts.length - 1; i++) {
            const [x1, y1] = pts[i];
            const [x2, y2] = pts[i + 1];
            if (spec.needsCasing) {
                addLine(x1, y1, x2, y2, { strokeHex: '334155', strokePt: basePt + 1.2 });
            }
            addLine(x1, y1, x2, y2, { strokeHex: spec.baseHex, strokePt: basePt });
            if (hasStripe) {
                // Continuous solid center stripe splitting the wire base top & bottom
                addLine(x1, y1, x2, y2, { strokeHex: spec.stripeHex, strokePt: Math.max(0.95, basePt * 0.36), cap: 'flat' });
            }
        }
    };

    const toXml = () =>
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
        + `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">`
        + anchors.join('')
        + `</xdr:wsDr>`;

    return { addRect, addEllipse, addTextBox, addLine, addColoredWire, toXml };
}

function renderClusterToExcelDrawing(builder, layout, jointCodes) {
    const {
        comp,
        colMetrics,
        colOffsets,
        sharedIn = [],
        sharedOut = [],
        sharedInItems = [],
        sharedOutItems = [],
        boxX,
        boxY,
        boxW,
        boxH,
        centerY
    } = layout;

    const titleLabel = comp.map((j) => `${j.code} [${j.terminal}]`).join(' — ');

    // 1. Double-Lined Outer Frame + Header Tag
    builder.addRect(boxX, boxY, boxW, boxH, { fillHex: 'FFFFFF', strokeHex: '0F172A', strokePt: 1.8, name: 'OuterFrame' });
    builder.addRect(boxX + 5, boxY + 5, boxW - 10, boxH - 10, { fillHex: null, strokeHex: '0F172A', strokePt: 0.9, name: 'InnerFrame' });
    const tagW = Math.ceil(measureTextWidthPx(titleLabel, '700 10px Arial, sans-serif') * 1.06) + 30;
    builder.addRect(boxX + 5, boxY + 5, tagW, 20, {
        fillHex: '0F172A',
        strokeHex: '0F172A',
        strokePt: 0.75,
        lines: [titleLabel],
        textHex: 'FBBF24',
        fontSizePt: 8.5,
        bold: true,
        align: 'center',
        padX: 6,
        name: 'SectionTag'
    });

    const startX = boxX + layout.leftMargin;
    const jointPositions = {};
    const jointMetricLookup = {};

    colMetrics.forEach((cm, cIdx) => {
        const colX = startX + colOffsets[cIdx];
        cm.stack.forEach((j, sIdx) => {
            const jY = centerY + cm.yOffsets[sIdx];
            jointPositions[j.code] = { x: colX, y: jY, joint: j, colIdx: cIdx };
            jointMetricLookup[j.code] = cm.jMetrics[sIdx];
        });
    });

    const addPointCircleShape = (cx, cy, label) => {
        if (!label) return;
        const r = label.length > 2 ? 12.5 : 10.5;
        builder.addEllipse(cx, cy, r, {
            fillHex: 'FFFFFF',
            strokeHex: '0F172A',
            strokePt: 1.25,
            lines: [label],
            textHex: '0F172A',
            fontSizePt: 7.5,
            bold: true,
            align: 'center',
            name: `Pt_${label}`
        });
    };

    const whiteTokens = THEME_CANVAS_PALETTES.white.tokens || {};

    const addMultilineSpec = (anchorX, anchorY, text, align, extraOpts = {}) => {
        const clean = (text || '').trim();
        if (!clean) return;
        const lines = clean.split('\n');
        const textW = Math.max(72, Math.ceil(measureTextWidthPx(lines, '500 12px Arial, sans-serif') * 1.08) + 26);
        const textH = Math.max(22, lines.length * 16 + 6);
        const boxLeft = align === 'right' ? (anchorX - textW) : (align === 'center' ? (anchorX - textW / 2) : anchorX);
        const richLines = extraOpts.richLines || tokenizeCanvasLines(lines, extraOpts.row || null, {
            side: extraOpts.side || (align === 'right' ? 'F' : 'R'),
            isCrossSection: Boolean(extraOpts.isCrossSection)
        });
        builder.addTextBox(boxLeft, anchorY - textH / 2, textW, textH, lines, {
            textHex: '0F172A',
            fontSizePt: 8.5,
            bold: false,
            align,
            padX: 2,
            richLines,
            ...extraOpts
        });
    };

    const bridgeRoutes = layout.bridgeRoutes || [];

    // 2. Bridges between Joint Centers (pre-routed non-overlapping adjacent & multi-hop highway lanes)
    bridgeRoutes.forEach((route) => {
        const b = route.bridge;
        const worldPts = route.points.map(([lx, ly]) => [startX + lx, centerY + ly]);
        const midX = startX + route.labelX;
        const midY = centerY + route.labelY;

        builder.addColoredWire(worldPts, b.wireColor, 1.8);

        const bridgeText = route.bridgeText;
        if (bridgeText) {
            const lines = bridgeText.split('\n');
            const tokenLines = tokenizeCanvasLines(lines, b, { side: 'bridge' });
            const align = route.labelAlign || 'center';
            const w1 = Math.max(76, Math.ceil(measureTextWidthPx(lines[0], '500 12px Arial, sans-serif') * 1.06) + 20);
            const x1Box = align === 'left' ? midX : (midX - w1 / 2);
            builder.addTextBox(x1Box, midY - 24, w1, 18, [lines[0]], {
                textHex: '0F172A',
                fontSizePt: 8.5,
                align,
                richLines: tokenLines.length > 0 ? [tokenLines[0]] : undefined
            });
            if (lines.length > 1) {
                const line2 = lines.slice(1).join(' ');
                const w2 = Math.max(76, Math.ceil(measureTextWidthPx(line2, '500 12px Arial, sans-serif') * 1.06) + 20);
                const x2Box = align === 'left' ? midX : (midX - w2 / 2);
                builder.addTextBox(x2Box, midY + 4, w2, 18, [line2], {
                    textHex: '0F172A',
                    fontSizePt: 8.5,
                    align,
                    richLines: tokenLines.length > 1 ? [tokenLines.slice(1).flat()] : undefined
                });
            }
        }
    });

    comp.forEach((joint) => {
        const jCode = joint.code;
        const pos = jointPositions[jCode];
        const jm = jointMetricLookup[jCode];
        const centerX = pos.x;
        const jY = pos.y;
        const halfBoxW = jm.jointBoxW / 2;

        // 3. Middle Stripping Circuits (straight point-to-point)
        const midCount = joint.midStrips.length;
        if (midCount > 0) {
            if (midCount > 1) {
                const topMidY = jY + jm.midRelYs[midCount - 1];
                const badgeRadius = joint.code.length > 2 ? 13 : 11;
                const badgeTopY = jY - 24 - badgeRadius;
                builder.addLine(centerX, topMidY, centerX, badgeTopY, { strokeHex: '0F172A', strokePt: 1.3 });
            }

            joint.midStrips.forEach((mRow, mIdx) => {
                const branchY = jY + jm.midRelYs[mIdx];
                const isPrimary = mIdx === 0;
                const { leftLen, rightLen, leftDisplayLines, rightDisplayLines } = parseMidStripLengths(mRow);
                const spans = getMidStripVisualSpans(mRow);
                const leftEndX = centerX - spans.leftSpan;
                const rightEndX = centerX + spans.rightSpan;

                builder.addColoredWire([[leftEndX, branchY], [rightEndX, branchY]], mRow.wireColor, 1.8);

                if (!isPrimary) {
                    builder.addLine(centerX, branchY - 7, centerX, branchY + 7, { strokeHex: '0F172A', strokePt: 1.4 });
                }

                if (leftLen !== null && rightLen !== null) {
                    const leftMidX = isPrimary ? (leftEndX + (centerX - halfBoxW)) / 2 : (leftEndX + centerX) / 2;
                    const rightMidX = isPrimary ? ((centerX + halfBoxW) + rightEndX) / 2 : (centerX + rightEndX) / 2;
                    const lenHex = normalizeExcelHex(whiteTokens.length || '0369A1');
                    builder.addTextBox(leftMidX - 28, branchY + 4, 56, 16, [`L=${leftLen}`], {
                        textHex: lenHex,
                        fontSizePt: 8,
                        bold: true,
                        align: 'center'
                    });
                    builder.addTextBox(rightMidX - 28, branchY + 4, 56, 16, [`L=${rightLen}`], {
                        textHex: lenHex,
                        fontSizePt: 8,
                        bold: true,
                        align: 'center'
                    });
                }

                if (mRow.from) addPointCircleShape(leftEndX + 14, branchY - 15, mRow.from);
                if (mRow.to) addPointCircleShape(rightEndX - 14, branchY - 15, mRow.to);

                // Left tag + spec
                const leftAll = ['[MID-STRIP]', ...leftDisplayLines];
                const leftW = Math.max(82, Math.ceil(measureTextWidthPx(leftAll, '500 12px Arial, sans-serif') * 1.08) + 26);
                const leftH = Math.max(22, leftAll.length * 16 + 6);
                const leftRich = tokenizeCanvasLines(leftAll, mRow, { side: 'F' });
                builder.addTextBox(leftEndX - 16 - leftW, branchY - leftH / 2, leftW, leftH, leftAll, {
                    textHex: '0F172A',
                    fontSizePt: 8.5,
                    align: 'right',
                    padX: 2,
                    richLines: leftRich
                });

                // Right spec
                if (rightDisplayLines.length > 0) {
                    addMultilineSpec(rightEndX + 16, branchY, rightDisplayLines.join('\n'), 'left', { row: mRow, side: 'R' });
                }
            });
        }

        // 4. Incoming Left Branches
        joint.incoming.forEach((row, rIdx) => {
            const branchY = jY + jm.inRelYs[rIdx];
            const jointEdgeX = centerX - halfBoxW;
            const kneeX = jointEdgeX - 65;
            const endX = kneeX - 95;
            const wirePts = Math.abs(branchY - jY) < 0.5
                ? [[jointEdgeX, jY], [endX, jY]]
                : [[jointEdgeX, jY], [kneeX, branchY], [endX, branchY]];

            builder.addColoredWire(wirePts, row.wireColor, 1.8);
            const pt = (row.from && (!jointCodes.has(row.from) || row.isCrossSection)) ? row.from : '';
            if (pt) addPointCircleShape(endX + 14, branchY - 15, pt);
            addMultilineSpec(endX - 16, branchY, row.termF, 'right', {
                row,
                side: 'F',
                isCrossSection: row.isCrossSection
            });
        });

        // 5. Outgoing Right Branches
        joint.outgoing.forEach((row, rIdx) => {
            const branchY = jY + jm.outRelYs[rIdx];
            const jointEdgeX = centerX + halfBoxW;
            const kneeX = jointEdgeX + 65;
            const endX = kneeX + 95;
            const wirePts = Math.abs(branchY - jY) < 0.5
                ? [[jointEdgeX, jY], [endX, jY]]
                : [[jointEdgeX, jY], [kneeX, branchY], [endX, branchY]];

            builder.addColoredWire(wirePts, row.wireColor, 1.8);
            const pt = (row.to && (!jointCodes.has(row.to) || row.isCrossSection)) ? row.to : '';
            if (pt) addPointCircleShape(endX - 14, branchY - 15, pt);
            addMultilineSpec(endX + 16, branchY, row.termR, 'left', {
                row,
                side: 'R',
                isCrossSection: row.isCrossSection
            });
        });

        // 5b. Same-Joint Self-Loop CCTs (exiting outward and looping back into the same joint terminal)
        (joint.selfLoops || []).forEach((loopRow, lIdx) => {
            const loopY = jY + (jm.loopRelYs?.[lIdx] || 0);
            const side = jm.loopSide || 'right';
            const edgeX = side === 'left' ? (centerX - halfBoxW) : (centerX + halfBoxW);
            const geom = buildSelfLoopPoints(edgeX, jY, loopY, side);

            builder.addColoredWire(geom.pts, loopRow.wireColor, 1.8);

            const specLines = (loopRow.loopSpec || '').split('\n').map((s) => s.trim()).filter(Boolean);
            const allLines = ['[LOOP]', ...specLines];
            const anchorX = geom.tipX + geom.dir * (geom.loopR + 14);
            addMultilineSpec(anchorX, loopY, allLines.join('\n'), side === 'left' ? 'right' : 'left', {
                row: loopRow,
                side: 'loop'
            });
        });

        // 6. Center Joint Node (Badge Circle + Vertical Stub + Terminal Box + Spec)
        const boxWNode = jm.jointBoxW;
        const boxHNode = layout.jointBoxHMap?.[jCode] || 22;
        const badgeR = joint.code.length > 2 ? 13 : 11;
        const badgeY = jY - (boxHNode / 2 + 13);

        builder.addLine(centerX, jY - boxHNode / 2, centerX, badgeY + badgeR, { strokeHex: '0F172A', strokePt: 1.3 });
        builder.addEllipse(centerX, badgeY, badgeR, {
            fillHex: 'FFFFFF',
            strokeHex: '0F172A',
            strokePt: 1.4,
            lines: [joint.code],
            textHex: '0F172A',
            fontSizePt: 8,
            bold: true,
            align: 'center',
            name: `JointCode_${joint.code}`
        });
        builder.addRect(centerX - boxWNode / 2, jY - boxHNode / 2, boxWNode, boxHNode, {
            fillHex: 'FFFFFF',
            strokeHex: '0F172A',
            strokePt: 1.6,
            lines: [joint.terminal || 'B1'],
            textHex: normalizeExcelHex(whiteTokens.term || '0F172A'),
            fontSizePt: 8.5,
            bold: true,
            align: 'center',
            name: `JointTerm_${joint.code}`
        });
        if (joint.spec) {
            const specLines = joint.spec.split('\n').filter((l) => l.trim());
            if (specLines.length > 0) {
                const specW = Math.max(78, Math.ceil(measureTextWidthPx(specLines, '500 9.5px Arial, sans-serif') * 1.08) + 24);
                const specH = specLines.length * 14 + 6;
                const specRich = tokenizeCanvasLines(specLines, { meta: joint.meta || null }, { side: 'jointSpec' });
                builder.addTextBox(centerX - specW / 2, jY + boxHNode / 2 + 3, specW, specH, specLines, {
                    textHex: '334155',
                    fontSizePt: 7.5,
                    align: 'center',
                    vAlign: 'top',
                    richLines: specRich
                });
            }
        }
    });

    // 7. Shared Multi-Terminal Comma Incoming Branches (e.g. 44 -> J8,J9)
    if (sharedIn.length > 0) {
        const sharedRoutesIn = computeClusterSharedWireRoutes(comp, jointPositions, jointMetricLookup, true);
        sharedRoutesIn.forEach((rt) => {
            const { sw, anchors, branchY, kneeX, endX } = rt;
            anchors.forEach((t) => {
                builder.addColoredWire([[t.x, t.y], [kneeX, branchY]], sw.row.wireColor, 1.8);
            });
            builder.addColoredWire([[kneeX, branchY], [endX, branchY]], sw.row.wireColor, 1.8);
            builder.addEllipse(kneeX, branchY, 3, { fillHex: '0F172A', strokeHex: '0F172A', strokePt: 0.5 });

            const pt = (sw.row.from && !jointCodes.has(sw.row.from)) ? sw.row.from : '';
            if (pt) addPointCircleShape(endX + 14, branchY - 15, pt);
            addMultilineSpec(endX - 16, branchY, sw.row.termF, 'right', { row: sw.row, side: 'F' });
        });
    }

    // 8. Shared Multi-Terminal Comma Outgoing Branches (e.g. J8,J9 -> 44)
    if (sharedOut.length > 0) {
        const sharedRoutesOut = computeClusterSharedWireRoutes(comp, jointPositions, jointMetricLookup, false);
        sharedRoutesOut.forEach((rt) => {
            const { sw, anchors, branchY, kneeX, endX } = rt;
            anchors.forEach((s) => {
                builder.addColoredWire([[s.x, s.y], [kneeX, branchY]], sw.row.wireColor, 1.8);
            });
            builder.addColoredWire([[kneeX, branchY], [endX, branchY]], sw.row.wireColor, 1.8);
            builder.addEllipse(kneeX, branchY, 3, { fillHex: '0F172A', strokeHex: '0F172A', strokePt: 0.5 });

            const pt = (sw.row.to && !jointCodes.has(sw.row.to)) ? sw.row.to : '';
            if (pt) addPointCircleShape(endX - 14, branchY - 15, pt);
            addMultilineSpec(endX + 16, branchY, sw.row.termR, 'left', { row: sw.row, side: 'R' });
        });
    }
}

async function buildNativeDrawingXlsxZip(clusters, jointCodes, onProgress = null) {
    const zip = new JSZip();
    const usedNames = new Set();
    const sheetsMeta = [];

    for (let idx = 0; idx < clusters.length; idx++) {
        const cluster = clusters[idx];
        const rawCode = cluster.sectionLabel || cluster.map((j) => j.code).join('_');
        let sheetName = rawCode.replace(/[\\/?*[\]:]/g, '_').slice(0, 31) || `Section_${idx + 1}`;
        let suffix = 1;
        while (usedNames.has(sheetName)) {
            sheetName = `${sheetName.slice(0, 27)}_${suffix++}`;
        }
        usedNames.add(sheetName);

        const { positioned } = buildClusterGridLayout([cluster]);
        const rawLayout = positioned[0];
        const marginX = 32;
        const marginY = 28;
        const shiftedLayout = {
            ...rawLayout,
            leftMargin: rawLayout.leftMargin + 26,
            boxW: rawLayout.boxW + 52,
            boxX: marginX,
            boxY: marginY,
            centerY: marginY + (rawLayout.centerY - rawLayout.boxY)
        };

        const builder = createExcelDrawingBuilder();
        renderClusterToExcelDrawing(builder, shiftedLayout, jointCodes);

        const sheetIdx = idx + 1;
        const maxCols = Math.max(60, Math.ceil((shiftedLayout.boxW + marginX * 2) / 20) + 6);

        const sheetXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
            + `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">`
            + `<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>`
            + `<sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews>`
            + `<sheetFormatPr defaultColWidth="2.142857" defaultRowHeight="15" customHeight="1"/>`
            + `<cols><col min="1" max="${maxCols}" width="2.142857" customWidth="1"/></cols>`
            + `<sheetData/>`
            + `<pageMargins left="0.3" right="0.3" top="0.3" bottom="0.3" header="0.2" footer="0.2"/>`
            + `<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="1"/>`
            + `<drawing r:id="rId1"/>`
            + `</worksheet>`;

        const sheetRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
            + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
            + `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing${sheetIdx}.xml"/>`
            + `</Relationships>`;

        zip.file(`xl/worksheets/sheet${sheetIdx}.xml`, sheetXml);
        zip.file(`xl/worksheets/_rels/sheet${sheetIdx}.xml.rels`, sheetRelsXml);
        zip.file(`xl/drawings/drawing${sheetIdx}.xml`, builder.toXml());

        sheetsMeta.push({ sheetIdx, sheetName });

        if ((idx + 1) % 4 === 0 || idx === clusters.length - 1) {
            if (typeof onProgress === 'function') onProgress(idx + 1, clusters.length);
            await yieldToMain(0);
        }
    }

    const contentTypeOverrides = [
        `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>`,
        `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>`,
        ...sheetsMeta.map((s) =>
            `<Override PartName="/xl/worksheets/sheet${s.sheetIdx}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
            + `<Override PartName="/xl/drawings/drawing${s.sheetIdx}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`
        )
    ].join('');

    const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
        + `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
        + `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`
        + `<Default Extension="xml" ContentType="application/xml"/>`
        + contentTypeOverrides
        + `</Types>`;

    const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
        + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
        + `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>`
        + `</Relationships>`;

    const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
        + `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">`
        + `<sheets>`
        + sheetsMeta.map((s) => `<sheet name="${escapeXml(s.sheetName)}" sheetId="${s.sheetIdx}" r:id="rId${s.sheetIdx}"/>`).join('')
        + `</sheets>`
        + `</workbook>`;

    const stylesRelId = sheetsMeta.length + 1;
    const workbookRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
        + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
        + sheetsMeta.map((s) => `<Relationship Id="rId${s.sheetIdx}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${s.sheetIdx}.xml"/>`).join('')
        + `<Relationship Id="rId${stylesRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`
        + `</Relationships>`;

    const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
        + `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">`
        + `<fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts>`
        + `<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>`
        + `<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>`
        + `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>`
        + `<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>`
        + `</styleSheet>`;

    zip.file('[Content_Types].xml', contentTypesXml);
    zip.file('_rels/.rels', rootRelsXml);
    zip.file('xl/workbook.xml', workbookXml);
    zip.file('xl/_rels/workbook.xml.rels', workbookRelsXml);
    zip.file('xl/styles.xml', stylesXml);

    return zip;
}

function extractBaseNameFromFilename(fileName) {
    return String(fileName || '')
        .replace(/\.(xlsx|xls|csv|ejd)$/i, '')
        .replace(/[\\/:*?"<>|]+/g, '_')
        .replace(/\s+/g, ' ')
        .trim();
}

function setDwgName(name, shouldSave = true) {
    const cleaned = sanitizeFilenameBase(name, '', '');
    appState.dwgName = cleaned;
    appState.lastExportBaseName = cleaned;
    const dwgInput = document.getElementById('dwgNameInput');
    if (dwgInput && document.activeElement !== dwgInput) {
        dwgInput.value = cleaned;
    }
    if (shouldSave) {
        scheduleSaveWorkspace();
    }
}

function sanitizeFilenameBase(rawName, ext, fallbackBase = '') {
    let cleaned = String(rawName || '').trim();
    if (ext) {
        const extEsc = ext.replace('.', '\\.');
        cleaned = cleaned.replace(new RegExp(`${extEsc}$`, 'i'), '').trim();
    }
    cleaned = cleaned.replace(/[\\/:*?"<>|]+/g, '_').replace(/\s+/g, ' ').trim();
    return cleaned || fallbackBase;
}

function promptExportFilename({ title, subtitle, ext }) {
    const backdrop = document.getElementById('exportModalBackdrop');
    const titleEl = document.getElementById('exportModalTitle');
    const subtitleEl = document.getElementById('exportModalSubtitle');
    const fieldEl = document.getElementById('exportFilenameField');
    const inputEl = document.getElementById('exportFilenameInput');
    const errorEl = document.getElementById('exportFilenameError');
    const extEl = document.getElementById('exportFilenameExt');
    const btnCancel = document.getElementById('btnCancelExportModal');
    const btnConfirm = document.getElementById('btnConfirmExportModal');

    const initialBase = (appState.dwgName || appState.lastExportBaseName || '').trim();

    if (!backdrop || !inputEl || !btnCancel || !btnConfirm) {
        if (!initialBase) {
            showToast('NAMA DWG WAJIB DIISI SEBELUM SAVE');
            return Promise.resolve(null);
        }
        return Promise.resolve(`${initialBase}${ext}`);
    }

    return new Promise((resolve) => {
        if (titleEl) titleEl.textContent = title || 'Simpan File Export';
        if (subtitleEl) subtitleEl.textContent = subtitle || 'Isi atau ubah nama DWG sebelum menyimpan';
        if (extEl) extEl.textContent = ext || '';
        inputEl.value = initialBase;
        fieldEl?.classList.remove('is-invalid');
        errorEl?.classList.add('hidden');

        backdrop.classList.remove('hidden');

        const clearError = () => {
            fieldEl?.classList.remove('is-invalid');
            errorEl?.classList.add('hidden');
        };

        const cleanup = () => {
            backdrop.classList.add('hidden');
            clearError();
            btnConfirm.removeEventListener('click', onConfirm);
            btnCancel.removeEventListener('click', onCancel);
            backdrop.removeEventListener('click', onBackdrop);
            inputEl.removeEventListener('keydown', onKeydown);
            inputEl.removeEventListener('input', clearError);
        };

        const onConfirm = () => {
            const finalBase = sanitizeFilenameBase(inputEl.value, ext, '');
            if (!finalBase) {
                fieldEl?.classList.add('is-invalid');
                errorEl?.classList.remove('hidden');
                inputEl.focus();
                showToast('NAMA DWG WAJIB DIISI SEBELUM SAVE');
                return;
            }
            setDwgName(finalBase, false);
            saveWorkspaceToStorage();
            cleanup();
            resolve(`${finalBase}${ext}`);
        };

        const onCancel = () => {
            cleanup();
            resolve(null);
        };

        const onBackdrop = (e) => {
            if (e.target === backdrop) onCancel();
        };

        const onKeydown = (e) => {
            if (e.key === 'Enter') {
                e.preventDefault();
                onConfirm();
            } else if (e.key === 'Escape') {
                e.preventDefault();
                onCancel();
            }
        };

        btnConfirm.addEventListener('click', onConfirm);
        btnCancel.addEventListener('click', onCancel);
        backdrop.addEventListener('click', onBackdrop);
        inputEl.addEventListener('keydown', onKeydown);
        inputEl.addEventListener('input', clearError);

        requestAnimationFrame(() => {
            inputEl.focus();
            inputEl.select();
        });
    });
}

async function exportExcelPerSection() {
    if (typeof JSZip === 'undefined') {
        showToast('ZIP/EXCEL LIBRARY BELUM SIAP');
        return;
    }
    if (appState.isExporting) {
        showToast('SEDANG MEMPROSES EXPORT...');
        return;
    }
    const { jointsList, jointCodes, clusters } = parseTableModel();
    if (jointsList.length === 0 || clusters.length === 0) {
        showToast('CANVAS MASIH KOSONG');
        return;
    }

    const filename = await promptExportFilename({
        title: 'Export Drawing Excel',
        subtitle: `${clusters.length} Section Joint · 1 Sheet per Section`,
        defaultBaseName: 'Joint_Drawing_Per_Section',
        ext: '.xlsx'
    });
    if (!filename) return;

    appState.isExporting = true;
    showToast(`MEMBUAT DRAWING EXCEL (0/${clusters.length})...`);
    await yieldToMain(10);
    try {
        const zip = await buildNativeDrawingXlsxZip(clusters, jointCodes, (done, total) => {
            showToast(`MEMBUAT DRAWING EXCEL (${done}/${total})...`);
        });
        showToast('MENGKOMPRES FILE XLSX...');
        await yieldToMain(0);
        const blob = await zip.generateAsync({
            type: 'blob',
            mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            compression: 'DEFLATE',
            compressionOptions: { level: 3 }
        });
        const link = document.createElement('a');
        link.download = filename;
        link.href = URL.createObjectURL(blob);
        link.click();
        setTimeout(() => URL.revokeObjectURL(link.href), 2000);
        showToast(`EXPORTED ${clusters.length} SHEETS (${filename})`);
    } catch (err) {
        console.error(err);
        showToast('GAGAL EXPORT DRAWING EXCEL');
    } finally {
        appState.isExporting = false;
    }
}

async function exportPdfPerSection() {
    if (typeof jspdf === 'undefined' || !jspdf.jsPDF) {
        showToast('PDF LIBRARY BELUM SIAP');
        return;
    }
    if (appState.isExporting) {
        showToast('SEDANG MEMPROSES EXPORT...');
        return;
    }
    const { jointsList, jointCodes, clusters } = parseTableModel();
    if (jointsList.length === 0) {
        showToast('CANVAS MASIH KOSONG');
        return;
    }

    const filename = await promptExportFilename({
        title: 'Export Drawing PDF',
        subtitle: `${clusters.length} Section Joint · 1 Halaman A4 Landscape per Section`,
        defaultBaseName: 'Joint_Drawings_Per_Section',
        ext: '.pdf'
    });
    if (!filename) return;

    appState.isExporting = true;
    showToast(`MENYIAPKAN PDF (${clusters.length} HALAMAN)...`);
    await yieldToMain(10);

    try {
        const { jsPDF } = jspdf;
        const doc = new jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' });
        const pageW = doc.internal.pageSize.getWidth();
        const pageH = doc.internal.pageSize.getHeight();
        const margin = 8;
        const availW = pageW - margin * 2;
        const availH = pageH - margin * 2;

        for (let idx = 0; idx < clusters.length; idx++) {
            if (idx > 0) doc.addPage('a4', 'landscape');
            const cluster = clusters[idx];
            const offCanvas = renderSingleClusterOffscreenCanvas(cluster, jointCodes, idx + 1, clusters.length);
            const imgData = offCanvas.toDataURL('image/png');
            const scale = Math.min(availW / offCanvas.width, availH / offCanvas.height);
            const drawW = offCanvas.width * scale;
            const drawH = offCanvas.height * scale;
            const drawX = (pageW - drawW) / 2;
            const drawY = (pageH - drawH) / 2;

            // Release offscreen backing buffer immediately to avoid RAM spikes on large batches
            offCanvas.width = 0;
            offCanvas.height = 0;

            doc.addImage(imgData, 'PNG', drawX, drawY, drawW, drawH);

            if ((idx + 1) % 2 === 0 || idx === clusters.length - 1) {
                showToast(`MEMBUAT PDF ${idx + 1}/${clusters.length}...`);
            }
            await yieldToMain(0);
        }

        showToast('MENYIMPAN FILE PDF...');
        await yieldToMain(0);
        doc.save(filename);
        showToast(`EXPORTED ${clusters.length} PAGES (${filename})`);
    } catch (err) {
        console.error(err);
        showToast('GAGAL EXPORT PDF');
    } finally {
        appState.isExporting = false;
    }
}

async function exportPngZipPerSection() {
    if (typeof JSZip === 'undefined') {
        showToast('ZIP LIBRARY BELUM SIAP');
        return;
    }
    if (appState.isExporting) {
        showToast('SEDANG MEMPROSES EXPORT...');
        return;
    }
    const { jointsList, jointCodes, clusters } = parseTableModel();
    if (jointsList.length === 0) {
        showToast('CANVAS MASIH KOSONG');
        return;
    }

    const filename = await promptExportFilename({
        title: 'Export PNG ZIP',
        subtitle: `${clusters.length} File PNG · 1 Gambar per Section`,
        defaultBaseName: 'Joint_Drawings_Per_Section',
        ext: '.zip'
    });
    if (!filename) return;

    appState.isExporting = true;
    showToast(`MENYIAPKAN PNG ZIP (0/${clusters.length})...`);
    await yieldToMain(10);

    try {
        const zip = new JSZip();
        const usedEntryNames = new Set();

        for (let idx = 0; idx < clusters.length; idx++) {
            const cluster = clusters[idx];
            const offCanvas = renderSingleClusterOffscreenCanvas(cluster, jointCodes, idx + 1, clusters.length);
            let safeBase = cluster.map((j) => j.code).join('_').replace(/[^A-Za-z0-9_-]/g, '_') || `Section_${idx + 1}`;
            let entryName = `Joint_${safeBase}.png`;
            let dupIdx = 1;
            while (usedEntryNames.has(entryName)) {
                entryName = `Joint_${safeBase}_${dupIdx++}.png`;
            }
            usedEntryNames.add(entryName);

            const blob = await new Promise((resolve) => {
                offCanvas.toBlob((b) => resolve(b), 'image/png');
            });

            // Free offscreen buffer right away
            offCanvas.width = 0;
            offCanvas.height = 0;

            if (blob) {
                zip.file(entryName, blob);
            }

            if ((idx + 1) % 2 === 0 || idx === clusters.length - 1) {
                showToast(`MEMBUAT PNG ${idx + 1}/${clusters.length}...`);
            }
            await yieldToMain(0);
        }

        showToast('MENGKOMPRES PNG ZIP...');
        await yieldToMain(0);
        const content = await zip.generateAsync(
            {
                type: 'blob',
                compression: 'DEFLATE',
                compressionOptions: { level: 3 }
            },
            (meta) => {
                if (meta && typeof meta.percent === 'number') {
                    showToast(`MENGKOMPRES ZIP ${Math.round(meta.percent)}%...`);
                }
            }
        );

        const url = URL.createObjectURL(content);
        const link = document.createElement('a');
        link.href = url;
        link.download = filename;
        link.click();
        setTimeout(() => URL.revokeObjectURL(url), 3000);
        showToast(`EXPORTED ${clusters.length} PNG (${filename})`);
    } catch (err) {
        console.error(err);
        showToast('GAGAL EXPORT PNG ZIP');
    } finally {
        appState.isExporting = false;
    }
}

async function exportCanvasPNG() {
    if (appState.isExporting) {
        showToast('SEDANG MEMPROSES EXPORT...');
        return;
    }
    const { jointsList } = parseTableModel();
    if (jointsList.length === 0) {
        showToast('CANVAS MASIH KOSONG');
        return;
    }

    const defaultBase = `Joint_${jointsList.slice(0, 6).map((j) => j.code).join('_')}${jointsList.length > 6 ? '_etc' : ''}`;
    const filename = await promptExportFilename({
        title: 'Export Canvas PNG',
        subtitle: 'Gambar seluruh canvas schematic saat ini',
        defaultBaseName: defaultBase,
        ext: '.png'
    });
    if (!filename) return;

    renderDiagram(true);
    const link = document.createElement('a');
    link.download = filename;
    link.href = canvas.toDataURL('image/png');
    link.click();
    renderDiagram(false);
    showToast(`EXPORTED ${filename}`);
}

// ==========================================
// EXPORT EXCEL PPCS (EXACT FORMAT)
// ==========================================
const PPCS_DEFAULT_HEADERS = [
    'NO', 'ASSY NO', 'FROM', 'TO', 'CCT NO', 'KIND', 'SIZE', 'COLOR', 'WIRE',
    'C-LENGTH', 'BASE', 'J-Dwg', 'S-Dwg', 'Wire Shield', 'H-Dwg', 'TWIST',
    'TERM-F', 'NOTE-F', 'DC-F', 'ACC-F1', 'ACC-F2', 'TUBE-F1', 'MARK-F',
    'TERM-R', 'NOTE-R', 'DC-R', 'ACC-R1', 'ACC-R2', 'TUBE-R1', 'MARK-R'
];

function colIdxToExcelLetter(colIdx) {
    let n = colIdx + 1;
    let out = '';
    while (n > 0) {
        const rem = (n - 1) % 26;
        out = String.fromCharCode(65 + rem) + out;
        n = Math.floor((n - 1) / 26);
    }
    return out || 'A';
}

function parsePpcsSideLines(rawText, meta, side) {
    const lines = String(rawText || '')
        .split('\n')
        .map((l) => l.trim())
        .filter(Boolean)
        .filter((ln) => ln !== '[LOOP]' && ln !== '[MID-STRIP]' && !/^(?:TO|FROM)\s+J\d+/i.test(ln));

    const metaAccSet = new Set(meta ? (side === 'R' ? (meta.accR || []) : (meta.accF || [])) : []);
    const metaNoteSet = new Set(meta ? (side === 'R' ? (meta.noteR || []) : (meta.noteF || [])) : []);
    const metaTermSet = new Set(meta ? (side === 'R' ? (meta.termR || []) : (meta.termF || [])) : []);

    let cct = '';
    let len = '';
    let kind = '';
    let size = '';
    let color = '';
    const terms = [];
    const accs = [];
    const tubes = [];
    const notes = [];

    lines.forEach((ln) => {
        const wireToks = parseWireSpecLineTokens(ln, meta);
        if (wireToks) {
            wireToks.forEach((tok) => {
                if (tok.role === 'kind' && !kind) kind = tok.text;
                else if (tok.role === 'size' && !size) size = tok.text;
                else if (tok.role === 'wireColor' && !color) color = tok.text;
            });
            return;
        }
        const cctToks = parseCctLenLineTokens(ln, meta);
        if (cctToks) {
            cctToks.forEach((tok) => {
                if (tok.role === 'cctNo' && !cct) cct = tok.text;
                else if (tok.role === 'length' && !len) len = tok.text.replace(/^L\s*=\s*/i, '');
            });
            return;
        }
        if (isTubeSpecLine(ln, meta)) {
            tubes.push(ln);
            return;
        }
        if (metaNoteSet.has(ln)) {
            notes.push(ln);
            return;
        }
        if (metaAccSet.has(ln) && !metaTermSet.has(ln)) {
            accs.push(ln);
            return;
        }
        if (terms.length === 0) {
            terms.push(ln);
        } else {
            accs.push(ln);
        }
    });

    return { cct, len, kind, size, color, terms, accs, tubes, notes };
}

function buildDefaultPpcsTemplate(rows, dwgName = '') {
    const firstAssy = rows.find((r) => r?.meta?.assyNo)?.meta?.assyNo || dwgName || 'ASSY-001';
    const bannerRows = Array.from({ length: 8 }, () => []);
    bannerRows[0][27] = 'FRM-EXP-ENG-004-00';
    bannerRows[1][3] = 'PPCS MANUAL';
    bannerRows[2][0] = 'ASSY NO';
    bannerRows[2][1] = ':';
    bannerRows[2][2] = firstAssy;
    bannerRows[2][8] = 'TOTAL';
    bannerRows[2][9] = '0';
    bannerRows[3][0] = 'CUSTOMER';
    bannerRows[3][1] = ':';
    bannerRows[3][2] = '-';
    bannerRows[3][8] = 'CLOSE';
    bannerRows[3][9] = '0';
    bannerRows[3][10] = '0.00%';
    bannerRows[4][0] = 'MODEL';
    bannerRows[4][1] = ':';
    bannerRows[4][2] = '-';
    bannerRows[4][8] = 'OPEN';
    bannerRows[4][9] = '0';
    bannerRows[4][10] = '0.00%';
    bannerRows[5][0] = 'QTY CCT';
    bannerRows[5][1] = ':';
    bannerRows[5][2] = String(rows.length);
    bannerRows[6][0] = 'DATE';
    bannerRows[6][1] = ':';
    bannerRows[6][2] = new Date().toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }).replace(/\s+/g, '/');
    bannerRows[6][10] = '= Modif';
    return {
        sheetName: 'PPCS',
        bannerRows,
        headers: PPCS_DEFAULT_HEADERS.slice()
    };
}

function extractStructuredPpcsFieldsFromRow(rawRow, seqIdx, fallbackAssyNo = '') {
    const f = String(rawRow.from || '').trim().toUpperCase();
    const t = String(rawRow.to || '').trim().toUpperCase();
    const meta = rawRow.meta || null;
    const fParsed = parsePpcsSideLines(rawRow.termF, meta, 'F');
    const rParsed = parsePpcsSideLines(rawRow.termR, meta, 'R');
    const bParsed = parsePpcsSideLines(rawRow.bridgeSpec, meta, 'F');

    const cct = fParsed.cct || rParsed.cct || bParsed.cct || meta?.cct || '';
    const len = fParsed.len || rParsed.len || bParsed.len || meta?.len || '';
    const kind = fParsed.kind || rParsed.kind || bParsed.kind || meta?.kind || '';
    const size = fParsed.size || rParsed.size || bParsed.size || meta?.size || '';
    const liveColor = String(rawRow.wireColor || '').trim();
    const color = liveColor || fParsed.color || rParsed.color || bParsed.color || meta?.color || '';
    const wire = [kind, size, color].filter(Boolean).join(' ');

    const fTokens = splitEndpointTokens(f);
    const tTokens = splitEndpointTokens(t);
    const activeJoints = [...fTokens.filter(isJointCode), ...tTokens.filter(isJointCode)];
    let jDwg = String(rawRow.jDwg || '').trim().toUpperCase();
    const jDwgTokens = splitEndpointTokens(jDwg).filter(isJointCode);
    if (fTokens.length > 0 && tTokens.length > 0 && fTokens.every(isJointCode) && tTokens.every(isJointCode)) {
        jDwg = f === t ? f : `${f}. ${t}`;
    } else if (activeJoints.length > 0) {
        const allCovered = activeJoints.every((tok) => jDwgTokens.includes(tok));
        if (!jDwg || !allCovered) {
            jDwg = activeJoints.join('. ');
        }
    }

    const noVal = meta?.no || String(seqIdx + 1);
    const assyNo = meta?.assyNo || fallbackAssyNo || '';

    return {
        NO: noVal,
        'ASSY NO': assyNo,
        FROM: f,
        TO: t,
        'CCT NO': cct,
        KIND: kind,
        SIZE: size,
        COLOR: color,
        COLOP: color,
        WIRE: wire,
        'C-LENGTH': len,
        BASE: meta?.base || '',
        'J-DWG': jDwg,
        'S-DWG': meta?.sDwg || '',
        'WIRE SHIELD': meta?.wireShield || '',
        'H-DWG': meta?.hDwg || '',
        TWIST: meta?.twist || '',
        'TERM-F': fParsed.terms.join('\n'),
        'NOTE-F': fParsed.notes.join('\n'),
        'DC-F': meta?.dcF || '',
        'ACC-F1': fParsed.accs[0] || '',
        'ACC-F2': fParsed.accs.slice(1).join('\n'),
        'TUBE-F1': fParsed.tubes[0] || '',
        'TUBE-F2': fParsed.tubes.slice(1).join('\n'),
        'MARK-F': meta?.markF || '',
        'TERM-R': rParsed.terms.join('\n'),
        'NOTE-R': rParsed.notes.join('\n'),
        'DC-R': meta?.dcR || '',
        'ACC-R1': rParsed.accs[0] || '',
        'ACC-R2': rParsed.accs.slice(1).join('\n'),
        'TUBE-R1': rParsed.tubes[0] || '',
        'TUBE-R2': rParsed.tubes.slice(1).join('\n'),
        'MARK-R': meta?.markR || ''
    };
}

function getPpcsHeaderStyleIndex(normHeader) {
    if (/(?:-R$|R1$|R2$| R$|-P$)/.test(normHeader) && !normHeader.includes('WIRE')) {
        return 3; // #00CCFF right-side columns
    }
    if (/(?:-F$|F1$|F2$| F$)/.test(normHeader)) {
        return 2; // #99CCFF left-side columns
    }
    return 1; // #CCFFFF core columns
}

function buildPpcsXlsxZip(rows, ppcsTemplate = appState.ppcsTemplate, dwgName = appState.dwgName) {
    const zip = new JSZip();
    const { jointCodes } = parseTableModel();
    const exportRows = (rows || []).filter((r) => {
        if (!r) return false;
        const f = String(r.from || '').trim().toUpperCase();
        const t = String(r.to || '').trim().toUpperCase();
        const tf = String(r.termF || '').trim();
        const tr = String(r.termR || '').trim();
        const wc = String(r.wireColor || '').trim();
        if (!f && !t && !tf && !tr && !wc) return false;
        if (f && t && f === t && !isSelfLoopRow(r)) {
            const hasRealWire = Boolean(extractWireSpecLinesFromRow(r) || r.meta?.cct || wc || (tf && tr));
            if (!hasRealWire) return false;
        }
        return true;
    });

    const tpl = (ppcsTemplate && Array.isArray(ppcsTemplate.headers) && ppcsTemplate.headers.length >= 6)
        ? {
            sheetName: ppcsTemplate.sheetName || 'PPCS',
            bannerRows: Array.isArray(ppcsTemplate.bannerRows) ? ppcsTemplate.bannerRows.map((r) => (Array.isArray(r) ? r.slice() : [])) : [],
            headers: ppcsTemplate.headers.slice()
        }
        : buildDefaultPpcsTemplate(exportRows, dwgName);

    const sheetName = String(tpl.sheetName || 'PPCS').replace(/[\\/?*[\]:]/g, '_').slice(0, 31) || 'PPCS';
    const headers = tpl.headers;
    const normHeaders = headers.map(normalizeHeaderCell);
    const colCount = headers.length;
    const bannerRows = tpl.bannerRows;

    // Extract fallback ASSY NO from banner or metadata
    let fallbackAssyNo = exportRows.find((r) => r?.meta?.assyNo)?.meta?.assyNo || '';
    if (!fallbackAssyNo) {
        for (const br of bannerRows) {
            for (let c = 0; c < br.length; c++) {
                if (normalizeHeaderCell(br[c]) === 'ASSY NO') {
                    const candidate = String(br[c + 2] || br[c + 1] || '').trim();
                    if (candidate && candidate !== ':') {
                        fallbackAssyNo = candidate;
                        break;
                    }
                }
            }
            if (fallbackAssyNo) break;
        }
    }

    // Sync TOTAL / CLOSE / OPEN counts in banner dynamically
    const totalCount = exportRows.length;
    const closeCount = exportRows.filter((r) => Boolean(r.completed)).length;
    const openCount = Math.max(0, totalCount - closeCount);
    const closePct = totalCount > 0 ? `${((closeCount / totalCount) * 100).toFixed(2)}%` : '0.00%';
    const openPct = totalCount > 0 ? `${((openCount / totalCount) * 100).toFixed(2)}%` : '0.00%';

    bannerRows.forEach((br) => {
        for (let c = 0; c < br.length; c++) {
            const label = normalizeHeaderCell(br[c]);
            if (label === 'TOTAL') {
                br[c + 1] = String(totalCount);
            } else if (label === 'CLOSE') {
                br[c + 1] = String(closeCount);
                br[c + 2] = closePct;
            } else if (label === 'OPEN') {
                br[c + 1] = String(openCount);
                br[c + 2] = openPct;
            }
        }
    });

    const isNumericField = (nh) => nh === 'NO' || nh === 'C-LENGTH' || nh === 'CCT NO';
    const isCenterField = (nh) => ['NO', 'FROM', 'TO', 'CCT NO', 'KIND', 'SIZE', 'COLOR', 'COLOP', 'C-LENGTH', 'J-DWG'].includes(nh);

    const makeCellXml = (rNum, cIdx, rawVal, styleId, forceString = false) => {
        const ref = `${colIdxToExcelLetter(cIdx)}${rNum}`;
        const val = rawVal === undefined || rawVal === null ? '' : String(rawVal);
        if (val === '' && styleId === 0) return '';
        if (!forceString && val !== '' && /^-?\d+(?:\.\d+)?$/.test(val) && !/^0\d/.test(val)) {
            return `<c r="${ref}" s="${styleId}"><v>${val}</v></c>`;
        }
        return `<c r="${ref}" t="inlineStr" s="${styleId}"><is><t xml:space="preserve">${escapeXml(val)}</t></is></c>`;
    };

    const sheetRowXmls = [];

    // 1. Banner Rows (rows 1 .. bannerRows.length)
    bannerRows.forEach((br, rIdx) => {
        const rNum = rIdx + 1;
        const cells = [];
        const maxC = Math.max(br.length, colCount);
        let hasModifLegend = false;
        let modifCol = -1;
        for (let c = 0; c < maxC; c++) {
            if (String(br[c] || '').trim() === '= Modif') {
                hasModifLegend = true;
                modifCol = c;
            }
        }

        for (let c = 0; c < maxC; c++) {
            const v = br[c] === undefined || br[c] === null ? '' : String(br[c]);
            const trimmed = v.trim();
            if (hasModifLegend && c === modifCol - 1 && !trimmed) {
                cells.push(makeCellXml(rNum, c, '', 8, true));
                continue;
            }
            if (!trimmed) continue;

            let styleId = 6;
            if (/^FRM-/i.test(trimmed)) styleId = 7;
            else if (/PPCS/i.test(trimmed)) styleId = 4;
            else if (c <= 2 && ['ASSY NO', 'CUSTOMER', 'MODEL', 'QTY CCT', 'DATE', ':'].includes(trimmed.toUpperCase())) styleId = 5;
            else if (['TOTAL', 'CLOSE', 'OPEN'].includes(trimmed.toUpperCase())) styleId = 5;

            cells.push(makeCellXml(rNum, c, v, styleId, trimmed.endsWith('%') || trimmed.includes('/')));
        }
        const ht = bannerRows.length > 2 && rIdx === 1 ? ' ht="24" customHeight="1"' : ' ht="16.5" customHeight="1"';
        sheetRowXmls.push(`<row r="${rNum}"${ht}>${cells.join('')}</row>`);
    });

    // 2. Header Row
    const headerRowNum = bannerRows.length + 1;
    const headerCellsXml = normHeaders.map((nh, cIdx) => {
        const styleId = getPpcsHeaderStyleIndex(nh);
        return makeCellXml(headerRowNum, cIdx, headers[cIdx], styleId, true);
    }).join('');
    sheetRowXmls.push(`<row r="${headerRowNum}" ht="21" customHeight="1">${headerCellsXml}</row>`);

    // 3. Data Rows
    const firstDataRowNum = headerRowNum + 1;
    exportRows.forEach((rawRow, idx) => {
        const rNum = firstDataRowNum + idx;
        const fields = extractStructuredPpcsFieldsFromRow(rawRow, idx, fallbackAssyNo);
        const cells = normHeaders.map((nh, cIdx) => {
            const val = fields[nh] !== undefined ? fields[nh] : '';
            const styleId = isCenterField(nh) ? 10 : 9;
            const forceStr = !isNumericField(nh) || (nh === 'CCT NO' && !/^\d+$/.test(String(val)));
            return makeCellXml(rNum, cIdx, val, styleId, forceStr);
        }).join('');
        const lineCount = Math.max(
            1,
            String(fields['TERM-F'] || '').split('\n').length,
            String(fields['TERM-R'] || '').split('\n').length
        );
        const rowHt = Math.max(17, lineCount * 14);
        sheetRowXmls.push(`<row r="${rNum}" ht="${rowHt}" customHeight="1">${cells}</row>`);
    });

    const lastDataRowNum = Math.max(headerRowNum, firstDataRowNum + exportRows.length - 1);
    const lastColLetter = colIdxToExcelLetter(Math.max(0, colCount - 1));

    const DEFAULT_COL_WIDTHS = {
        NO: 6, 'ASSY NO': 16, FROM: 8, TO: 8, 'CCT NO': 9, KIND: 9, SIZE: 7,
        COLOR: 9, COLOP: 9, WIRE: 16, 'C-LENGTH': 10, BASE: 8, 'J-DWG': 10,
        'S-DWG': 8, 'WIRE SHIELD': 12, 'H-DWG': 8, TWIST: 8,
        'TERM-F': 15, 'NOTE-F': 10, 'DC-F': 8, 'ACC-F1': 15, 'ACC-F2': 14, 'TUBE-F1': 24, 'MARK-F': 10,
        'TERM-R': 15, 'NOTE-R': 10, 'DC-R': 8, 'ACC-R1': 15, 'ACC-R2': 14, 'TUBE-R1': 24, 'MARK-R': 10
    };
    const colsXml = `<cols>${normHeaders.map((nh, idx) => {
        const w = DEFAULT_COL_WIDTHS[nh] || 12;
        return `<col min="${idx + 1}" max="${idx + 1}" width="${w}" customWidth="1"/>`;
    }).join('')}</cols>`;

    const sheetXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
        + `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">`
        + `<sheetViews><sheetView showGridLines="0" workbookViewId="0">`
        + `<pane ySplit="${headerRowNum}" topLeftCell="A${firstDataRowNum}" activePane="bottomLeft" state="frozen"/>`
        + `</sheetView></sheetViews>`
        + `<sheetFormatPr defaultRowHeight="16.5"/>`
        + colsXml
        + `<sheetData>${sheetRowXmls.join('')}</sheetData>`
        + `<autoFilter ref="A${headerRowNum}:${lastColLetter}${lastDataRowNum}"/>`
        + `<pageMargins left="0.3" right="0.3" top="0.4" bottom="0.4" header="0.2" footer="0.2"/>`
        + `<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>`
        + `</worksheet>`;

    const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
        + `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">`
        + `<fonts count="3">`
        + `<font><sz val="10"/><name val="Arial"/></font>`
        + `<font><b/><sz val="10"/><name val="Arial"/></font>`
        + `<font><b/><sz val="18"/><name val="Arial"/></font>`
        + `</fonts>`
        + `<fills count="6">`
        + `<fill><patternFill patternType="none"/></fill>`
        + `<fill><patternFill patternType="gray125"/></fill>`
        + `<fill><patternFill patternType="solid"><fgColor rgb="FFCCFFFF"/></patternFill></fill>`
        + `<fill><patternFill patternType="solid"><fgColor rgb="FF99CCFF"/></patternFill></fill>`
        + `<fill><patternFill patternType="solid"><fgColor rgb="FF00CCFF"/></patternFill></fill>`
        + `<fill><patternFill patternType="solid"><fgColor rgb="FF00FF00"/></patternFill></fill>`
        + `</fills>`
        + `<borders count="3">`
        + `<border><left/><right/><top/><bottom/><diagonal/></border>`
        + `<border><left style="thin"><color rgb="FF000000"/></left><right style="thin"><color rgb="FF000000"/></right><top style="thin"><color rgb="FF000000"/></top><bottom style="thin"><color rgb="FF000000"/></bottom><diagonal/></border>`
        + `<border><left style="double"><color rgb="FF000000"/></left><right style="double"><color rgb="FF000000"/></right><top style="double"><color rgb="FF000000"/></top><bottom style="double"><color rgb="FF000000"/></bottom><diagonal/></border>`
        + `</borders>`
        + `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>`
        + `<cellXfs count="11">`
        + `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>` // 0 default
        + `<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>` // 1 header #CCFFFF
        + `<xf numFmtId="0" fontId="1" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>` // 2 header #99CCFF
        + `<xf numFmtId="0" fontId="1" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>` // 3 header #00CCFF
        + `<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>` // 4 PPCS MANUAL
        + `<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>` // 5 bold label
        + `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>` // 6 banner value
        + `<xf numFmtId="0" fontId="0" fillId="0" borderId="2" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>` // 7 FRM box
        + `<xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFill="1" applyBorder="1"/>` // 8 legend green
        + `<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>` // 9 data left
        + `<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>` // 10 data center
        + `</cellXfs>`
        + `</styleSheet>`;

    const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
        + `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
        + `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`
        + `<Default Extension="xml" ContentType="application/xml"/>`
        + `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>`
        + `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>`
        + `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
        + `</Types>`;

    const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
        + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
        + `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>`
        + `</Relationships>`;

    const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
        + `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">`
        + `<sheets><sheet name="${escapeXml(sheetName)}" sheetId="1" r:id="rId1"/></sheets>`
        + `</workbook>`;

    const workbookRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
        + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
        + `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>`
        + `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`
        + `</Relationships>`;

    zip.file('[Content_Types].xml', contentTypesXml);
    zip.file('_rels/.rels', rootRelsXml);
    zip.file('xl/workbook.xml', workbookXml);
    zip.file('xl/_rels/workbook.xml.rels', workbookRelsXml);
    zip.file('xl/styles.xml', stylesXml);
    zip.file('xl/worksheets/sheet1.xml', sheetXml);

    return { zip, rowCount: exportRows.length, closeCount, openCount, jointCount: jointCodes.size };
}

async function exportExcelPpcs() {
    if (typeof JSZip === 'undefined') {
        showToast('ZIP/EXCEL LIBRARY BELUM SIAP');
        return;
    }
    if (appState.isExporting) {
        showToast('SEDANG MEMPROSES EXPORT...');
        return;
    }
    if (!hasAnyDrawingData()) {
        showToast('CANVAS MASIH KOSONG');
        return;
    }

    const filename = await promptExportFilename({
        title: 'Export Excel PPCS (.xlsx)',
        subtitle: 'Format PPCS lengkap siap edit ulang (termasuk status Close/Open & revisi)',
        ext: '.xlsx'
    });
    if (!filename) return;

    appState.isExporting = true;
    showToast('MEMBUAT FILE EXCEL PPCS...');
    await yieldToMain(10);
    try {
        const { zip, rowCount, closeCount } = buildPpcsXlsxZip(appState.rows, appState.ppcsTemplate, appState.dwgName);
        const blob = await zip.generateAsync({
            type: 'blob',
            mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            compression: 'DEFLATE',
            compressionOptions: { level: 6 }
        });
        const url = URL.createObjectURL(blob);
        const link = document.createElement('a');
        link.href = url;
        link.download = filename;
        link.click();
        setTimeout(() => URL.revokeObjectURL(url), 2500);
        showToast(`EXPORTED PPCS ${rowCount} CCT (${closeCount} COMPLETE) → ${filename}`);
    } catch (err) {
        console.error(err);
        showToast('GAGAL EXPORT EXCEL PPCS');
    } finally {
        appState.isExporting = false;
    }
}

// ==========================================
// ULTRA-COMPACT .EJD PROJECT FORMAT (BYTES)
// ==========================================
const EJD_META_KEYS = [
    'no', 'assyNo', 'cct', 'len', 'kind', 'size', 'color', 'base',
    'sDwg', 'wireShield', 'hDwg', 'twist', 'termF', 'accF', 'tubeF',
    'noteF', 'dcF', 'markF', 'termR', 'accR', 'tubeR', 'noteR', 'dcR', 'markR'
];
const EJD_ARRAY_META_KEYS = new Set(['termF', 'accF', 'tubeF', 'noteF', 'termR', 'accR', 'tubeR', 'noteR']);

function trimCompactTuple(arr) {
    let end = arr.length;
    while (end > 0 && (arr[end - 1] === 0 || arr[end - 1] === '' || arr[end - 1] === null || arr[end - 1] === undefined)) {
        end--;
    }
    return arr.slice(0, end);
}

function buildCompactEjdPayload(sourceState = null) {
    const src = sourceState || appState;
    const st = [''];
    const stMap = new Map([['', 0]]);
    const intern = (val) => {
        const s = val === undefined || val === null ? '' : String(val);
        if (stMap.has(s)) return stMap.get(s);
        const idx = st.length;
        st.push(s);
        stMap.set(s, idx);
        return idx;
    };

    const encodeMeta = (meta) => {
        if (!meta || typeof meta !== 'object') return 0;
        const arr = EJD_META_KEYS.map((k) => {
            const v = meta[k];
            if (EJD_ARRAY_META_KEYS.has(k)) {
                if (!Array.isArray(v) || v.length === 0) return 0;
                return v.map((x) => intern(x));
            }
            return v ? intern(v) : 0;
        });
        const trimmed = trimCompactTuple(arr);
        return trimmed.length > 0 ? trimmed : 0;
    };

    const compactRows = (src.rows || []).map((r) => trimCompactTuple([
        intern(r.termF || ''),
        intern(r.from || ''),
        intern(r.to || ''),
        intern(r.termR || ''),
        intern(r.wireColor || ''),
        intern(r.bridgeSpec || ''),
        intern(r.jDwg || ''),
        r.completed ? 1 : 0,
        encodeMeta(r.meta)
    ]));

    let compactTpl = 0;
    if (src.ppcsTemplate && Array.isArray(src.ppcsTemplate.headers)) {
        const tSheet = intern(src.ppcsTemplate.sheetName || 'PPCS');
        const tHeaders = src.ppcsTemplate.headers.map((h) => intern(h));
        const tBanner = (src.ppcsTemplate.bannerRows || []).map((br) => {
            const rowIds = Array.isArray(br) ? trimCompactTuple(br.map((c) => intern(c))) : [];
            return rowIds;
        });
        compactTpl = [tSheet, tHeaders, tBanner];
    }

    const collapsed = Array.from(src.collapsedGroups || []);

    return trimCompactTuple([
        1, // format version
        src.dwgName || '',
        src.theme || 'white',
        src.sectionMode === 'split-all' ? 1 : 0,
        src.bridgeAlign === 'middle' ? 1 : (src.bridgeAlign === 'bottom' ? 2 : 0),
        src.showGrid === false ? 0 : 1,
        collapsed,
        compactTpl,
        st,
        compactRows
    ]);
}

function hydrateCompactEjdPayload(rawArr) {
    if (!Array.isArray(rawArr) || rawArr[0] !== 1) {
        throw new Error('Format .ejd tidak dikenali');
    }
    const st = Array.isArray(rawArr[8]) ? rawArr[8] : [''];
    const lookup = (idx) => (typeof idx === 'number' && idx >= 0 && idx < st.length) ? String(st[idx] ?? '') : '';

    const decodeMeta = (cMeta) => {
        if (!Array.isArray(cMeta) || cMeta.length === 0) return null;
        const meta = {};
        EJD_META_KEYS.forEach((k, i) => {
            const val = i < cMeta.length ? cMeta[i] : 0;
            if (EJD_ARRAY_META_KEYS.has(k)) {
                meta[k] = Array.isArray(val) ? val.map(lookup).filter(Boolean) : [];
            } else {
                meta[k] = typeof val === 'number' ? lookup(val) : '';
            }
        });
        return meta;
    };

    const rawRows = Array.isArray(rawArr[9]) ? rawArr[9] : [];
    const rows = rawRows.map((tup) => {
        if (!Array.isArray(tup)) return null;
        return {
            id: generateId(),
            termF: lookup(tup[0] || 0),
            from: lookup(tup[1] || 0),
            to: lookup(tup[2] || 0),
            termR: lookup(tup[3] || 0),
            wireColor: lookup(tup[4] || 0),
            bridgeSpec: lookup(tup[5] || 0),
            jDwg: lookup(tup[6] || 0),
            completed: Boolean(tup[7]),
            meta: decodeMeta(tup[8])
        };
    }).filter(Boolean);

    let ppcsTemplate = null;
    const rawTpl = rawArr[7];
    if (Array.isArray(rawTpl) && Array.isArray(rawTpl[1])) {
        ppcsTemplate = {
            sheetName: lookup(rawTpl[0] || 0) || 'PPCS',
            headers: rawTpl[1].map(lookup),
            bannerRows: Array.isArray(rawTpl[2]) ? rawTpl[2].map((br) => (Array.isArray(br) ? br.map(lookup) : [])) : []
        };
    }

    const theme = ['white', 'black', 'green', 'blueprint'].includes(rawArr[2]) ? rawArr[2] : 'white';
    const sectionMode = rawArr[3] === 1 ? 'split-all' : 'merge';
    const bridgeAlign = rawArr[4] === 1 ? 'middle' : (rawArr[4] === 2 ? 'bottom' : 'top');
    const showGrid = rawArr[5] !== 0;
    const collapsedGroups = Array.isArray(rawArr[6]) ? rawArr[6].map(String) : [];

    return {
        dwgName: String(rawArr[1] || ''),
        theme,
        sectionMode,
        bridgeAlign,
        showGrid,
        collapsedGroups,
        ppcsTemplate,
        rows
    };
}

async function encodeCompactEjdBytes(sourceState = null) {
    const payload = buildCompactEjdPayload(sourceState);
    const jsonBytes = new TextEncoder().encode(JSON.stringify(payload));

    if (typeof CompressionStream === 'function') {
        const cs = new CompressionStream('deflate-raw');
        const writer = cs.writable.getWriter();
        writer.write(jsonBytes);
        writer.close();
        const compressedBuf = await new Response(cs.readable).arrayBuffer();
        const comp = new Uint8Array(compressedBuf);
        const out = new Uint8Array(4 + comp.length);
        out[0] = 0x45; // E
        out[1] = 0x4A; // J
        out[2] = 0x44; // D
        out[3] = 0x31; // 1 (raw deflate)
        out.set(comp, 4);
        return out;
    }

    if (typeof JSZip !== 'undefined') {
        const z = new JSZip();
        z.file('d', jsonBytes);
        const zBytes = await z.generateAsync({ type: 'uint8array', compression: 'DEFLATE', compressionOptions: { level: 9 } });
        const out = new Uint8Array(4 + zBytes.length);
        out[0] = 0x45;
        out[1] = 0x4A;
        out[2] = 0x44;
        out[3] = 0x5A; // Z (zip-deflate fallback)
        out.set(zBytes, 4);
        return out;
    }

    return jsonBytes;
}

async function decodeCompactEjdBytes(bytes) {
    if (!(bytes instanceof Uint8Array) || bytes.length < 2) {
        throw new Error('File .ejd kosong atau rusak');
    }
    const isEjd1 = bytes.length >= 4 && bytes[0] === 0x45 && bytes[1] === 0x4A && bytes[2] === 0x44 && bytes[3] === 0x31;
    const isEjdz = bytes.length >= 4 && bytes[0] === 0x45 && bytes[1] === 0x4A && bytes[2] === 0x44 && bytes[3] === 0x5A;

    let jsonText = '';
    if (isEjd1) {
        const body = bytes.subarray(4);
        if (typeof DecompressionStream === 'function') {
            const ds = new DecompressionStream('deflate-raw');
            const writer = ds.writable.getWriter();
            writer.write(body);
            writer.close();
            const decompBuf = await new Response(ds.readable).arrayBuffer();
            jsonText = new TextDecoder().decode(decompBuf);
        } else {
            throw new Error('Browser tidak mendukung DecompressionStream deflate-raw');
        }
    } else if (isEjdz) {
        if (typeof JSZip === 'undefined') {
            throw new Error('JSZip tidak tersedia untuk membuka .ejd');
        }
        const z = await JSZip.loadAsync(bytes.subarray(4));
        const entry = z.file('d');
        if (!entry) throw new Error('Data internal .ejd tidak ditemukan');
        jsonText = await entry.async('string');
    } else {
        jsonText = new TextDecoder().decode(bytes);
    }

    const parsed = JSON.parse(jsonText);
    return hydrateCompactEjdPayload(parsed);
}

function formatByteSize(byteCount) {
    const b = Math.max(0, Number(byteCount) || 0);
    if (b < 1024) return `${b} B`;
    if (b < 1024 * 1024) return `${(b / 1024).toFixed(2)} KB`;
    return `${(b / (1024 * 1024)).toFixed(2)} MB`;
}

async function exportEjdFile() {
    if (appState.isExporting) {
        showToast('SEDANG MEMPROSES EXPORT...');
        return;
    }
    if (!hasAnyDrawingData()) {
        showToast('CANVAS MASIH KOSONG');
        return;
    }

    const filename = await promptExportFilename({
        title: 'Save Project (.ejd)',
        subtitle: 'Simpan seluruh drawing, tabel, PPCS metadata & status setting dalam 1 file ringkas',
        ext: '.ejd'
    });
    if (!filename) return;

    appState.isExporting = true;
    try {
        const ejdBytes = await encodeCompactEjdBytes();
        const blob = new Blob([ejdBytes], { type: 'application/octet-stream' });
        const url = URL.createObjectURL(blob);
        const link = document.createElement('a');
        link.href = url;
        link.download = filename;
        link.click();
        setTimeout(() => URL.revokeObjectURL(url), 2500);
        showToast(`SAVED ${filename} (${formatByteSize(ejdBytes.length)})`);
    } catch (err) {
        console.error(err);
        showToast('GAGAL MENYIMPAN FILE .EJD');
    } finally {
        appState.isExporting = false;
    }
}

async function importEjdFileBytes(bytes, fileName = '', fallbackDwgName = '') {
    const project = await decodeCompactEjdBytes(bytes);

    appState.selectedSectionCode = null;
    appState.selectedRowId = null;
    appState.hoveredCctTarget = null;
    appState.cctHoverTargets = [];
    appState.ppcsTemplate = project.ppcsTemplate || null;
    appState.sectionMode = project.sectionMode === 'split-all' ? 'split-all' : 'merge';
    appState.bridgeAlign = ['top', 'middle', 'bottom'].includes(project.bridgeAlign) ? project.bridgeAlign : 'top';
    appState.showGrid = project.showGrid !== false;

    applyThemeToDocument(project.theme || 'white');
    const gridCb = document.getElementById('toggleGridCheckbox');
    if (gridCb) gridCb.checked = appState.showGrid;
    syncSectionModeUI();
    syncBridgeAlignUI();

    setDwgName(project.dwgName || fallbackDwgName || extractBaseNameFromFilename(fileName), false);

    appState.rows = project.rows.length > 0
        ? project.rows
        : [{ id: generateId(), termF: '', from: '', to: '', termR: '', wireColor: '', completed: false }];

    appState.collapsedGroups = new Set(Array.isArray(project.collapsedGroups) ? project.collapsedGroups : []);
    if (appState.collapsedGroups.size === 0 && appState.rows.length > 0) {
        collapseAllTableGroups(false);
    }

    refreshUI();
    fitView();
    syncTableSearchHighlights();
    syncTableSelectionHighlights();
    saveWorkspaceToStorage();

    const completedCount = appState.rows.filter((r) => Boolean(r.completed)).length;
    showToast(`OPENED ${fileName || '.EJD'} (${appState.rows.length} CCT · ${completedCount} COMPLETE · ${formatByteSize(bytes.length)})`);
}

// ==========================================
// BATCH EXCEL (PPCS / JOINT / SHEET1) -> .EJD CONVERTER
// ==========================================
const batchConvertState = {
    items: [],
    isRunning: false,
    progressPct: 0,
    progressText: ''
};

function readFileContentPromise(file, mode = 'arraybuffer') {
    if (mode === 'text' && typeof file.text === 'function') {
        return file.text();
    }
    if (mode !== 'text' && typeof file.arrayBuffer === 'function') {
        return file.arrayBuffer();
    }
    return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = (ev) => resolve(ev.target.result);
        reader.onerror = () => reject(reader.error || new Error('Gagal membaca file'));
        if (mode === 'text') reader.readAsText(file);
        else reader.readAsArrayBuffer(file);
    });
}

function dedupeBatchEjdFilename(baseName, usedLowerNamesSet) {
    const cleanBase = sanitizeFilenameBase(baseName, '.ejd', 'Drawing');
    let candidateBase = cleanBase;
    let candidateName = `${candidateBase}.ejd`;
    let suffix = 2;
    while (usedLowerNamesSet.has(candidateName.toLowerCase())) {
        candidateBase = `${cleanBase} (${suffix})`;
        candidateName = `${candidateBase}.ejd`;
        suffix++;
    }
    usedLowerNamesSet.add(candidateName.toLowerCase());
    return {
        dwgName: cleanBase,
        outputName: candidateName
    };
}

function getBatchSheetPriorityList(workbook) {
    const names = Array.isArray(workbook?.SheetNames) ? workbook.SheetNames : [];
    if (names.length === 0) return [];

    const primary = selectWorkbookTargetSheet(workbook)?.sheetName;
    const scoreName = (name) => {
        const up = String(name || '').trim().toUpperCase();
        if (name === primary) return 0;
        if (up === 'JOINT') return 1;
        if (/(?:^|[\s_\-.])JOINT(?:$|[\s_\-.])/i.test(up)) return 2;
        if (up === 'PPCS') return 3;
        if (/(?:^|[\s_\-.])PPCS(?:$|[\s_\-.])/i.test(up)) return 4;
        if (/^SHEET\s*1$/i.test(up)) return 5;
        return 6;
    };

    return [...names].sort((a, b) => scoreName(a) - scoreName(b));
}

async function resolveWorkbookToParsedBatchData(workbook, jobId) {
    const candidates = getBatchSheetPriorityList(workbook);
    if (candidates.length === 0) {
        return { error: 'Workbook tidak memiliki sheet' };
    }

    let firstValidLayoutInfo = null;
    for (const sheetName of candidates) {
        if (jobId !== appState.batchJobId) return { cancelled: true };
        const ws = workbook.Sheets[sheetName];
        if (!ws || !ws['!ref']) continue;

        const matrix = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
        if (!Array.isArray(matrix) || matrix.length === 0) continue;

        const layout = findSpreadsheetLayout(matrix, false);
        if (!layout) continue;

        const parsed = await parseSpreadsheetMatrixToRows(matrix, {
            isClipboardPaste: false,
            jobId,
            isCancelled: (id) => id !== appState.batchJobId
        });
        if (parsed.cancelled) return { cancelled: true };

        if (parsed.rows.length > 0) {
            return {
                sheetName,
                matrix,
                layout,
                rows: parsed.rows,
                formatLabel: parsed.formatLabel || layout.formatLabel || 'EXCEL'
            };
        }

        if (!firstValidLayoutInfo) {
            firstValidLayoutInfo = { sheetName, layout };
        }
    }

    if (firstValidLayoutInfo) {
        return {
            error: firstValidLayoutInfo.layout.jDwgIdx !== -1
                ? `Sheet "${firstValidLayoutInfo.sheetName}" tidak memiliki baris Joint / J-DWG valid`
                : `Sheet "${firstValidLayoutInfo.sheetName}" kosong`
        };
    }

    return { error: 'Header kolom FROM & TO tidak ditemukan (PPCS / JOINT / Sheet 1)' };
}

async function convertSingleBatchFile(file, usedLowerNamesSet, jobId, onSubProgress = null) {
    const fileName = String(file?.name || 'Untitled');
    const isCsv = /\.csv$/i.test(fileName);
    const isExcel = /\.(xlsx|xls)$/i.test(fileName);

    if (!isCsv && !isExcel) {
        return { ok: false, error: 'Format tidak didukung (gunakan .xlsx, .xls, atau .csv)' };
    }
    if (isExcel && typeof XLSX === 'undefined') {
        return { ok: false, error: 'Library Excel (XLSX) belum siap' };
    }

    const baseName = extractBaseNameFromFilename(fileName) || 'Drawing';
    const { dwgName, outputName } = dedupeBatchEjdFilename(baseName, usedLowerNamesSet);

    let resolvedSheetName = '';
    let matrix = null;
    let layout = null;
    let parsedRows = [];
    let formatLabel = '';

    if (isCsv) {
        if (typeof onSubProgress === 'function') onSubProgress('Membaca CSV...');
        const text = await readFileContentPromise(file, 'text');
        if (jobId !== appState.batchJobId) return { cancelled: true };

        matrix = await parseCsvToMatrixChunked(
            String(text || ''),
            jobId,
            null,
            (id) => id !== appState.batchJobId
        );
        if (!matrix || jobId !== appState.batchJobId) return { cancelled: true };
        if (matrix.length === 0) return { ok: false, error: 'File CSV kosong' };

        layout = findSpreadsheetLayout(matrix, false);
        if (!layout) {
            return { ok: false, error: 'Header kolom FROM & TO tidak ditemukan' };
        }
        const parsed = await parseSpreadsheetMatrixToRows(matrix, {
            isClipboardPaste: false,
            jobId,
            isCancelled: (id) => id !== appState.batchJobId
        });
        if (parsed.cancelled) return { cancelled: true };
        if (parsed.rows.length === 0) {
            return { ok: false, error: 'Tidak ada baris Joint / CCT yang valid' };
        }
        parsedRows = parsed.rows;
        resolvedSheetName = 'CSV';
        formatLabel = parsed.formatLabel || 'PPCS';
    } else {
        if (typeof onSubProgress === 'function') onSubProgress('Membuka Excel & mendeteksi sheet...');
        const buf = await readFileContentPromise(file, 'arraybuffer');
        if (jobId !== appState.batchJobId) return { cancelled: true };

        const workbook = XLSX.read(new Uint8Array(buf), {
            type: 'array',
            cellStyles: false,
            cellHTML: false,
            cellFormula: false,
            sheetStubs: false
        });
        const resolved = await resolveWorkbookToParsedBatchData(workbook, jobId);
        if (resolved.cancelled) return { cancelled: true };
        if (resolved.error) return { ok: false, error: resolved.error };

        resolvedSheetName = resolved.sheetName;
        matrix = resolved.matrix;
        layout = resolved.layout;
        parsedRows = resolved.rows;
        formatLabel = resolved.formatLabel;
    }

    if (jobId !== appState.batchJobId) return { cancelled: true };
    if (typeof onSubProgress === 'function') onSubProgress('Mengemas ke .ejd...');

    const ppcsTemplate = extractPpcsTemplateFromMatrix(
        matrix,
        layout,
        resolvedSheetName === 'CSV' ? 'PPCS' : (resolvedSheetName || 'PPCS')
    );

    const activeSectionMode = appState.sectionMode === 'split-all' ? 'split-all' : 'merge';
    const fullModel = parseTableModel(parsedRows, activeSectionMode);
    const groups = getGroupedTableRows(fullModel.jointsList, fullModel.jointCodes, fullModel.clusters, parsedRows);

    const projectSnapshot = {
        dwgName,
        theme: appState.theme || 'white',
        sectionMode: activeSectionMode,
        bridgeAlign: ['top', 'middle', 'bottom'].includes(appState.bridgeAlign) ? appState.bridgeAlign : 'top',
        showGrid: appState.showGrid !== false,
        collapsedGroups: groups.map((g) => g.code),
        ppcsTemplate,
        rows: parsedRows
    };

    const ejdBytes = await encodeCompactEjdBytes(projectSnapshot);
    if (jobId !== appState.batchJobId) return { cancelled: true };

    return {
        ok: true,
        dwgName,
        outputName,
        sheetName: resolvedSheetName,
        formatLabel,
        rowCount: parsedRows.length,
        sectionCount: groups.length,
        ejdBytes,
        byteLength: ejdBytes.length
    };
}

function updateBatchConvertModalUI() {
    const summaryBar = document.getElementById('batchSummaryBar');
    const statTotal = document.getElementById('batchStatTotal');
    const statDone = document.getElementById('batchStatDone');
    const statError = document.getElementById('batchStatError');
    const statBytes = document.getElementById('batchStatBytes');
    const progressWrap = document.getElementById('batchProgressWrap');
    const progressLabel = document.getElementById('batchProgressLabel');
    const progressPct = document.getElementById('batchProgressPercent');
    const progressFill = document.getElementById('batchProgressFill');
    const progressTrack = document.getElementById('batchProgressBarTrack');
    const listEl = document.getElementById('batchFileList');
    const btnClear = document.getElementById('btnBatchClearList');
    const btnCancel = document.getElementById('btnBatchCancel');
    const btnDownloadZip = document.getElementById('btnBatchDownloadZip');
    const zipLabel = document.getElementById('batchDownloadZipLabel');

    const items = batchConvertState.items;
    const totalCount = items.length;
    const doneItems = items.filter((it) => it.status === 'done');
    const errorCount = items.filter((it) => it.status === 'error').length;
    const totalBytes = doneItems.reduce((acc, it) => acc + (it.byteLength || 0), 0);

    if (summaryBar) summaryBar.classList.toggle('hidden', totalCount === 0);
    if (statTotal) statTotal.textContent = `Total: ${totalCount}`;
    if (statDone) statDone.textContent = `Selesai: ${doneItems.length}`;
    if (statError) {
        statError.textContent = `Gagal: ${errorCount}`;
        statError.classList.toggle('hidden', errorCount === 0);
    }
    if (statBytes) statBytes.textContent = `Ukuran .ejd: ${formatByteSize(totalBytes)}`;

    if (progressWrap) {
        progressWrap.classList.toggle('hidden', !batchConvertState.isRunning && batchConvertState.progressPct === 0);
    }
    const clampedPct = Math.max(0, Math.min(100, Math.round(batchConvertState.progressPct || 0)));
    if (progressLabel) progressLabel.textContent = batchConvertState.progressText || 'Menyiapkan...';
    if (progressPct) progressPct.textContent = `${clampedPct}%`;
    if (progressFill) progressFill.style.width = `${clampedPct}%`;
    if (progressTrack) progressTrack.setAttribute('aria-valuenow', String(clampedPct));

    if (btnClear) {
        btnClear.classList.toggle('hidden', totalCount === 0 || batchConvertState.isRunning);
    }
    if (btnCancel) {
        btnCancel.classList.toggle('hidden', !batchConvertState.isRunning);
    }
    if (btnDownloadZip) {
        btnDownloadZip.disabled = batchConvertState.isRunning || doneItems.length === 0;
    }
    if (zipLabel) {
        zipLabel.textContent = doneItems.length > 0
            ? `Download Semua ZIP (${doneItems.length} .ejd)`
            : 'Download Semua (.zip)';
    }

    if (!listEl) return;
    if (totalCount === 0) {
        listEl.innerHTML = `<div class="batch-empty-state">Belum ada file dipilih. Anda dapat mengunggah puluhan file PPCS / JOINT / Sheet 1 sekaligus dalam sekali upload.</div>`;
        return;
    }

    listEl.innerHTML = items.map((it) => {
        const statusClass = `is-${it.status}`;
        const statusLabel = it.status === 'done'
            ? 'Selesai'
            : (it.status === 'processing'
                ? 'Memproses...'
                : (it.status === 'error' ? 'Gagal' : 'Menunggu'));

        let metaHtml = '';
        if (it.status === 'done') {
            const sheetBadge = it.sheetName === 'CSV'
                ? 'CSV'
                : `Sheet: ${escapeHtml(it.sheetName || 'Sheet1')}`;
            metaHtml = `
                <div class="batch-file-meta">
                    <span class="batch-tag">${sheetBadge}</span>
                    <span class="batch-tag">${escapeHtml(it.formatLabel || 'EXCEL')}</span>
                    <span>${it.rowCount} CCT · ${it.sectionCount} Sec</span>
                    <span class="batch-tag is-size font-mono-tech">${escapeHtml(formatByteSize(it.byteLength))}</span>
                </div>
            `;
        } else if (it.status === 'error') {
            metaHtml = `<div class="batch-error-msg">${escapeHtml(it.error || 'Gagal mengkonversi file')}</div>`;
        } else if (it.status === 'processing') {
            metaHtml = `<div class="batch-file-meta"><span>${escapeHtml(it.detailText || 'Mendeteksi sheet...')}</span></div>`;
        } else {
            metaHtml = `<div class="batch-file-meta"><span class="font-mono-tech">${escapeHtml(formatByteSize(it.file?.size || 0))}</span></div>`;
        }

        const outArrowHtml = it.outputName
            ? `<span class="batch-file-arrow">→</span><span class="batch-file-out font-mono-tech" title="${escapeHtml(it.outputName)}">${escapeHtml(it.outputName)}</span>`
            : '';

        const actionBtnsHtml = it.status === 'done'
            ? `
                <button type="button" class="batch-btn-mini" data-batch-open="${escapeHtml(it.id)}" title="Buka file .ejd ini ke Canvas">Buka</button>
                <button type="button" class="batch-btn-mini" data-batch-dl="${escapeHtml(it.id)}" title="Unduh ${escapeHtml(it.outputName)}">Unduh .ejd</button>
            `
            : `<span class="batch-status-badge ${statusClass}">${statusLabel}</span>`;

        return `
            <div class="batch-file-item ${statusClass}" data-batch-id="${escapeHtml(it.id)}">
                <div class="batch-file-main">
                    <div class="batch-file-names">
                        <span class="batch-file-src" title="${escapeHtml(it.fileName)}">${escapeHtml(it.fileName)}</span>
                        ${outArrowHtml}
                    </div>
                    ${metaHtml}
                </div>
                <div class="batch-file-actions">
                    ${actionBtnsHtml}
                </div>
            </div>
        `;
    }).join('');
}

async function runBatchConvertFiles(fileList) {
    const rawFiles = Array.from(fileList || []).filter(Boolean);
    if (rawFiles.length === 0) return;

    const jobId = ++appState.batchJobId;
    batchConvertState.isRunning = true;

    const usedNamesSet = new Set(
        batchConvertState.items
            .filter((it) => it.status === 'done' && it.outputName)
            .map((it) => it.outputName.toLowerCase())
    );

    const newItems = rawFiles.map((file, idx) => ({
        id: `batch_${Date.now()}_${idx}_${Math.random().toString(36).slice(2, 7)}`,
        file,
        fileName: file.name || `File_${idx + 1}`,
        outputName: '',
        dwgName: '',
        sheetName: '',
        formatLabel: '',
        rowCount: 0,
        sectionCount: 0,
        ejdBytes: null,
        byteLength: 0,
        status: 'pending',
        detailText: '',
        error: ''
    }));

    batchConvertState.items.push(...newItems);
    batchConvertState.progressPct = 4;
    batchConvertState.progressText = `Memulai konversi ${newItems.length} file...`;
    updateBatchConvertModalUI();

    for (let i = 0; i < newItems.length; i++) {
        if (jobId !== appState.batchJobId) break;
        const item = newItems[i];
        item.status = 'processing';
        item.detailText = 'Membaca file...';
        batchConvertState.progressText = `(${i + 1}/${newItems.length}) Mengkonversi ${item.fileName}...`;
        batchConvertState.progressPct = Math.round(((i + 0.15) / newItems.length) * 100);
        updateBatchConvertModalUI();
        await yieldToMain(0);

        try {
            const res = await convertSingleBatchFile(item.file, usedNamesSet, jobId, (stepMsg) => {
                if (jobId !== appState.batchJobId) return;
                item.detailText = stepMsg;
            });
            if (res.cancelled || jobId !== appState.batchJobId) break;

            if (res.ok) {
                item.status = 'done';
                item.dwgName = res.dwgName;
                item.outputName = res.outputName;
                item.sheetName = res.sheetName;
                item.formatLabel = res.formatLabel;
                item.rowCount = res.rowCount;
                item.sectionCount = res.sectionCount;
                item.ejdBytes = res.ejdBytes;
                item.byteLength = res.byteLength;
                item.error = '';
            } else {
                item.status = 'error';
                item.error = res.error || 'Format sheet tidak dikenali';
            }
        } catch (err) {
            console.error('Batch convert error:', err);
            item.status = 'error';
            item.error = err?.message ? String(err.message) : 'Gagal membaca file Excel / CSV';
        }

        batchConvertState.progressPct = Math.round(((i + 1) / newItems.length) * 100);
        updateBatchConvertModalUI();
        await yieldToMain(0);
    }

    if (jobId === appState.batchJobId) {
        batchConvertState.isRunning = false;
        const okCount = newItems.filter((it) => it.status === 'done').length;
        const failCount = newItems.filter((it) => it.status === 'error').length;
        batchConvertState.progressPct = 100;
        batchConvertState.progressText = failCount > 0
            ? `Selesai: ${okCount} berhasil · ${failCount} gagal`
            : `Selesai mengkonversi ${okCount} file ke .ejd`;
        updateBatchConvertModalUI();
        showToast(okCount > 0
            ? `BATCH SELESAI: ${okCount} FILE .EJD SIAP DIUNDUH`
            : 'TIDAK ADA FILE YANG BERHASIL DIKONVERSI');
    }
}

function downloadSingleBatchEjd(itemId) {
    const item = batchConvertState.items.find((it) => it.id === itemId && it.status === 'done' && it.ejdBytes);
    if (!item) return;
    const blob = new Blob([item.ejdBytes], { type: 'application/octet-stream' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = item.outputName;
    link.click();
    setTimeout(() => URL.revokeObjectURL(url), 2500);
    showToast(`DOWNLOADED ${item.outputName} (${formatByteSize(item.byteLength)})`);
}

async function downloadBatchEjdZip() {
    const doneItems = batchConvertState.items.filter((it) => it.status === 'done' && it.ejdBytes);
    if (doneItems.length === 0) {
        showToast('BELUM ADA FILE .EJD YANG SIAP DIUNDUH');
        return;
    }

    if (doneItems.length === 1) {
        downloadSingleBatchEjd(doneItems[0].id);
        return;
    }

    if (typeof JSZip === 'undefined') {
        showToast('LIBRARY ZIP BELUM TERSEDIA');
        return;
    }

    const zip = new JSZip();
    doneItems.forEach((it) => {
        zip.file(it.outputName, it.ejdBytes);
    });

    const blob = await zip.generateAsync({ type: 'blob' });
    const now = new Date();
    const pad2 = (n) => String(n).padStart(2, '0');
    const stamp = `${now.getFullYear()}${pad2(now.getMonth() + 1)}${pad2(now.getDate())}_${pad2(now.getHours())}${pad2(now.getMinutes())}`;
    const zipFilename = `Batch_EJD_${doneItems.length}_Files_${stamp}.zip`;

    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = zipFilename;
    link.click();
    setTimeout(() => URL.revokeObjectURL(url), 2500);
    showToast(`DOWNLOADED ${zipFilename} (${doneItems.length} .ejd)`);
}

async function openBatchItemOnCanvas(itemId) {
    const item = batchConvertState.items.find((it) => it.id === itemId && it.status === 'done' && it.ejdBytes);
    if (!item) return;
    closeBatchConvertModal();
    await importEjdFileBytes(item.ejdBytes, item.outputName, item.dwgName);
}

function openBatchConvertModal() {
    const backdrop = document.getElementById('batchConvertBackdrop');
    if (!backdrop) return;
    backdrop.classList.remove('hidden');
    updateBatchConvertModalUI();
}

function closeBatchConvertModal() {
    if (batchConvertState.isRunning) {
        appState.batchJobId++;
        batchConvertState.isRunning = false;
    }
    const backdrop = document.getElementById('batchConvertBackdrop');
    if (backdrop) backdrop.classList.add('hidden');
}

let saveWorkspaceTimer = null;

function saveWorkspaceToStorage() {
    try {
        const payload = {
            version: 1,
            dwgName: appState.dwgName || '',
            rows: appState.rows,
            ppcsTemplate: appState.ppcsTemplate || null,
            theme: appState.theme,
            sectionMode: appState.sectionMode,
            bridgeAlign: appState.bridgeAlign,
            showGrid: appState.showGrid,
            collapsedGroups: Array.from(appState.collapsedGroups)
        };
        localStorage.setItem(STORAGE_KEY, JSON.stringify(payload));
    } catch (err) {
        console.warn('Gagal menyimpan workspace ke localStorage:', err);
    }
}

function scheduleSaveWorkspace() {
    clearTimeout(saveWorkspaceTimer);
    saveWorkspaceTimer = setTimeout(() => {
        saveWorkspaceToStorage();
    }, 280);
}

function applyThemeToDocument(themeId) {
    const valid = ['white', 'black', 'green', 'blueprint'];
    const nextTheme = valid.includes(themeId) ? themeId : 'white';
    appState.theme = nextTheme;
    if (nextTheme === 'white') {
        document.documentElement.removeAttribute('data-theme');
    } else {
        document.documentElement.setAttribute('data-theme', nextTheme);
    }
    const sel = document.getElementById('themeSelect');
    if (sel) sel.value = nextTheme;
}

function setAppTheme(themeId, shouldSave = true) {
    applyThemeToDocument(themeId);
    // Refresh color swatches in table so dark/colored canvas wire overrides reflect in swatches too
    document.querySelectorAll('#cctTableBody tr[data-row-id]').forEach((tr) => {
        const swatch = tr.querySelector('.color-swatch');
        const input = tr.querySelector('.color-input');
        if (swatch && input) {
            swatch.style.background = getWireSwatchCss(input.value);
        }
    });
    renderDiagram();
    if (shouldSave) saveWorkspaceToStorage();
    const labels = {
        white: 'TEMA WHITE CAD',
        black: 'TEMA BLACK CAD',
        green: 'TEMA CUTTING MAT',
        blueprint: 'TEMA BLUEPRINT'
    };
    showToast(labels[appState.theme] || 'TEMA DIPERBARUI');
}

function restoreWorkspaceFromStorage() {
    let saved = null;
    try {
        const raw = localStorage.getItem(STORAGE_KEY);
        if (raw) saved = JSON.parse(raw);
    } catch (err) {
        console.warn('Gagal membaca localStorage:', err);
    }

    if (!saved || typeof saved !== 'object') {
        applyThemeToDocument('white');
        setDwgName('', false);
        syncSectionModeUI();
        syncBridgeAlignUI();
        clearAllData(true);
        return;
    }

    applyThemeToDocument(saved.theme || 'white');
    setDwgName(saved.dwgName || '', false);
    appState.ppcsTemplate = (saved.ppcsTemplate && typeof saved.ppcsTemplate === 'object') ? saved.ppcsTemplate : null;
    appState.sectionMode = saved.sectionMode === 'split-all' ? 'split-all' : 'merge';
    appState.bridgeAlign = ['top', 'middle', 'bottom'].includes(saved.bridgeAlign) ? saved.bridgeAlign : 'top';
    appState.showGrid = saved.showGrid !== false;

    const gridCb = document.getElementById('toggleGridCheckbox');
    if (gridCb) gridCb.checked = appState.showGrid;
    syncSectionModeUI();
    syncBridgeAlignUI();

    if (Array.isArray(saved.rows) && saved.rows.length > 0) {
        appState.rows = saved.rows.map((r) => ({
            id: r.id || generateId(),
            termF: String(r.termF ?? ''),
            from: String(r.from ?? ''),
            to: String(r.to ?? ''),
            termR: String(r.termR ?? ''),
            wireColor: String(r.wireColor ?? ''),
            bridgeSpec: r.bridgeSpec ? String(r.bridgeSpec) : '',
            jDwg: r.jDwg ? String(r.jDwg) : '',
            completed: Boolean(r.completed),
            meta: r.meta && typeof r.meta === 'object' ? r.meta : null
        }));

        if (Array.isArray(saved.collapsedGroups)) {
            appState.collapsedGroups = new Set(saved.collapsedGroups);
        } else {
            collapseAllTableGroups(false);
        }

        refreshUI();
        fitView();
    } else {
        clearAllData(true);
    }
}

function findJointWorldPositions(model = null) {
    const parsed = model || parseTableModel();
    const map = new Map();
    if (!parsed.jointsList || parsed.jointsList.length === 0) return map;
    const { positioned } = buildClusterGridLayout(parsed.clusters);
    positioned.forEach((layout) => {
        const startX = layout.boxX + layout.leftMargin;
        layout.colMetrics.forEach((cm, cIdx) => {
            const colX = startX + layout.colOffsets[cIdx];
            cm.stack.forEach((j, sIdx) => {
                map.set(j.code, { x: colX, y: layout.centerY + cm.yOffsets[sIdx] });
            });
        });
    });
    return map;
}

function captureCanvasViewportAnchor() {
    const posMap = findJointWorldPositions();
    if (posMap.size === 0) return null;

    let preferredCode = null;
    if (appState.selectedRowId) {
        const selRow = appState.rows.find((r) => r.id === appState.selectedRowId);
        if (selRow) {
            const fTok = splitEndpointTokens(selRow.from).find((tok) => posMap.has(tok));
            const tTok = splitEndpointTokens(selRow.to).find((tok) => posMap.has(tok));
            const jTok = splitEndpointTokens(selRow.jDwg || '').find((tok) => posMap.has(tok));
            preferredCode = fTok || tTok || jTok || null;
        }
    }
    if (!preferredCode && appState.selectedSectionCode) {
        const secTok = splitEndpointTokens(appState.selectedSectionCode).find((tok) => posMap.has(tok));
        if (secTok) preferredCode = secTok;
    }

    const viewCenterX = -appState.panX / Math.max(0.05, appState.zoom);
    const viewCenterY = -appState.panY / Math.max(0.05, appState.zoom);
    if (preferredCode && posMap.has(preferredCode)) {
        const p = posMap.get(preferredCode);
        const dx = p.x - viewCenterX;
        const dy = p.y - viewCenterY;
        // If selected joint is reasonably close to current viewport, anchor to it; otherwise anchor to viewport center joint
        const maxScreenDist = Math.max(canvas.clientWidth || 900, canvas.clientHeight || 600) * 0.8;
        if (Math.hypot(dx * appState.zoom, dy * appState.zoom) <= maxScreenDist) {
            return { jointCode: preferredCode, oldX: p.x, oldY: p.y };
        }
    }

    let closestCode = null;
    let closestDist = Infinity;
    posMap.forEach((p, code) => {
        const d = Math.hypot(p.x - viewCenterX, p.y - viewCenterY);
        if (d < closestDist) {
            closestDist = d;
            closestCode = code;
        }
    });
    if (!closestCode) return null;
    const p = posMap.get(closestCode);
    return { jointCode: closestCode, oldX: p.x, oldY: p.y };
}

function restoreCanvasViewportAnchor(anchor) {
    if (!anchor) return;
    const posMap = findJointWorldPositions();
    const nextPos = posMap.get(anchor.jointCode);
    if (!nextPos) return;
    appState.panX -= (nextPos.x - anchor.oldX) * appState.zoom;
    appState.panY -= (nextPos.y - anchor.oldY) * appState.zoom;
}

function syncSectionModeUI() {
    const mode = appState.sectionMode === 'split-all' ? 'split-all' : 'merge';
    const sel = document.getElementById('sectionModeSelect');
    if (sel) sel.value = mode;
}

function setSectionMode(mode) {
    const nextMode = mode === 'split-all' ? 'split-all' : 'merge';
    if (appState.sectionMode === nextMode) return;

    const anchor = captureCanvasViewportAnchor();
    const tableWrap = document.querySelector('.table-scroll-area') || document.getElementById('tableScrollContainer') || document.querySelector('.table-scroll');
    const prevScrollTop = tableWrap ? tableWrap.scrollTop : 0;

    // Preserve currently expanded vs collapsed sections across merge <-> split-all switch
    const prevModel = parseTableModel();
    const prevGroups = getGroupedTableRows(prevModel.jointsList, prevModel.jointCodes, prevModel.clusters);
    const expandedJoints = new Set();
    const knownJoints = new Set();
    prevGroups.forEach((g) => {
        const members = splitEndpointTokens(g.code);
        const isOpen = !appState.collapsedGroups.has(g.code);
        members.forEach((jc) => {
            knownJoints.add(jc);
            if (isOpen) expandedJoints.add(jc);
        });
    });
    const prevSelectedMembers = appState.selectedSectionCode ? splitEndpointTokens(appState.selectedSectionCode) : [];

    appState.sectionMode = nextMode;

    const nextModel = parseTableModel();
    const nextGroups = getGroupedTableRows(nextModel.jointsList, nextModel.jointCodes, nextModel.clusters);
    const nextCollapsed = new Set();
    nextGroups.forEach((g) => {
        const members = splitEndpointTokens(g.code);
        const hadExpanded = members.some((jc) => expandedJoints.has(jc));
        const hadKnown = members.some((jc) => knownJoints.has(jc));
        if (!hadExpanded && hadKnown) {
            nextCollapsed.add(g.code);
        }
    });
    appState.collapsedGroups = nextCollapsed;

    if (appState.selectedRowId) {
        const ownerGroup = nextGroups.find((g) => g.rows.some((r) => r.id === appState.selectedRowId));
        if (ownerGroup) {
            appState.selectedSectionCode = ownerGroup.code;
        }
    } else if (prevSelectedMembers.length > 0) {
        const matchedGroup = nextGroups.find((g) =>
            splitEndpointTokens(g.code).some((jc) => prevSelectedMembers.includes(jc))
        );
        if (matchedGroup) {
            appState.selectedSectionCode = matchedGroup.code;
        }
    }

    syncSectionModeUI();
    restoreCanvasViewportAnchor(anchor);
    refreshUI();
    if (tableWrap) {
        tableWrap.scrollTop = prevScrollTop;
    }
    saveWorkspaceToStorage();
    showToast(
        nextMode === 'split-all'
            ? 'MODE PISAH J-J: SECTION TERPISAH (TO/FROM Jx)'
            : 'MODE GABUNG: KOMA & JEMBATAN J-J DIGABUNG'
    );
}

function syncBridgeAlignUI() {
    const align = ['top', 'middle', 'bottom'].includes(appState.bridgeAlign) ? appState.bridgeAlign : 'top';
    const sel = document.getElementById('bridgeAlignSelect');
    if (sel) sel.value = align;
}

function setBridgeAlign(align) {
    const valid = ['top', 'middle', 'bottom'];
    const nextAlign = valid.includes(align) ? align : 'top';
    if (appState.bridgeAlign === nextAlign) return;

    const anchor = captureCanvasViewportAnchor();
    appState.bridgeAlign = nextAlign;
    syncBridgeAlignUI();
    restoreCanvasViewportAnchor(anchor);
    renderDiagram();
    saveWorkspaceToStorage();
    const toastLabels = {
        top: 'BRIDGE ATAS: J1 KIRI BAWAH → J2 KANAN ATAS',
        middle: 'BRIDGE TENGAH: SEJAJAR HORIZONTAL',
        bottom: 'BRIDGE BAWAH: J1 KIRI ATAS → J2 KANAN BAWAH'
    };
    showToast(toastLabels[nextAlign]);
}

// ==========================================
// EVENT BINDING & INITIALIZATION
// ==========================================
function bindEvents() {
    const dwgNameInput = document.getElementById('dwgNameInput');
    dwgNameInput?.addEventListener('input', (e) => {
        setDwgName(e.target.value, true);
    });
    dwgNameInput?.addEventListener('change', (e) => {
        const cleaned = sanitizeFilenameBase(e.target.value, '', '');
        e.target.value = cleaned;
        setDwgName(cleaned, true);
    });
    dwgNameInput?.addEventListener('keydown', (e) => {
        if (e.key === 'Enter') {
            e.preventDefault();
            dwgNameInput.blur();
        }
    });

    document.getElementById('btnTemplateXls')?.addEventListener('click', downloadExcelTemplate);
    document.getElementById('btnImportXls')?.addEventListener('click', () => {
        document.getElementById('excelFileInput')?.click();
    });
    document.getElementById('excelFileInput')?.addEventListener('change', handleExcelUpload);
    document.getElementById('btnBatchEjd')?.addEventListener('click', openBatchConvertModal);
    document.getElementById('btnLoadSample')?.addEventListener('click', loadSampleDiagram);
    document.getElementById('btnClearMarks')?.addEventListener('click', clearAllCompletedMarks);
    document.getElementById('btnClearAll')?.addEventListener('click', requestClearAllData);

    // Empty canvas start actions
    document.getElementById('btnEmptyTemplate')?.addEventListener('click', downloadExcelTemplate);
    document.getElementById('btnEmptyImport')?.addEventListener('click', () => {
        document.getElementById('excelFileInput')?.click();
    });
    document.getElementById('btnEmptyBatchEjd')?.addEventListener('click', openBatchConvertModal);
    document.getElementById('btnEmptySample')?.addEventListener('click', loadSampleDiagram);

    // Batch Convert Excel -> .ejd Modal events
    const batchBackdrop = document.getElementById('batchConvertBackdrop');
    const batchFileInput = document.getElementById('batchExcelFileInput');
    const batchDropzone = document.getElementById('batchDropzone');
    const batchFileList = document.getElementById('batchFileList');

    document.getElementById('btnBatchSelectFiles')?.addEventListener('click', (e) => {
        e.stopPropagation();
        batchFileInput?.click();
    });
    batchDropzone?.addEventListener('click', () => {
        batchFileInput?.click();
    });
    batchDropzone?.addEventListener('keydown', (e) => {
        if (e.key === 'Enter' || e.key === ' ') {
            e.preventDefault();
            batchFileInput?.click();
        }
    });
    batchDropzone?.addEventListener('dragover', (e) => {
        e.preventDefault();
        batchDropzone.classList.add('is-dragover');
    });
    batchDropzone?.addEventListener('dragleave', () => {
        batchDropzone.classList.remove('is-dragover');
    });
    batchDropzone?.addEventListener('drop', (e) => {
        e.preventDefault();
        batchDropzone.classList.remove('is-dragover');
        if (e.dataTransfer?.files?.length) {
            runBatchConvertFiles(e.dataTransfer.files);
        }
    });
    batchFileInput?.addEventListener('change', (e) => {
        if (e.target.files?.length) {
            runBatchConvertFiles(e.target.files);
        }
        e.target.value = '';
    });
    batchFileList?.addEventListener('click', (e) => {
        const dlBtn = e.target.closest('[data-batch-dl]');
        if (dlBtn) {
            downloadSingleBatchEjd(dlBtn.dataset.batchDl);
            return;
        }
        const openBtn = e.target.closest('[data-batch-open]');
        if (openBtn) {
            openBatchItemOnCanvas(openBtn.dataset.batchOpen);
        }
    });
    document.getElementById('btnBatchClearList')?.addEventListener('click', () => {
        if (batchConvertState.isRunning) return;
        batchConvertState.items = [];
        batchConvertState.progressPct = 0;
        batchConvertState.progressText = '';
        updateBatchConvertModalUI();
    });
    document.getElementById('btnBatchCancel')?.addEventListener('click', () => {
        appState.batchJobId++;
        batchConvertState.isRunning = false;
        batchConvertState.progressText = 'Proses batch dibatalkan oleh pengguna';
        batchConvertState.items.forEach((it) => {
            if (it.status === 'processing' || it.status === 'pending') {
                it.status = 'error';
                it.error = 'Dibatalkan';
            }
        });
        updateBatchConvertModalUI();
        showToast('PROSES BATCH DIBATALKAN');
    });
    document.getElementById('btnBatchDownloadZip')?.addEventListener('click', downloadBatchEjdZip);
    document.getElementById('btnCloseBatchModal')?.addEventListener('click', closeBatchConvertModal);
    document.getElementById('btnCloseBatchModalX')?.addEventListener('click', closeBatchConvertModal);
    batchBackdrop?.addEventListener('click', (e) => {
        if (e.target === batchBackdrop) closeBatchConvertModal();
    });

    // Clear Confirmation Modal
    const clearBackdrop = document.getElementById('clearConfirmBackdrop');
    document.getElementById('btnCancelClearModal')?.addEventListener('click', () => {
        clearBackdrop?.classList.add('hidden');
    });
    document.getElementById('btnSaveBeforeClear')?.addEventListener('click', () => {
        clearBackdrop?.classList.add('hidden');
        exportExcelPerSection();
    });
    document.getElementById('btnConfirmClearModal')?.addEventListener('click', () => {
        clearBackdrop?.classList.add('hidden');
        clearAllData();
        showToast('CANVAS DIBERSIHKAN');
    });
    clearBackdrop?.addEventListener('click', (e) => {
        if (e.target === clearBackdrop) clearBackdrop.classList.add('hidden');
    });

    // Cancel Import Modal
    document.getElementById('btnCancelImportModal')?.addEventListener('click', () => {
        appState.importJobId++;
        hideImportProgressModal();
        showToast('IMPORT DIBATALKAN');
    });

    // Shortcut Legend Modal
    const shortcutBackdrop = document.getElementById('shortcutLegendBackdrop');
    const openShortcutLegend = () => {
        renderShortcutLegend();
        shortcutBackdrop?.classList.remove('hidden');
    };
    const closeShortcutLegend = () => {
        shortcutBackdrop?.classList.add('hidden');
    };
    const toggleShortcutLegend = () => {
        if (!shortcutBackdrop) return;
        if (shortcutBackdrop.classList.contains('hidden')) {
            openShortcutLegend();
        } else {
            closeShortcutLegend();
        }
    };
    document.getElementById('btnShortcutLegend')?.addEventListener('click', openShortcutLegend);
    document.getElementById('btnCloseShortcutLegend')?.addEventListener('click', closeShortcutLegend);
    document.getElementById('btnCloseShortcutLegendX')?.addEventListener('click', closeShortcutLegend);
    shortcutBackdrop?.addEventListener('click', (e) => {
        if (e.target === shortcutBackdrop) closeShortcutLegend();
    });

    // Export Kebab Dropdown
    const exportMenuWrapper = document.getElementById('exportMenuWrapper');
    const btnExportKebab = document.getElementById('btnExportKebab');
    const exportDropdownMenu = document.getElementById('exportDropdownMenu');
    const openExportMenu = () => {
        exportDropdownMenu?.classList.remove('hidden');
        btnExportKebab?.setAttribute('aria-expanded', 'true');
    };
    const closeExportMenu = () => {
        exportDropdownMenu?.classList.add('hidden');
        btnExportKebab?.setAttribute('aria-expanded', 'false');
    };
    btnExportKebab?.addEventListener('click', (e) => {
        e.stopPropagation();
        if (!exportDropdownMenu) return;
        const willOpen = exportDropdownMenu.classList.contains('hidden');
        if (willOpen) openExportMenu();
        else closeExportMenu();
    });
    document.addEventListener('click', (e) => {
        if (exportMenuWrapper && !exportMenuWrapper.contains(e.target)) {
            closeExportMenu();
        }
    });

    document.getElementById('btnExportXlsx')?.addEventListener('click', () => {
        closeExportMenu();
        exportExcelPerSection();
    });
    document.getElementById('btnExportPpcs')?.addEventListener('click', () => {
        closeExportMenu();
        exportExcelPpcs();
    });
    document.getElementById('btnExportEjd')?.addEventListener('click', () => {
        closeExportMenu();
        exportEjdFile();
    });
    document.getElementById('btnExportPdf')?.addEventListener('click', () => {
        closeExportMenu();
        exportPdfPerSection();
    });
    document.getElementById('btnExportZip')?.addEventListener('click', () => {
        closeExportMenu();
        exportPngZipPerSection();
    });
    document.getElementById('btnExportPng')?.addEventListener('click', () => {
        closeExportMenu();
        exportCanvasPNG();
    });

    // Theme, Section & Bridge dropdowns
    document.getElementById('themeSelect')?.addEventListener('change', (e) => {
        setAppTheme(e.target.value, true);
    });
    document.getElementById('sectionModeSelect')?.addEventListener('change', (e) => {
        setSectionMode(e.target.value);
    });
    syncSectionModeUI();

    document.getElementById('bridgeAlignSelect')?.addEventListener('change', (e) => {
        setBridgeAlign(e.target.value);
    });
    syncBridgeAlignUI();

    // Expand All / Collapse All table sections
    document.getElementById('btnExpandAll')?.addEventListener('click', () => expandAllTableGroups(true));
    document.getElementById('btnCollapseAll')?.addEventListener('click', () => collapseAllTableGroups(true));

    document.getElementById('btnAddJointCenter')?.addEventListener('click', () => addJointCenterRow(true));
    document.getElementById('btnAddMidStrip')?.addEventListener('click', () => addMidStripRow(true));
    document.getElementById('btnAddRow')?.addEventListener('click', () => addRow(true));

    // Floating Zoom controls & slider
    document.getElementById('btnZoomOut')?.addEventListener('click', () => changeZoom(-0.1));
    document.getElementById('btnZoomIn')?.addEventListener('click', () => changeZoom(0.1));
    document.getElementById('zoomSlider')?.addEventListener('input', (e) => {
        setZoomPercent(e.target.value);
    });
    document.getElementById('btnResetView')?.addEventListener('click', fitView);
    document.getElementById('toggleGridCheckbox')?.addEventListener('change', (e) => {
        appState.showGrid = Boolean(e.target.checked);
        renderDiagram();
        saveWorkspaceToStorage();
    });

    // Find Text on Canvas controls
    const findInput = document.getElementById('canvasFindInput');
    findInput?.addEventListener('input', (e) => {
        runCanvasSearch(e.target.value, true);
    });
    findInput?.addEventListener('keydown', (e) => {
        if (e.key === 'Enter') {
            e.preventDefault();
            if (appState.findMatches.length > 0) {
                focusMatchByIndex(appState.findIndex + (e.shiftKey ? -1 : 1));
            }
        } else if (e.key === 'Escape') {
            findInput.value = '';
            runCanvasSearch('', false);
            findInput.blur();
        }
    });
    document.getElementById('btnFindPrev')?.addEventListener('click', () => {
        if (appState.findMatches.length > 0) focusMatchByIndex(appState.findIndex - 1);
    });
    document.getElementById('btnFindNext')?.addEventListener('click', () => {
        if (appState.findMatches.length > 0) focusMatchByIndex(appState.findIndex + 1);
    });
    document.getElementById('btnFindClear')?.addEventListener('click', () => {
        if (findInput) {
            findInput.value = '';
            runCanvasSearch('', false);
        }
    });

    document.getElementById('btnTogglePanel')?.addEventListener('click', toggleLeftTablePanel);

    // ==========================================
    // EXCEL-STYLE ALT KEYTIPS & GLOBAL SHORTCUTS
    // ==========================================
    const KEYTIP_TREE = {
        N: {
            type: 'action',
            label: 'Nama DWG',
            targetId: 'dwgNameInput',
            run: () => {
                const el = document.getElementById('dwgNameInput');
                el?.focus();
                el?.select();
            }
        },
        T: {
            type: 'action',
            label: 'Template Excel',
            targetId: 'btnTemplateXls',
            run: downloadExcelTemplate
        },
        I: {
            type: 'action',
            label: 'Import Excel / CSV / .ejd',
            targetId: 'btnImportXls',
            run: () => document.getElementById('excelFileInput')?.click()
        },
        U: {
            type: 'action',
            label: 'Batch Convert Excel → .ejd',
            targetId: 'btnBatchEjd',
            run: openBatchConvertModal
        },
        L: {
            type: 'action',
            label: 'Load Sample',
            targetId: 'btnLoadSample',
            run: loadSampleDiagram
        },
        R: {
            type: 'action',
            label: 'Clear All Marks',
            targetId: 'btnClearMarks',
            run: clearAllCompletedMarks
        },
        D: {
            type: 'action',
            label: 'Clear Canvas',
            targetId: 'btnClearAll',
            run: requestClearAllData
        },
        H: {
            type: 'group',
            label: 'Tema / BG Canvas',
            targetId: 'themeSelect',
            children: {
                W: { type: 'action', label: 'White CAD', run: () => setAppTheme('white', true) },
                K: { type: 'action', label: 'Black CAD', run: () => setAppTheme('black', true) },
                G: { type: 'action', label: 'Cutting Mat', run: () => setAppTheme('green', true) },
                B: { type: 'action', label: 'Blueprint', run: () => setAppTheme('blueprint', true) }
            }
        },
        K: {
            type: 'action',
            label: 'Shortcut Legend',
            targetId: 'btnShortcutLegend',
            run: toggleShortcutLegend
        },
        E: {
            type: 'group',
            label: 'Export Drawing',
            targetId: 'btnExportKebab',
            onEnter: () => openExportMenu(),
            onExit: () => closeExportMenu(),
            children: {
                X: {
                    type: 'action',
                    label: 'Export XLSX',
                    targetId: 'btnExportXlsx',
                    run: () => { closeExportMenu(); exportExcelPerSection(); }
                },
                S: {
                    type: 'action',
                    label: 'Export Excel PPCS (.xlsx)',
                    targetId: 'btnExportPpcs',
                    run: () => { closeExportMenu(); exportExcelPpcs(); }
                },
                J: {
                    type: 'action',
                    label: 'Save Project (.ejd)',
                    targetId: 'btnExportEjd',
                    run: () => { closeExportMenu(); exportEjdFile(); }
                },
                P: {
                    type: 'action',
                    label: 'Export PDF',
                    targetId: 'btnExportPdf',
                    run: () => { closeExportMenu(); exportPdfPerSection(); }
                },
                Z: {
                    type: 'action',
                    label: 'Export PNG ZIP',
                    targetId: 'btnExportZip',
                    run: () => { closeExportMenu(); exportPngZipPerSection(); }
                },
                C: {
                    type: 'action',
                    label: 'Export Canvas PNG',
                    targetId: 'btnExportPng',
                    run: () => { closeExportMenu(); exportCanvasPNG(); }
                }
            }
        },
        Q: {
            type: 'action',
            label: 'Buka / Tutup Tabel',
            targetId: 'btnTogglePanel',
            run: toggleLeftTablePanel
        },
        F: {
            type: 'action',
            label: 'Find CCT',
            targetId: 'canvasFindInput',
            run: () => {
                findInput?.focus();
                findInput?.select();
            }
        },
        M: {
            type: 'group',
            label: 'Navigasi Find Match',
            showChildBadgesAtRoot: true,
            children: {
                P: {
                    type: 'action',
                    label: 'Prev Match',
                    targetId: 'btnFindPrev',
                    run: () => { if (appState.findMatches.length > 0) focusMatchByIndex(appState.findIndex - 1); }
                },
                N: {
                    type: 'action',
                    label: 'Next Match',
                    targetId: 'btnFindNext',
                    run: () => { if (appState.findMatches.length > 0) focusMatchByIndex(appState.findIndex + 1); }
                },
                X: {
                    type: 'action',
                    label: 'Clear Find',
                    targetId: 'btnFindClear',
                    run: () => {
                        if (findInput) {
                            findInput.value = '';
                            runCanvasSearch('', false);
                        }
                    }
                }
            }
        },
        S: {
            type: 'group',
            label: 'Section Mode',
            targetId: 'sectionModeSelect',
            children: {
                G: { type: 'action', label: 'Gabung', run: () => setSectionMode('merge') },
                P: { type: 'action', label: 'Pisah J-J', run: () => setSectionMode('split-all') }
            }
        },
        B: {
            type: 'group',
            label: 'Bridge Position',
            targetId: 'bridgeAlignSelect',
            children: {
                T: { type: 'action', label: 'Atas (Top)', run: () => setBridgeAlign('top') },
                M: { type: 'action', label: 'Tengah (Mid)', run: () => setBridgeAlign('middle') },
                B: { type: 'action', label: 'Bawah (Bot)', run: () => setBridgeAlign('bottom') }
            }
        },
        G: {
            type: 'action',
            label: 'Toggle Grid',
            targetId: 'toggleGridCheckbox',
            run: () => {
                const cb = document.getElementById('toggleGridCheckbox');
                appState.showGrid = !appState.showGrid;
                if (cb) cb.checked = appState.showGrid;
                renderDiagram();
                saveWorkspaceToStorage();
                showToast(appState.showGrid ? 'GRID CANVAS AKTIF' : 'GRID CANVAS NONAKTIF');
            }
        },
        C: {
            type: 'group',
            label: 'Tabel & Circuit',
            showChildBadgesAtRoot: true,
            onEnter: () => showLeftTablePanel(),
            children: {
                E: {
                    type: 'action',
                    label: 'Expand All',
                    targetId: 'btnExpandAll',
                    run: () => { showLeftTablePanel(); expandAllTableGroups(true); }
                },
                C: {
                    type: 'action',
                    label: 'Collapse All',
                    targetId: 'btnCollapseAll',
                    run: () => { showLeftTablePanel(); collapseAllTableGroups(true); }
                },
                J: {
                    type: 'action',
                    label: 'Joint Center',
                    targetId: 'btnAddJointCenter',
                    run: () => { showLeftTablePanel(); addJointCenterRow(true); }
                },
                M: {
                    type: 'action',
                    label: 'Mid-Strip',
                    targetId: 'btnAddMidStrip',
                    run: () => { showLeftTablePanel(); addMidStripRow(true); }
                },
                R: {
                    type: 'action',
                    label: 'Add CCT Row',
                    targetId: 'btnAddRow',
                    run: () => { showLeftTablePanel(); addRow(true); }
                },
                S: {
                    type: 'action',
                    label: 'Switch From ↔ To (Baris Aktif)',
                    run: () => {
                        if (appState.selectedRowId) {
                            switchFromTo(appState.selectedRowId);
                        } else {
                            showToast('PILIH BARIS CCT DULU UNTUK SWITCH');
                        }
                    }
                },
                W: {
                    type: 'action',
                    label: 'Switch 1 Section Joint Aktif',
                    run: () => {
                        let secCode = appState.selectedSectionCode;
                        if (!secCode && appState.selectedRowId) {
                            const tr = document.querySelector(`#cctTableBody tr[data-row-id="${appState.selectedRowId}"]`);
                            secCode = tr?.dataset.groupCode || null;
                        }
                        if (secCode) {
                            switchSectionFromTo(secCode);
                        } else {
                            showToast('PILIH SECTION JOINT DULU UNTUK SWITCH');
                        }
                    }
                },
                D: {
                    type: 'action',
                    label: 'Hapus Baris Aktif',
                    run: () => {
                        if (appState.selectedRowId) {
                            deleteRow(appState.selectedRowId);
                            showToast('BARIS DIHAPUS');
                        } else {
                            showToast('PILIH BARIS CCT DULU UNTUK HAPUS');
                        }
                    }
                }
            }
        },
        Z: {
            type: 'group',
            label: 'Zoom & View',
            showChildBadgesAtRoot: true,
            children: {
                I: { type: 'action', label: 'Zoom In', targetId: 'btnZoomIn', run: () => changeZoom(0.1) },
                O: { type: 'action', label: 'Zoom Out', targetId: 'btnZoomOut', run: () => changeZoom(-0.1) },
                F: { type: 'action', label: 'Fit View', targetId: 'btnResetView', run: fitView },
                '1': { type: 'action', label: 'Zoom 100%', run: () => { resetView(); showToast('ZOOM 100%'); } }
            }
        }
    };

    const SHORTCUT_LEGEND_GROUPS = [
        {
            title: 'Umum & Navigasi Cepat',
            items: [
                { desc: 'Buka / Tutup Tabel CCT & Joint', keys: ['Ctrl', 'Q'] },
                { desc: 'Cari CCT / Terminal di Canvas', keys: ['Ctrl', 'F'] },
                { desc: 'Tampilkan Badge KeyTip (Mode Excel)', keys: ['Alt'] },
                { desc: 'Buka / Tutup Legend Shortcut', keys: ['Alt', 'K'], altLabel: '?' },
                { desc: 'Mundur 1 langkah KeyTip / Batal', keys: ['Backspace'], altLabel: 'Esc' }
            ]
        },
        {
            title: 'File, DWG & Import',
            items: [
                { desc: 'Ubah Nama DWG', keys: ['Alt', 'N'] },
                { desc: 'Download Template Excel', keys: ['Alt', 'T'] },
                { desc: 'Import File Excel / CSV / .ejd', keys: ['Alt', 'I'] },
                { desc: 'Batch Convert Excel (PPCS/JOINT/Sheet1) → .ejd', keys: ['Alt', 'U'] },
                { desc: 'Load Sample PPCS', keys: ['Alt', 'L'] },
                { desc: 'Clear All Marks (Checklist Complete)', keys: ['Alt', 'R'] },
                { desc: 'Clear Canvas (Konfirmasi)', keys: ['Alt', 'D'] }
            ]
        },
        {
            title: 'Export Drawing & Save .ejd (Combo 3 Tombol)',
            items: [
                { desc: 'Export XLSX (Per Section)', keys: ['Alt', 'E', 'X'] },
                { desc: 'Export Excel PPCS (.xlsx)', keys: ['Alt', 'E', 'S'] },
                { desc: 'Save Project (.ejd)', keys: ['Alt', 'E', 'J'] },
                { desc: 'Export PDF (Per Section)', keys: ['Alt', 'E', 'P'] },
                { desc: 'Export PNG ZIP (Per Section)', keys: ['Alt', 'E', 'Z'] },
                { desc: 'Export Canvas PNG', keys: ['Alt', 'E', 'C'] }
            ]
        },
        {
            title: 'Tema Canvas, Section & Bridge',
            items: [
                { desc: 'Tema: White / Black / Cutting Mat / Blueprint', keys: ['Alt', 'H', 'W/K/G/B'] },
                { desc: 'Section Mode: Gabung / Pisah J-J', keys: ['Alt', 'S', 'G/P'] },
                { desc: 'Bridge Position: Atas / Tengah / Bawah', keys: ['Alt', 'B', 'T/M/B'] },
                { desc: 'Toggle Grid Canvas', keys: ['Alt', 'G'] }
            ]
        },
        {
            title: 'Tabel CCT & Joint',
            items: [
                { desc: 'Expand All / Collapse All Section', keys: ['Alt', 'C', 'E/C'] },
                { desc: 'Tambah Joint Center', keys: ['Alt', 'C', 'J'] },
                { desc: 'Tambah Wire Mid-Strip', keys: ['Alt', 'C', 'M'] },
                { desc: 'Tambah Baris CCT', keys: ['Alt', 'C', 'R'] },
                { desc: 'Switch From ↔ To baris aktif', keys: ['Alt', 'C', 'S'] },
                { desc: 'Switch From ↔ To 1 Section Joint sekaligus', keys: ['Alt', 'C', 'W'] },
                { desc: 'Hapus baris aktif', keys: ['Alt', 'C', 'D'] }
            ]
        },
        {
            title: 'Zoom & Pencarian Canvas',
            items: [
                { desc: 'Zoom In / Zoom Out Canvas', keys: ['Alt', 'Z', 'I/O'] },
                { desc: 'Fit Schematic ke Layar / Zoom 100%', keys: ['Alt', 'Z', 'F/1'] },
                { desc: 'Next / Prev / Clear Hasil Find', keys: ['Alt', 'M', 'N/P/X'] }
            ]
        }
    ];

    function renderShortcutLegend() {
        const container = document.getElementById('shortcutLegendBody');
        if (!container) return;
        container.innerHTML = SHORTCUT_LEGEND_GROUPS.map((grp) => {
            const rowsHtml = grp.items.map((it) => {
                const keysHtml = it.keys
                    .map((k) => `<kbd class="keytip-kbd">${escapeHtml(k)}</kbd>`)
                    .join('<span class="shortcut-keys-sep">+</span>');
                const altHtml = it.altLabel
                    ? `<span class="shortcut-keys-sep">/</span><kbd class="keytip-kbd">${escapeHtml(it.altLabel)}</kbd>`
                    : '';
                return `<div class="shortcut-row"><span class="shortcut-desc">${escapeHtml(it.desc)}</span><span class="shortcut-keys">${keysHtml}${altHtml}</span></div>`;
            }).join('');
            return `<section class="shortcut-group-card"><h3 class="shortcut-group-title">${escapeHtml(grp.title)}</h3>${rowsHtml}</section>`;
        }).join('');
    }

    const keytipState = {
        active: false,
        path: [],
        altHeld: false,
        usedDuringHold: false,
        activeGroupOnExit: null
    };

    const keytipOverlayLayer = document.getElementById('keytipOverlayLayer');
    const keytipHudBar = document.getElementById('keytipHudBar');

    function getNodeAtPath(path) {
        let cur = { type: 'group', children: KEYTIP_TREE };
        for (const k of path) {
            if (!cur || !cur.children || !cur.children[k]) return null;
            cur = cur.children[k];
        }
        return cur;
    }

    function placeKeyTipBadge(targetId, text, variantClass = '') {
        if (!keytipOverlayLayer || !targetId) return;
        const el = document.getElementById(targetId);
        if (!el) return;
        const rect = el.getBoundingClientRect();
        if (rect.width <= 0 || rect.height <= 0) return;
        // Skip elements scrolled or collapsed off-viewport
        if (rect.right < 0 || rect.left > window.innerWidth || rect.bottom < 0 || rect.top > window.innerHeight) return;

        const badge = document.createElement('span');
        badge.className = `keytip-badge${variantClass ? ' ' + variantClass : ''}`;
        badge.textContent = text;
        const x = Math.min(window.innerWidth - 16, Math.max(16, rect.right - 2));
        const y = Math.min(window.innerHeight - 14, Math.max(14, rect.bottom - 2));
        badge.style.left = `${x}px`;
        badge.style.top = `${y}px`;
        keytipOverlayLayer.appendChild(badge);
    }

    function closeKeyTipMode() {
        if (keytipState.activeGroupOnExit) {
            try { keytipState.activeGroupOnExit(); } catch (err) { console.warn(err); }
            keytipState.activeGroupOnExit = null;
        }
        keytipState.active = false;
        keytipState.path = [];
        keytipState.altHeld = false;
        keytipState.usedDuringHold = false;
        if (keytipOverlayLayer) {
            keytipOverlayLayer.innerHTML = '';
            keytipOverlayLayer.classList.add('hidden');
        }
        if (keytipHudBar) {
            keytipHudBar.innerHTML = '';
            keytipHudBar.classList.add('hidden');
        }
    }

    function executeKeyTipNode(key, node) {
        if (!node) return;
        if (node.type === 'action') {
            keytipState.activeGroupOnExit = null;
            closeKeyTipMode();
            node.run();
            return;
        }
        if (node.type === 'group') {
            if (keytipState.activeGroupOnExit && keytipState.activeGroupOnExit !== node.onExit) {
                try { keytipState.activeGroupOnExit(); } catch (err) { console.warn(err); }
            }
            keytipState.path.push(key);
            if (typeof node.onEnter === 'function') node.onEnter();
            keytipState.activeGroupOnExit = typeof node.onExit === 'function' ? node.onExit : null;
            renderKeyTipOverlay();
        }
    }

    function renderKeyTipOverlay() {
        if (!keytipOverlayLayer || !keytipHudBar) return;
        if (!keytipState.active) {
            closeKeyTipMode();
            return;
        }

        keytipOverlayLayer.innerHTML = '';
        keytipOverlayLayer.classList.remove('hidden');
        keytipHudBar.classList.remove('hidden');

        const path = keytipState.path;
        const activeGroup = getNodeAtPath(path);

        if (path.length === 0) {
            Object.entries(KEYTIP_TREE).forEach(([k, node]) => {
                if (node.targetId) {
                    placeKeyTipBadge(node.targetId, k);
                }
                if (node.type === 'group' && node.showChildBadgesAtRoot && node.children) {
                    Object.entries(node.children).forEach(([ck, cnode]) => {
                        if (cnode.targetId) {
                            placeKeyTipBadge(cnode.targetId, `${k}${ck}`);
                        }
                    });
                }
            });

            keytipHudBar.innerHTML = `
                <span class="keytip-hud-path">
                    <kbd class="keytip-kbd">Alt</kbd>
                    <span>KeyTip Aktif</span>
                </span>
                <span class="keytip-hud-hint">Tekan huruf badge (2 atau 3 tombol combo) · <kbd class="keytip-kbd">K</kbd> Legend · <kbd class="keytip-kbd">Esc</kbd> Batal</span>
            `;
            return;
        }

        // Inside a sub-group (2nd / 3rd key waiting)
        Object.entries(KEYTIP_TREE).forEach(([k, node]) => {
            if (k !== path[0] && node.targetId) {
                placeKeyTipBadge(node.targetId, k, 'is-dimmed');
            }
        });
        if (activeGroup?.children) {
            Object.entries(activeGroup.children).forEach(([ck, cnode]) => {
                if (cnode.targetId) {
                    placeKeyTipBadge(cnode.targetId, ck, 'is-prefix-match');
                }
            });
        }

        const pathHtml = ['Alt', ...path]
            .map((p) => `<kbd class="keytip-kbd">${escapeHtml(p)}</kbd>`)
            .join('<span class="shortcut-keys-sep">→</span>');

        const choicesHtml = activeGroup?.children
            ? Object.entries(activeGroup.children)
                .map(([ck, cnode]) => `
                    <button type="button" class="keytip-choice-chip" data-keytip-pick="${escapeHtml(ck)}">
                        <kbd class="keytip-kbd">${escapeHtml(ck)}</kbd>
                        <span>${escapeHtml(cnode.label)}</span>
                    </button>
                `)
                .join('')
            : '';

        keytipHudBar.innerHTML = `
            <span class="keytip-hud-path">${pathHtml}</span>
            <div class="keytip-hud-choices">${choicesHtml}</div>
        `;

        keytipHudBar.querySelectorAll('[data-keytip-pick]').forEach((btn) => {
            btn.addEventListener('click', (ev) => {
                ev.stopPropagation();
                const pick = btn.dataset.keytipPick;
                const cur = getNodeAtPath(keytipState.path);
                if (pick && cur?.children?.[pick]) {
                    executeKeyTipNode(pick, cur.children[pick]);
                }
            });
        });
    }

    function getKeyTipCharFromEvent(e) {
        const k = String(e.key || '').toUpperCase();
        if (/^[A-Z0-9]$/.test(k)) return k;
        const code = String(e.code || '');
        if (/^Key([A-Z])$/.test(code)) return code.slice(3);
        if (/^Digit([0-9])$/.test(code)) return code.slice(5);
        return '';
    }

    window.addEventListener('keydown', (e) => {
        // 1. Ctrl+Q: Toggle Circuit & Joint Table open/close
        if ((e.ctrlKey || e.metaKey) && !e.altKey && (e.key.toLowerCase() === 'q' || e.code === 'KeyQ')) {
            e.preventDefault();
            closeKeyTipMode();
            toggleLeftTablePanel();
            return;
        }

        // 2. Ctrl+F: Focus Find CCT search
        if ((e.ctrlKey || e.metaKey) && !e.altKey && (e.key.toLowerCase() === 'f' || e.code === 'KeyF')) {
            e.preventDefault();
            closeKeyTipMode();
            findInput?.focus();
            findInput?.select();
            return;
        }

        // 3. Alt press activates Excel-style KeyTip badges
        if (e.key === 'Alt' && !e.ctrlKey && !e.metaKey) {
            e.preventDefault();
            if (e.repeat) return;
            if (!keytipState.active) {
                keytipState.active = true;
                keytipState.path = [];
                keytipState.altHeld = true;
                keytipState.usedDuringHold = false;
                renderKeyTipOverlay();
            } else if (!keytipState.altHeld) {
                closeKeyTipMode();
            }
            return;
        }

        // 4. Escape closes KeyTip mode, menus, or modals
        if (e.key === 'Escape') {
            if (keytipState.active) {
                e.preventDefault();
                closeKeyTipMode();
                return;
            }
            closeExportMenu();
            closeShortcutLegend();
            if (batchBackdrop && !batchBackdrop.classList.contains('hidden')) {
                closeBatchConvertModal();
            }
            if (clearBackdrop && !clearBackdrop.classList.contains('hidden')) {
                clearBackdrop.classList.add('hidden');
            }
            return;
        }

        // 5. Handle keys while KeyTip mode is active OR direct Alt+<key> chord
        const isDirectAltChord = e.altKey && !e.ctrlKey && !e.metaKey;
        if (keytipState.active || isDirectAltChord) {
            if (e.key === 'Backspace' && keytipState.active) {
                e.preventDefault();
                if (keytipState.path.length > 0) {
                    if (keytipState.activeGroupOnExit) {
                        try { keytipState.activeGroupOnExit(); } catch (err) { console.warn(err); }
                        keytipState.activeGroupOnExit = null;
                    }
                    keytipState.path.pop();
                    renderKeyTipOverlay();
                } else {
                    closeKeyTipMode();
                }
                return;
            }

            const ch = getKeyTipCharFromEvent(e);
            if (!ch) return;

            e.preventDefault();
            e.stopPropagation();

            if (!keytipState.active) {
                keytipState.active = true;
                keytipState.path = [];
                keytipState.altHeld = true;
            }
            if (e.altKey) {
                keytipState.usedDuringHold = true;
            }

            const cur = getNodeAtPath(keytipState.path);
            const nextNode = cur?.children?.[ch];
            if (nextNode) {
                executeKeyTipNode(ch, nextNode);
            } else {
                showToast(`KOMBINASI ALT+${[...keytipState.path, ch].join('+')} TIDAK DIKENAL`);
            }
            return;
        }

        // 6. '?' outside text inputs opens Shortcut Legend
        if (e.key === '?' && !e.ctrlKey && !e.metaKey && !e.altKey) {
            const tag = (document.activeElement?.tagName || '').toUpperCase();
            if (tag !== 'INPUT' && tag !== 'TEXTAREA' && tag !== 'SELECT') {
                e.preventDefault();
                toggleShortcutLegend();
            }
        }
    });

    window.addEventListener('keyup', (e) => {
        if (e.key === 'Alt' && !e.ctrlKey && !e.metaKey) {
            e.preventDefault();
            if (keytipState.active && keytipState.usedDuringHold && keytipState.path.length === 0) {
                closeKeyTipMode();
            } else {
                keytipState.altHeld = false;
            }
        }
    });

    window.addEventListener('blur', closeKeyTipMode);
    document.addEventListener('mousedown', (e) => {
        if (keytipState.active && !keytipHudBar?.contains(e.target) && !exportDropdownMenu?.contains(e.target)) {
            closeKeyTipMode();
        }
    });

    // Event delegation for table inputs, group actions & row buttons
    const tbody = document.getElementById('cctTableBody');
    if (tbody) {
        tbody.addEventListener('input', (e) => {
            const target = e.target;
            const tr = target.closest('tr');
            if (!tr) return;
            const rowId = tr.dataset.rowId;
            if (!rowId) return;

            if (target.classList.contains('term-f-input')) {
                autoResizeTextarea(target);
                updateRow(rowId, 'termF', target.value);
            } else if (target.classList.contains('term-r-input')) {
                autoResizeTextarea(target);
                updateRow(rowId, 'termR', target.value);
            } else if (target.classList.contains('from-input')) {
                updateRow(rowId, 'from', target.value);
            } else if (target.classList.contains('to-input')) {
                updateRow(rowId, 'to', target.value);
            } else if (target.classList.contains('color-input')) {
                const swatch = tr.querySelector('.color-swatch');
                if (swatch) swatch.style.background = getWireSwatchCss(target.value);
                updateRow(rowId, 'wireColor', target.value);
            }
        });

        // Re-group table cleanly after user finishes changing FROM/TO
        tbody.addEventListener('change', (e) => {
            const target = e.target;
            if (target.classList.contains('from-input') || target.classList.contains('to-input')) {
                refreshUI();
            }
            saveWorkspaceToStorage();
        });

        tbody.addEventListener('keydown', (e) => {
            const target = e.target;
            const tr = target.closest('tr');
            if (!tr || !tr.dataset.rowId) return;

            // Excel-style vertical arrow navigation across rows
            if ((e.key === 'ArrowUp' || e.key === 'ArrowDown') && !e.shiftKey) {
                const isSingleLineInput =
                    target.classList.contains('from-input') ||
                    target.classList.contains('to-input') ||
                    target.classList.contains('color-input') ||
                    ((target.classList.contains('term-f-input') || target.classList.contains('term-r-input')) &&
                        !String(target.value || '').includes('\n'));

                if (isSingleLineInput) {
                    const colSelector = target.classList.contains('term-f-input') ? '.term-f-input'
                        : target.classList.contains('from-input') ? '.from-input'
                        : target.classList.contains('to-input') ? '.to-input'
                        : target.classList.contains('term-r-input') ? '.term-r-input'
                        : target.classList.contains('color-input') ? '.color-input'
                        : null;
                    if (colSelector) {
                        let sibling = e.key === 'ArrowDown' ? tr.nextElementSibling : tr.previousElementSibling;
                        while (sibling && !sibling.dataset.rowId) {
                            sibling = e.key === 'ArrowDown' ? sibling.nextElementSibling : sibling.previousElementSibling;
                        }
                        if (sibling) {
                            e.preventDefault();
                            const nextField = sibling.querySelector(colSelector);
                            nextField?.focus();
                            return;
                        }
                    }
                }
            }

            if (e.key !== 'Enter') return;

            if (target.classList.contains('term-f-input') && !e.shiftKey) {
                e.preventDefault();
                tr.querySelector('.from-input')?.focus();
            } else if (target.classList.contains('from-input')) {
                e.preventDefault();
                tr.querySelector('.to-input')?.focus();
            } else if (target.classList.contains('to-input')) {
                e.preventDefault();
                tr.querySelector('.term-r-input')?.focus();
            } else if (target.classList.contains('term-r-input') && !e.shiftKey) {
                e.preventDefault();
                tr.querySelector('.color-input')?.focus();
            } else if (target.classList.contains('color-input')) {
                e.preventDefault();
                if (tr.dataset.lastRow === 'true') {
                    addRow(true);
                } else {
                    let next = tr.nextElementSibling;
                    while (next && next.classList.contains('group-header-row')) {
                        next = next.nextElementSibling;
                    }
                    next?.querySelector('.term-f-input')?.focus();
                }
            }
        });

        tbody.addEventListener('focusin', (e) => {
            const tr = e.target.closest('tr[data-row-id]');
            if (!tr || !tr.dataset.rowId) return;
            if (e.target.closest('.btn-delete') || e.target.closest('.btn-switch')) return;
            if (appState.selectedRowId !== tr.dataset.rowId) {
                selectRowFromTable(tr.dataset.rowId, tr.dataset.groupCode || null);
            }
        });

        tbody.addEventListener('click', (e) => {
            const btn = e.target.closest('button');
            if (btn) {
                if (btn.dataset.groupToggle) {
                    const code = btn.dataset.groupToggle;
                    if (appState.collapsedGroups.has(code)) {
                        appState.collapsedGroups.delete(code);
                    } else {
                        appState.collapsedGroups.add(code);
                    }
                    renderTableRows();
                    syncTableSearchHighlights();
                    syncTableSelectionHighlights(false);
                    saveWorkspaceToStorage();
                    return;
                }
                if (btn.dataset.groupSwitch) {
                    switchSectionFromTo(btn.dataset.groupSwitch);
                    return;
                }
                if (btn.dataset.groupLocate) {
                    locateJointOnCanvas(btn.dataset.groupLocate);
                    return;
                }
                if (btn.dataset.groupAdd) {
                    addRowToGroup(btn.dataset.groupAdd);
                    return;
                }

                const tr = btn.closest('tr');
                if (!tr || !tr.dataset.rowId) return;
                const rowId = tr.dataset.rowId;

                if (btn.classList.contains('btn-switch')) {
                    switchFromTo(rowId);
                } else if (btn.classList.contains('btn-delete')) {
                    deleteRow(rowId);
                }
                return;
            }

            // Clicking a section group header row highlights the section on canvas
            const groupTr = e.target.closest('tr.group-header-row');
            if (groupTr && groupTr.dataset.groupCode) {
                selectSectionFromTable(groupTr.dataset.groupCode);
                return;
            }

            // Clicking any cell or row-number gutter in a data row highlights it on canvas
            const dataTr = e.target.closest('tr[data-row-id]');
            if (dataTr && dataTr.dataset.rowId) {
                selectRowFromTable(dataTr.dataset.rowId, dataTr.dataset.groupCode || null);
            }
        });
    }

    // Direct Excel PPCS / spreadsheet TSV copy-paste support (Ctrl+V / Cmd+V)
    document.addEventListener('paste', handleTablePaste);

    // Canvas pan, zoom & interactive click hit-testing
    canvasWrapper.addEventListener('mousedown', (e) => {
        if (e.button !== 0) return;
        appState.isDragging = true;
        appState.dragMoved = false;
        appState.pointerDownX = e.clientX;
        appState.pointerDownY = e.clientY;
        appState.dragStartX = e.clientX - appState.panX;
        appState.dragStartY = e.clientY - appState.panY;
    });

    window.addEventListener('mousemove', (e) => {
        if (appState.isDragging) {
            const dx = e.clientX - appState.pointerDownX;
            const dy = e.clientY - appState.pointerDownY;
            if (!appState.dragMoved && Math.hypot(dx, dy) > 4) {
                appState.dragMoved = true;
            }
            if (appState.dragMoved) {
                appState.panX = e.clientX - appState.dragStartX;
                appState.panY = e.clientY - appState.dragStartY;
                renderDiagram();
            }
            return;
        }

        // Hover cursor feedback & faint completion button over CCT label boxes
        if (e.target === canvas || e.target === canvasWrapper) {
            const nextHover = findCctHoverTargetAtClientPos(e.clientX, e.clientY);
            const prevHover = appState.hoveredCctTarget;
            const hoverChanged =
                (Boolean(prevHover) !== Boolean(nextHover)) ||
                (prevHover && nextHover && (
                    prevHover.rowId !== nextHover.rowId ||
                    prevHover.side !== nextHover.side ||
                    Boolean(prevHover.overBadge) !== Boolean(nextHover.overBadge)
                ));
            if (hoverChanged) {
                appState.hoveredCctTarget = nextHover;
                renderDiagram();
            }
            const hit = nextHover ? null : findHitTargetAtClientPos(e.clientX, e.clientY);
            canvasWrapper.classList.toggle('is-pointer', Boolean(nextHover?.overBadge || hit));
        } else if (appState.hoveredCctTarget) {
            appState.hoveredCctTarget = null;
            renderDiagram();
        }
    });

    window.addEventListener('mouseup', (e) => {
        if (!appState.isDragging) return;
        const wasClick = !appState.dragMoved;
        appState.isDragging = false;
        if (wasClick && e.button === 0 && (e.target === canvas || e.target === canvasWrapper)) {
            handleCanvasClick(e.clientX, e.clientY);
        }
    });

    canvasWrapper.addEventListener('contextmenu', (e) => {
        const hoverHit = findCctHoverTargetAtClientPos(e.clientX, e.clientY);
        if (hoverHit && hoverHit.rowId) {
            e.preventDefault();
            toggleRowCompleted(hoverHit.rowId);
            return;
        }
        const hit = findHitTargetAtClientPos(e.clientX, e.clientY);
        if (hit && hit.type === 'cct' && hit.rowId) {
            e.preventDefault();
            toggleRowCompleted(hit.rowId);
        }
    });

    canvasWrapper.addEventListener('mouseleave', () => {
        canvasWrapper.classList.remove('is-pointer');
        if (appState.hoveredCctTarget) {
            appState.hoveredCctTarget = null;
            renderDiagram();
        }
    });

    canvasWrapper.addEventListener('wheel', (e) => {
        e.preventDefault();
        const delta = e.deltaY < 0 ? 0.08 : -0.08;
        changeZoom(delta);
    }, { passive: false });

    // Keep canvas resolution synced dynamically during panel slide & window resize
    if (typeof ResizeObserver !== 'undefined') {
        const ro = new ResizeObserver(() => resizeCanvas());
        ro.observe(canvasWrapper);
    }
    window.addEventListener('resize', resizeCanvas);
}

window.addEventListener('DOMContentLoaded', () => {
    bindEvents();
    resizeCanvas();
    restoreWorkspaceFromStorage();
    syncZoomUI();
    if (typeof lucide !== 'undefined') {
        lucide.createIcons();
    }
});
