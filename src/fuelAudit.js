// Fuel audit: check each truck trip's actual fills against the official rate sheet
// ("อัตราเติมน้ำมันประจำ ปั๊ม ต่างๆ"). Pure functions (no DOM/Firebase) so they can be tested in Node.

import { parseNum, clean } from './parseUtils.js';
import { GAS_STATION_FRIENDLY_NAMES } from './constants.js';

const pumpThai = (key) => GAS_STATION_FRIENDLY_NAMES[key] || key;
// Most common value of `key` among rows (ties: first seen) — used for "the usual downhill liters" of a class.
const modeOf = (rows, key) => {
    const c = new Map();
    rows.forEach(s => c.set(s[key], (c.get(s[key]) || 0) + 1));
    return [...c.entries()].sort((a, b) => b[1] - a[1])[0]?.[0];
};

export const AUDIT_CLASSES = {
    '10W': 'สิบล้อ',
    '18W': 'พ่วง',
    '6W': 'หกล้อ',
    '6W_BOX': 'หกล้อ isuzu + หางตู้',
    'KPP_DROP': 'ถอดหางที่กำแพงเพชร',
    'EMPTY_TRAILER_KPP': 'ลากหางเปล่าไปตัดที่กำแพงเพชร',
    'PICKUP_EXTRA': 'เติมเพิ่มที่จุดรับของ',
    'LONG_HAUL_EXTRA': 'เติมเพิ่มงานลงไกล',
};
// The sheet's written rule "พ่วง ลากหางเปล่า ไปตัดไว้ที่ กำแพง … สิบล้อ + เพิ่ม N ลิตร" (no data row) is kept as one
// pseudo-row of this class with extraLiters = N.
export const EMPTY_KPP_CLASS = 'EMPTY_TRAILER_KPP';

// Rate-sheet pump header fragment → station key used everywhere else in the app.
const PUMP_HEADERS = [
    ['จิตตมาศ', 'jittamas_bangpain'],
    ['ศรีนคร', 'srinakorn_klongklung'],
    ['ไพศาล', 'daopaisan_nakhonsawan'],
    ['นิสสัน', 'nissan_singburi'],
    ['ชำนาญ', 'chamnan'],
];
export const PAISAN = 'daopaisan_nakhonsawan';
const TOTAL_UP_HEADER = 'รวมยอดขาขึ้น/ลิตร';

// Section title → truck class. Order matters: "หกล้อใหม่ isuzu + หางตู้" before plain หกล้อ.
const classOfTitle = (title) => {
    const t = clean(title).toLowerCase();
    if (t.includes('ยกเลิก')) return null;
    if (t.includes('isuzu') && t.includes('หางตู้')) return '6W_BOX';
    if (t.includes('หกล้อ')) return '6W';
    if (t.includes('สิบล้อ')) return '10W';
    if (t.includes('พ่วง')) return '18W';
    return null;
};

// "50+100" → 150, 80 → 80, "***" / '' → 0
const cellLiters = (v) => {
    if (typeof v === 'number') return isFinite(v) ? v : 0;
    const s = clean(v);
    if (/^\d+(\s*\+\s*\d+)*$/.test(s)) return s.split('+').reduce((a, b) => a + parseInt(b, 10), 0);
    return 0;
};

// Destination text → one canonical place name shared by the rate sheet and the trips.
// Order matters: districts before their province, แม่สาย/แม่สอด before shorter names.
const DEST_CANON = [
    ['วิเชียรบุรี', 'วิเชียรบุรี'], ['บึงสามพัน', 'บึงสามพัน'], ['เพชรบูรณ์', 'เพชรบูรณ์'],
    ['แม่สาย', 'แม่สาย'], ['แม่สอด', 'แม่สอด'], ['เชียงราย', 'เชียงราย'], ['เชียงใหม่', 'เชียงใหม่'],
    ['พะเยา', 'พะเยา'], ['ลำพูน', 'ลำพูน'], ['ลำปาง', 'ลำปาง'], ['พิษณุโลก', 'พิษณุโลก'],
    ['กำแพงเพชร', 'กำแพงเพชร'], ['นครสวรรค์', 'นครสวรรค์'], ['นครสรรค์', 'นครสวรรค์'], ['นคสวรรค์', 'นครสวรรค์'],
    // Added by the team's sheet update of 17 Nov 2026. Last, so multi-drop labels such as "พิจิตร+นครสวรรค์" keep
    // the place they had before.
    ['พิจิตร', 'พิจิตร'], ['สุโขทัย', 'สุโขทัย'],
];
// "(ตีเข้า กทม)" / "(ตีเข้า นครสวรรค์)" (sheet update 17 Nov 2026): two rates for one place, by where the truck heads
// after the drop. Trips do not record it, so the audit never picks one of them (see auditTripAs).
// Any "ตีเข้า" label is a via variant — an unreadable target becomes via_other, never the plain rate.
// A sino row of the same place keeps its own key (variant + "_sino").
const VIA = { via_bkk: 'ตีเข้า กทม', via_nsw: 'ตีเข้า นครสวรรค์', via_other: 'ตีเข้า (อ่านที่หมายไม่ออก)' };
const VIA_TEXT = /\(?\s*ตีเข้า[^)]*\)?/;
const viaOf = (label) => {
    const m = clean(label).match(/ตีเข้า\s*([^)]*)/);
    if (!m) return '';
    const t = m[1].replace(/\s+/g, '');
    return /นครสวรรค์|นครสรรค์|นคสวรรค์|^นว/.test(t) ? 'via_nsw' : /กทม|กรุงเทพ/.test(t) ? 'via_bkk' : 'via_other';
};
const viaBase = (variant) => String(variant || '').replace(/_sino$/, '');
// A data row's first cell: "จาก กรุงเทพ" (older layout) or just "กรุงเทพ" / "นครสวรรค์" (layout of 17 Nov 2026),
// typos included. A blank first cell under an origin is a merged cell → same origin as the row above.
const ORIGIN_CELL = /^จาก|^(กรุงเทพ|กทม|นครสวรรค์|นครสรรค์|นคสวรรค์|นว)/;
const DEST_EXACT = { 'ตาก': 'ตาก', 'แพร่': 'แพร่' };
export const canonDestination = (text) => {
    const s = clean(text).replace(/\s+/g, '');
    if (!s) return '';
    if (DEST_EXACT[s]) return DEST_EXACT[s];
    for (const [frag, canon] of DEST_CANON) if (s.includes(frag)) return canon;
    return '';
};

// The rate sheet only has two origins. Trip origins are customer/warehouse names around Bangkok, the
// Nakhon Sawan branch ("ย่อย นว", "สาขา นว") or another branch ("สาขา ชม") — the last has no rate.
const OTHER_BRANCH = /(^|[\s(+])(ชม|พล|พษ|กพ|ชร|ลป|ลพ|มส)\.?($|[\s)+])/;
const canonOrigin = (label) => {
    const s = clean(label);
    if (/นครสวรรค์|นครสรรค์|นคสวรรค์/.test(s) || /(^|[^ก-๙])นว\.?($|[^ก-๙])/.test(s)) return 'นครสวรรค์';
    if (OTHER_BRANCH.test(s)) return '';
    return 'กรุงเทพ';
};

// Parse every sheet of the rate workbook. sheets = { [sheetName]: rows[][] } (SheetJS header:1 rows).
// Returns { standards, warnings, skippedSheets }. Each standard:
// { id, cls, origin, destination, destinationLabel, variant:'standard'|'sino'|'via_bkk'|'via_nsw'|'via_other' (+'_sino'), up:{station:L}, upTotal,
//   down, downVictor, allowanceText, allowance, distance, sheet, row, flags[] }
// A sheet value may be rows[][] or { rows, startRow } where startRow is the 0-based Excel row of rows[0]
// (SheetJS starts at the sheet's used range, which is not always row 1).
export function parseRateSheet(sheets) {
    const standards = [], warnings = [], skippedSheets = [];
    for (const [sheet, value] of Object.entries(sheets || {})) {
        const rows = Array.isArray(value) ? value : (value?.rows || []);
        const startRow = Array.isArray(value) ? 0 : (value?.startRow || 0);
        if (!(rows || []).some(r => (r || []).some(c => clean(c) === TOTAL_UP_HEADER))) {
            const drop = parseTrailerDropSheet(sheet, rows, startRow);
            const pickup = drop.length ? [] : parsePickupSheet(sheet, rows, startRow);
            const longHaul = drop.length || pickup.length ? [] : parseLongHaulSheet(sheet, rows, startRow, warnings);
            if (drop.length) standards.push(...drop); else if (pickup.length) standards.push(...pickup);
            else if (longHaul.length) standards.push(...longHaul); else skippedSheets.push(sheet);
            continue;
        }
        let cls = null, header = null, lastOrigin = '';
        rows.forEach((r, i) => {
            const a = clean(r?.[0]);
            if (a === 'สถานที่') { cls = classOfTitle(r[2]); header = null; lastOrigin = ''; return; }
            // Written rule with no data row: "พ่วง ลากหางเปล่า ไปตัดไว้ที่ กำแพง น้ำมันจ่ายเป็นรถสิบล้อ+เพิ่ม 20 ลิตร".
            // Looked for in any cell of the row (merged cells), Thai digits accepted; a rule sentence without a
            // readable number is reported instead of silently dropped.
            const ruleCell = (r || []).map(clean).find(c => /ลากหางเปล่า/.test(c) && /กพ|กำแพง/.test(c));
            if (ruleCell) {
                const text = ruleCell.replace(/[๐-๙]/g, (d) => String('๐๑๒๓๔๕๖๗๘๙'.indexOf(d))).replace(/\s+/g, ' ');
                const m = text.match(/(?:เพิ่ม|บวก|\+)\s*(\d+)\s*ลิตร/);
                if (m) standards.push({ cls: EMPTY_KPP_CLASS, origin: '', destination: '', destinationLabel: '', variant: 'standard', up: {}, upTotal: 0, down: 0, downVictor: 0,
                    extraLiters: parseInt(m[1], 10), ruleText: text, allowanceText: '', allowance: 0, distance: '', sheet, row: startRow + i + 1, flags: [] });
                else warnings.push(`${sheet} แถว ${startRow + i + 1}: มีกฎลากหางเปล่าแต่อ่านจำนวนลิตรที่เพิ่มไม่ได้`);
                return;
            }
            if (a === 'ต้นทาง') { header = (r || []).map(clean); lastOrigin = ''; return; }
            if (!header || !cls) return;
            const iTotal = header.indexOf(TOTAL_UP_HEADER);
            if (iTotal < 0) return;
            const rowNo = startRow + i + 1;
            let originText = a;
            if (!ORIGIN_CELL.test(a)) {
                // Not an origin: skip notes / blank rows; a row with a place and figures is never dropped silently.
                if (!clean(r[1]) || (clean(r[iTotal]) === '' && clean(r[iTotal + 1]) === '')) return;
                if (!a && lastOrigin) originText = lastOrigin;
                else { warnings.push(`${sheet} แถว ${rowNo}: อ่านต้นทาง "${a || '(ว่าง)'}" ไม่ออก — ไม่ได้นำเข้าแถวนี้`); return; }
            } else lastOrigin = a;
            if (!clean(r[1])) {
                warnings.push(`${sheet} แถว ${rowNo}: มีต้นทาง "${a}" แต่ไม่มีปลายทาง — ไม่ได้นำเข้าแถวนี้`);
                return;
            }
            const up = {};
            for (let c = 2; c < iTotal; c++) {
                const key = PUMP_HEADERS.find(([frag]) => header[c].includes(frag))?.[1];
                const v = cellLiters(r[c]);
                if (key && v > 0) up[key] = (up[key] || 0) + v;
            }
            const downRaw = clean(r[iTotal + 1]);
            const down = parseNum((downRaw.match(/^\d+/) || [''])[0]) || (typeof r[iTotal + 1] === 'number' ? r[iTotal + 1] : 0);
            const victorM = downRaw.match(/victor\s*(\d+)/i);
            const allowanceText = clean(r[iTotal + 2]);
            const iDist = header.indexOf('ระยะทาง');
            const destinationLabel = clean(r[1]);
            const via = viaOf(destinationLabel), sino = /sino/i.test(allowanceText);
            const std = {
                // "(ตีเข้า นครสวรรค์)" is not the place: strip it before reading the destination.
                cls, origin: canonOrigin(originText), destination: canonDestination(destinationLabel.replace(VIA_TEXT, ' ')), destinationLabel,
                variant: via ? (sino ? `${via}_sino` : via) : sino ? 'sino' : 'standard',
                up, upTotal: Object.values(up).reduce((x, y) => x + y, 0),
                down, downVictor: victorM ? parseInt(victorM[1], 10) : down,
                allowanceText, allowance: parseNum((allowanceText.match(/เบี้ยขับ\s*([\d,]+)/) || ['', ''])[1]),
                distance: iDist >= 0 ? clean(r[iDist]) : '',
                sheet, row: startRow + i + 1, flags: [],
            };
            const sheetTotal = cellLiters(r[iTotal]);
            if (sheetTotal !== std.upTotal) std.flags.push(`ผลรวมรายปั๊ม ${std.upTotal} ไม่เท่าช่องรวม ${sheetTotal}`);
            if (!std.destination) std.flags.push('อ่านปลายทางไม่ออก');
            if (via === 'via_other') std.flags.push('อ่านไม่ออกว่า "ตีเข้า" ที่ไหน (กทม / นครสวรรค์) — ตรวจในไฟล์ เที่ยวปลายทางนี้จะเป็น "ตรวจเอง"');
            if (std.origin === 'นครสวรรค์' && std.up.nissan_singburi) std.flags.push('ต้นทางนครสวรรค์แต่เติมปั๊มนิสสัน (สิงห์บุรี) — ตรวจคอลัมน์ในไฟล์');
            standards.push(std);
        });
    }
    // Same class + origin + destination + variant twice with different liters → the sheet contradicts itself.
    const byKey = {};
    for (const s of standards) (byKey[standardKey(s)] ||= []).push(s);
    for (const list of Object.values(byKey)) {
        if (list.length < 2) continue;
        const sig = (s) => JSON.stringify([s.up, s.down, s.downVictor, s.upTotal, s.extraLiters || 0, (s.parts || []).map(p => [p.part, p.destination, p.liters, p.allowance]), s.classLiters || {}]);
        const same = list.every(s => sig(s) === sig(list[0]));
        list.forEach((s, n) => {
            s.flags.push(same ? 'แถวซ้ำ (ค่าเท่ากัน)' : `ขัดกับแถว ${list.filter(o => o !== s).map(o => `${o.sheet} แถว ${o.row}`).join(', ')}`);
            if (n > 0) s.duplicateOf = `${list[0].sheet}!${list[0].row}`; // audit uses the first row
        });
    }
    // Downhill liters that differ from the rest of the same class (e.g. 179 vs 180) — likely a typo.
    for (const s of standards) {
        if (!s.down || s.duplicateOf) continue;
        const peers = standards.filter(o => o.cls === s.cls && o.down && !o.duplicateOf);
        const mode = modeOf(peers, 'down');
        if (mode != null && s.down !== mode && peers.filter(o => o.down === s.down).length <= 2) s.flags.push(`ขาล่อง ${s.down} ลิตร ต่างจากแถวอื่นของรถกลุ่มนี้ (${mode})`);
    }
    standards.forEach((s, n) => { s.id = `r${String(n + 1).padStart(3, '0')}`; });
    if (!standards.length) warnings.push('ไม่พบตารางอัตรา (หาหัวคอลัมน์ "รวมยอดขาขึ้น/ลิตร" ไม่เจอ)');
    return { standards, warnings, skippedSheets };
}

export const standardKey = (s) => `${s.cls}|${s.origin}|${s.destination}|${s.variant}`;

// Rate sets by effective date (user decision 17 Nov 2026: the team's updated sheet applies from 13 Nov 2026; earlier
// trips keep the set that was in force). versions: [{ effectiveFrom: 'YYYY-MM-DD' | '', standards }], '' = since the
// beginning. A trip uses the version with the latest effectiveFrom on or before its date; a trip without a date uses
// the newest. null = no set covers that date.
export function rateVersionFor(versions, date) {
    const d = clean(date);
    let best = null;
    for (const v of versions || []) {
        if (!v) continue;
        const eff = clean(v.effectiveFrom);
        if (d && eff > d) continue;
        if (!best || eff > clean(best.effectiveFrom)) best = v;
    }
    return best;
}

// One audit context per rate version, built once: returns (date) => ctx. A date no version covers gets an empty
// context (every trip "no rate"), never another period's rates.
export function makeRateContexts(versions, vehicles, opts = {}) {
    const cache = new Map();
    const get = (v) => {
        if (!cache.has(v)) cache.set(v, buildAuditContext(v ? v.standards : [], vehicles, opts));
        return cache.get(v);
    };
    return (date) => get(rateVersionFor(versions, date));
}

// What saving a new set that starts on `effectiveFrom` does to the sets already stored: the set in force is archived
// (fuelRateStandards/history); every stored set that starts on or after the new date is fully overridden → retired (kept as a
// backup, never used by the audit). effectiveFrom '' = the new set replaces every period.
// current: { effectiveFrom } | null; history: [{ id, effectiveFrom, retired }].
export function planRateSave(current, history, effectiveFrom) {
    const eff = clean(effectiveFrom);
    return {
        archiveCurrent: !!current,
        archivedRetired: !!current && clean(current.effectiveFrom) >= eff,
        retire: (history || []).filter(h => h && !h.retired && clean(h.effectiveFrom) >= eff).map(h => h.id),
    };
}

// The whole new value of the fuelRateStandards node { meta, rows, history: { key: { meta, rows } } } — written by
// ONE transaction, so the new set, the archived set and the retire marks land together or not at all, and a second
// save started from the same set is refused (the transaction re-runs against the stored value).
// cur: the stored node value (or null); rows: the new rows by id; meta must carry saveId; archiveKey: a fresh key.
// Returns null when the stored set is not the one the preview was compared with (expectedSaveId) → abort.
// Values never contain undefined (Firebase rejects it).
export function buildRateSaveValue(cur, rows, meta, archiveKey, expectedSaveId = '') {
    if (((cur && cur.meta && cur.meta.saveId) || '') !== expectedSaveId) return null;
    const hasCur = !!(cur && cur.rows);
    const curEff = (hasCur && cur.meta?.effectiveFrom) || '';
    const history = { ...((cur && cur.history) || {}) };
    const plan = planRateSave(hasCur ? { effectiveFrom: curEff } : null,
        Object.entries(history).map(([id, h]) => ({ id, effectiveFrom: h?.meta?.effectiveFrom || '', retired: !!h?.meta?.retired })), meta.effectiveFrom || '');
    for (const id of plan.retire) history[id] = { ...history[id], meta: { ...(history[id].meta || {}), retired: true } };
    if (plan.archiveCurrent) {
        history[archiveKey] = {
            meta: { ...(cur.meta || {}), effectiveFrom: curEff, archivedAt: meta.importedAt || '', replacedBy: meta.fileName || '', replacedFrom: meta.effectiveFrom || '', retired: plan.archivedRetired },
            rows: cur.rows,
        };
    }
    const out = { meta: { ...meta, effectiveFrom: meta.effectiveFrom || '' }, rows };
    if (Object.keys(history).length) out.history = history;
    return out;
}

// Rates now in the system that an incoming file does not have — saving replaces the whole set, so these would be
// lost (e.g. the team's 17 Nov update overwrote the "ลากหางเปล่า +20 ลิตร" sentence and dropped วิเชียรบุรี).
// Returns readable labels for the import preview.
// One source of truth with the preview's diff box (rateDiff below).
export function ratesMissingFrom(current, incoming) {
    return rateDiff(current, incoming).removed.map(r => r.label);
}

// What a new rate file changes vs the set now in the system (pattern from the subcontractor project, 19 Nov 2026):
// added / changed (with old → new for every figure) / removed / unchanged, matched by standardKey. Shown in the
// import preview so "เชียงใหม่ จิตตมาศ 255 → 265" is seen before saving.
const rateLabel = (s) => (s.cls === EMPTY_KPP_CLASS ? `กฎ${AUDIT_CLASSES[EMPTY_KPP_CLASS]} +${s.extraLiters} ลิตร`
    : s.cls === 'PICKUP_EXTRA' ? `${AUDIT_CLASSES.PICKUP_EXTRA} ${s.destinationLabel} (${pumpThai(s.pump)})`
    : s.cls === 'LONG_HAUL_EXTRA' ? `${AUDIT_CLASSES.LONG_HAUL_EXTRA} ${s.destinationLabel} (${pumpThai(s.pump)})`
    : `${AUDIT_CLASSES[s.cls] || s.cls} ${s.origin ? `${s.origin} → ` : ''}${s.destinationLabel || s.destination}${s.variant === 'sino' ? ' (sino)' : ''}`);
const rateFigures = (s) => {
    const f = {};
    for (const [k, v] of Object.entries(s.up || {})) if (Number(v)) f[`up:${k}`] = Number(v);
    if (Number(s.down)) f.down = Number(s.down);
    if (Number(s.downVictor) && Number(s.downVictor) !== Number(s.down)) f.downVictor = Number(s.downVictor);
    if (Number(s.extraLiters)) f.extraLiters = Number(s.extraLiters);
    for (const p of s.parts || []) f[`part:${p.part}:${p.destination}`] = Number(p.liters) || 0;
    for (const [cls, v] of Object.entries(s.classLiters || {})) f[`class:${cls}`] = Number(v) || 0;
    if (clean(s.allowanceText)) f.allowanceText = clean(s.allowanceText);
    return f;
};
export function rateDiff(current, incoming) {
    const index = (list) => { const m = new Map(); for (const s of list || []) if (!s.duplicateOf && !m.has(standardKey(s))) m.set(standardKey(s), s); return m; };
    const before = index(current), after = index(incoming);
    const added = [], changed = [], removed = [];
    let unchanged = 0;
    for (const [k, s] of after) {
        const o = before.get(k);
        if (!o) { added.push({ label: rateLabel(s), now: rateFigures(s) }); continue; }
        const a = rateFigures(o), b = rateFigures(s);
        const fields = [...new Set([...Object.keys(a), ...Object.keys(b)])].filter(f => a[f] !== b[f]).sort()
            .map(f => ({ field: f, from: a[f] ?? '', to: b[f] ?? '' }));
        if (fields.length) changed.push({ label: rateLabel(s), fields }); else unchanged++;
    }
    for (const [k, o] of before) if (!after.has(k)) removed.push({ label: rateLabel(o), was: rateFigures(o) });
    return { added, changed, removed, unchanged, isFirst: !before.size };
}

// Sheet "ถอดหางกำแพงเพชร": the trailer (ลูก) is left at the Kamphaeng Phet branch and the head (แม่) runs on
// alone. The current table ("แบบปัจจุบัน") has blocks of  ประเภทรถ | ปลายทาง | จำนวน น้ำมัน (ลิตร) | เบี้ยขับ
// with one แม่ row and one ลูก row each. It gives total liters only — no pump — so trips are flagged for a
// manual check rather than auto-judged. The older left-hand table is only used to point out differences.
export const DROP_CLASS = 'KPP_DROP';
function parseTrailerDropSheet(sheet, rows, startRow) {
    const out = [], old = {};
    rows.forEach((r, i) => {
        (r || []).forEach((cell, c) => {
            // old table rows: ต้นทาง กำแพงเพชร | ปลายทาง | ลิตร | เบี้ยขับ
            if (clean(cell) === 'กำแพงเพชร' && typeof r[c + 2] === 'number' && clean(rows[i - 1]?.[c]) !== 'ประเภทรถ' && canonDestination(r[c + 1])) old[canonDestination(r[c + 1])] = r[c + 2];
            if (clean(cell) !== 'ประเภทรถ' || !clean(r[c + 2]).startsWith('จำนวน')) return;
            const parts = [];
            for (let k = i + 1; k < rows.length; k++) {
                const part = clean(rows[k]?.[c]);
                if (part !== 'แม่' && part !== 'ลูก') break;
                parts.push({ part, destination: clean(rows[k][c + 1]), liters: cellLiters(rows[k][c + 2]), allowance: cellLiters(rows[k][c + 3]), row: startRow + k + 1 });
            }
            const head = parts.find(p => p.part === 'แม่');
            if (!head) return;
            const total = parts.reduce((a, p) => a + p.liters, 0);
            out.push({
                cls: DROP_CLASS, origin: '', destination: canonDestination(head.destination), destinationLabel: `${head.destination} (ถอดหางที่กำแพงเพชร)`,
                variant: 'standard', up: {}, upTotal: total, down: 0, downVictor: 0, parts,
                allowanceText: parts.map(p => `${p.part} ${p.allowance}`).join(' + '), allowance: parts.reduce((a, p) => a + p.allowance, 0),
                distance: '', sheet, row: head.row, flags: [],
            });
        });
    });
    for (const s of out) {
        const head = s.parts.find(p => p.part === 'แม่');
        if (old[s.destination] != null && old[s.destination] !== head.liters) s.flags.push(`ตารางเก่าในชีตเดียวกันให้ แม่→${head.destination} ${old[s.destination]} ลิตร แต่ตารางปัจจุบัน ${head.liters} ลิตร`);
    }
    return out;
}

// Sheet "เก็บสหพัฒน์" (rate file update 1 Dec 2026): liters a truck may add at a pickup pump, by truck class —
//   ปลายทาง | ปั๊มคาลเท็กซ์ เต็กย้ง เครือสหพัฒน์          ← pump header (merged over the class columns)
//           | 6 ล้อ | 10ล้อ | 18ล้อ                      ← class header
//           | (จำนวนลิตร) …
//   เก็บสหพัฒน์ | 25 | 35 | 53                           ← one row per pickup
// Each data row becomes one rate of class PICKUP_CLASS: { pump, destinationLabel: the pickup, classLiters }.
// Which trips may use the pump stays in settings/fuelAudit.originExtras (keywords); a row's liters apply only to trips
// whose origin names the row's pickup ("เก็บสหพัฒน์" → origin containing "สหพัฒน์") — see pickupLimitFor.
export const PICKUP_CLASS = 'PICKUP_EXTRA';
const PICKUP_PUMPS = [['เต็กย้ง', 'tekyong_chonburi']];
// "6 ล้อ" / "10ล้อ" / "18 ล้อ" → class. A label with more words ("6 ล้อพ่วง", "10ล้อพ่วง") is not guessed.
const PICKUP_CLASS_OF = { '6': '6W', '10': '10W', '18': '18W' };
const pickupClassOf = (label) => { const m = clean(label).replace(/\s+/g, '').match(/^(6|10|18)ล้อ$/); return m ? PICKUP_CLASS_OF[m[1]] : null; };
// Liters typed as a number or as text ("53", "53.0"); anything else → NaN.
const literValue = (v) => (typeof v === 'number' ? v : /^\d+(\.\d+)?$/.test(clean(v)) ? Number(clean(v)) : NaN);
// The place a pickup row names, for matching trip origins: "เก็บสหพัฒน์" → "สหพัฒน์" (spaces removed).
const pickupPlace = (label) => clean(label).replace(/\s+/g, '').replace(/^(เก็บ|รับของ|รับ)/, '');
function parsePickupSheet(sheet, rows, startRow) {
    const out = [];
    const isHeaderRow = (r) => (r || []).some(x => pickupClassOf(x) || PICKUP_PUMPS.some(([frag]) => clean(x).includes(frag)) || clean(x) === 'ปลายทาง');
    rows.forEach((r, i) => {
        (r || []).forEach((cell, c) => {
            const pumpOf = (x) => PICKUP_PUMPS.find(([frag]) => clean(x).includes(frag))?.[1];
            const pump = pumpOf(cell);
            if (!pump) return;
            // The same pump name repeated in the next cells (header typed per cell instead of merged) is one header:
            // only its first cell starts a table.
            if (c > 0 && pumpOf(r[c - 1]) === pump) return;
            // Class header: the next row that names a class at or right of the pump column.
            let hr = -1;
            for (let k = i + 1; k < Math.min(rows.length, i + 4) && hr < 0; k++) if ((rows[k] || []).some((x, j) => j >= c && pickupClassOf(x))) hr = k;
            if (hr < 0) return;
            // This pump's columns: from the pump header to just before the next filled cell of the pump header row
            // (the header is merged over its class columns; a second pump header to the right starts another table).
            let end = Infinity; // the pump row may be shorter than the class row (trailing empty cells)
            for (let j = c + 1; j < (r || []).length; j++) if (clean(r[j]) !== '' && pumpOf(r[j]) !== pump) { end = j; break; }
            const cols = [];
            (rows[hr] || []).forEach((x, j) => { if (j >= c && j < end && pickupClassOf(x)) cols.push({ j, cls: pickupClassOf(x), label: clean(x) }); });
            const unknown = (rows[hr] || []).map(clean).filter((x, j) => j >= c && j < end && x && !pickupClassOf(x));
            let started = false;
            for (let k = hr + 1; k < rows.length; k++) {
                // The block ends at the first blank row or the next table header after its data (notes / other tables
                // below are never read with this block's columns).
                const blank = !(rows[k] || []).some(x => clean(x) !== '');
                if (started && (blank || isHeaderRow(rows[k]))) break;
                const label = clean(rows[k]?.[c - 1] ?? '') || clean(rows[k]?.[0] ?? '');
                const nums = cols.map(col => rows[k]?.[col.j]);
                // Skip blanks and the "(จำนวนลิตร)" units row. Any other filled row is a data row — also when its
                // cells are 0, "-" or unreadable (imported with flags, never dropped silently).
                if (!label || nums.every(v => clean(v) === '' || /^\(.*\)$/.test(clean(v)))) continue;
                started = true;
                const classLiters = {}, flags = [];
                cols.forEach((col, n) => {
                    const raw = clean(nums[n]);
                    const v = literValue(nums[n]);
                    if (isFinite(v) && v >= 0) {
                        if (!Number.isInteger(v)) flags.push(`${col.label} ${v} ลิตร ไม่เป็นจำนวนเต็ม (สูตรไม่ได้ปัดเศษ?) — ตรวจในไฟล์`);
                        classLiters[col.cls] = v; // 0 = the sheet says no extra for this class
                    } else flags.push(raw ? `${col.label} อ่านจำนวนลิตรไม่ออก ("${raw}")` : `${col.label} ไม่มีจำนวนลิตร`);
                });
                if (!Object.keys(classLiters).length) flags.push('ไม่มีจำนวนลิตรที่อ่านได้ — แถวนี้ไม่ใช้ตรวจ');
                if (unknown.length) flags.push(`หัวคอลัมน์ที่อ่านประเภทรถไม่ออก: ${unknown.join(', ')} — ไม่ได้นำเข้า`);
                if (!pickupPlace(label)) flags.push('อ่านชื่อจุดรับของไม่ออก — แถวนี้ไม่ใช้ตรวจ');
                out.push({
                    cls: PICKUP_CLASS, origin: '', destination: '', destinationLabel: label, variant: label.replace(/\s+/g, ''),
                    pump, classLiters, up: {}, upTotal: 0, down: 0, downVictor: 0, allowanceText: '', allowance: 0, distance: '',
                    sheet, row: startRow + k + 1, flags,
                });
            }
        });
    });
    return out;
}

// Sheet "ลงไกล สมุทรสาคร สงคราม เพชรบุรี" (rate file update 1 Dec 2026): liters a DOWNHILL truck may add at one pump
// when it delivers beyond Bangkok, by delivery area and truck class —
//   เติมที่ปั๊ม เอกวิทัศน์ นนทบุรี                                   ← pump title (above the table)
//   สถานที่ | ระยะทาง | 10w / 6w พ่วง | 18w / 10wพ่วง | หมายเหตุ      ← header
//   วาไรตี้ฟู้ดส์ บางโทรัด สมุทรสาคร | 100 | 25 | 30 | (baht notes)  ← one row per area
//   * รถเข้าบ้านไร่ เติมปั๊มไพศาล                                    ← footnote for the rows marked "*"
// Each data row becomes one rate of class LONG_HAUL_CLASS: { pump, destinationLabel: the area, classLiters }.
// A column "10w / 6w พ่วง" gives the same liters to 10W and 6W_BOX; "18w / 10wพ่วง" to 18W (a 10-wheeler towing a
// trailer is judged as พ่วง). Rows marked "*" fill at another pump (footnote) → imported with a flag, never applied.
// The baht notes (แวะเก็บงานขากลับ / ค่าน้ำมัน / เบี้ยเลี้ยง) are kept as text only — the audit checks liters.
// Which trip goes with which row is a settings map (trip destinations name customers, the sheet names areas) — see
// longHaulLimitFor.
export const LONG_HAUL_CLASS = 'LONG_HAUL_EXTRA';
const LONG_HAUL_PUMPS = [['เอกวิทัศน์', 'ekawitat_nonthaburi']];
const LONG_HAUL_TOKEN = [[/^(6|10|18)(w|ล้อ)$/, (m) => ({ 6: '6W', 10: '10W', 18: '18W' })[m[1]]], [/^6(w|ล้อ)พ่วง(ตู้)?$/, () => '6W_BOX'], [/^10(w|ล้อ)พ่วง$/, () => '18W']];
// "10w / 6w พ่วง" → ['10W','6W_BOX']; a header with any part that is not a known class → null (not guessed).
const longHaulClassesOf = (label) => {
    const parts = clean(label).toLowerCase().replace(/\s+/g, '').split('/').filter(Boolean);
    if (!parts.length) return null;
    const out = [];
    for (const p of parts) {
        const hit = LONG_HAUL_TOKEN.map(([re, f]) => { const m = p.match(re); return m && f(m); }).find(Boolean);
        if (!hit) return null;
        out.push(hit);
    }
    return out;
};
const squash = (s) => clean(s).replace(/\s+/g, '');
function parseLongHaulSheet(sheet, rows, startRow, warnings = []) {
    const out = [];
    let pump = null, titleRow = -1;
    rows.forEach((r, i) => { if (!pump) (r || []).forEach(x => { const p = LONG_HAUL_PUMPS.find(([frag]) => clean(x).includes(frag)); if (p && !pump) { pump = p[1]; titleRow = i; } }); });
    if (!pump) return out;
    // Header: the first row at/after the title with a "สถานที่" cell and at least one class column.
    let hr = -1, iPlace = -1, cols = [], unknown = [];
    for (let k = titleRow; k < rows.length && hr < 0; k++) {
        const r = rows[k] || [];
        const p = r.findIndex(x => clean(x) === 'สถานที่');
        if (p < 0) continue;
        const cs = [], un = [];
        r.forEach((x, j) => {
            if (j <= p || !clean(x) || ['ระยะทาง', 'หมายเหตุ'].includes(clean(x))) return;
            const classes = longHaulClassesOf(x);
            if (classes) cs.push({ j, classes, label: clean(x) }); else un.push(clean(x));
        });
        if (cs.length) { hr = k; iPlace = p; cols = cs; unknown = un; }
    }
    if (hr < 0) return out;
    const header = (rows[hr] || []).map(clean);
    const iDist = header.indexOf('ระยะทาง'), iNote = header.indexOf('หมายเหตุ');
    // Footnotes: a row whose place cell starts with "*" and has no liters ("* รถเข้าบ้านไร่ เติมปั๊มไพศาล").
    const body = [];
    const footnotes = [];
    for (let k = hr + 1; k < rows.length; k++) {
        const r = rows[k] || [];
        // Another table below is not read with these columns — said in the import preview, never dropped silently.
        if (r.some(x => clean(x) === 'สถานที่')) { warnings.push(`${sheet} แถว ${startRow + k + 1}: มีตารางที่สองในชีตงานลงไกล — ระบบอ่านแค่ตารางแรก (ตรวจในไฟล์)`); break; }
        const label = clean(r[iPlace]);
        const nums = cols.map(c => r[c.j]);
        if (!label) continue;
        if (label.startsWith('*') && nums.every(v => clean(v) === '')) { footnotes.push(label); continue; }
        body.push({ k, r, label, nums });
    }
    for (const { k, r, label, nums } of body) {
        const classLiters = {}, flags = [];
        cols.forEach((col, n) => {
            const raw = clean(nums[n]);
            const v = literValue(nums[n]);
            if (isFinite(v) && v >= 0) {
                if (!Number.isInteger(v)) flags.push(`${col.label} ${v} ลิตร ไม่เป็นจำนวนเต็ม (สูตรไม่ได้ปัดเศษ?) — ตรวจในไฟล์`);
                for (const cls of col.classes) classLiters[cls] = v;
            } else flags.push(raw ? `${col.label} อ่านจำนวนลิตรไม่ออก ("${raw}")` : `${col.label} ไม่มีจำนวนลิตร`);
        });
        // "*" anywhere in the row (place, liters, distance or a marker cell) → the footnote's other pump; never applied.
        const starred = r.some(x => clean(x).includes('*'));
        if (starred) flags.push(`มีเครื่องหมาย *${footnotes.length ? ` (${footnotes.join(' / ')})` : ''} — ไม่ได้เติมที่${pumpThai(pump)} จึงไม่ใช้ตรวจ`);
        if (!Object.keys(classLiters).length) flags.push('ไม่มีจำนวนลิตรที่อ่านได้ — แถวนี้ไม่ใช้ตรวจ');
        if (unknown.length) flags.push(`หัวคอลัมน์ที่อ่านประเภทรถไม่ออก: ${unknown.join(', ')} — ไม่ได้นำเข้า`);
        out.push({
            cls: LONG_HAUL_CLASS, origin: '', destination: '', destinationLabel: label, variant: squash(label),
            pump, classLiters, starred, up: {}, upTotal: 0, down: 0, downVictor: 0,
            allowanceText: iNote >= 0 ? clean(r[iNote]) : '', allowance: 0, distance: iDist >= 0 ? clean(r[iDist]) : '',
            sheet, row: startRow + k + 1, flags,
        });
    }
    return out;
}

const tripNoteText = (trip) => `${clean(trip.jobDetail)} ${clean(trip.notes)} ${clean(trip.queueType)}`;
const DROP_AT_KPP = /(ตัดลูก|ถอดหาง|ตัดหาง)\s*(ที่)?\s*(กพ|กำแพง)/;
// "ตัดลูกนว.", "ตัด นว", "ลูกนว.", "ตัวลูกนครสวรรค์", typos "ตักลูกนว." / "นครสรรค์" — trailer left at Nakhon Sawan.
// "นว" must not run on into another Thai letter ("ลูกนวล" is a name, "ตัดนวม" a word).
const NSW_WORD = '(?:นว(?![ก-ฮ])|นครสวรรค์|นครสรรค์|นคสวรรค์)';
const DROP_AT_NSW = new RegExp(`(?:ตัด|ตัก|ถอด)\\s*(?:ลูก|หาง)?\\s*(?:ที่)?\\s*${NSW_WORD}|ลูก\\s*${NSW_WORD}`);
// Where the free text says the trailer was dropped ('นครสวรรค์' | 'กำแพงเพชร' | '').
export const textDropPlace = (trip) => {
    const text = tripNoteText(trip);
    // Returns the template's "ตัดหางที่" option the text describes (used to warn when that cell was left empty).
    return EMPTY_LEFT_AT_KPP.test(text) ? EMPTY_KPP_DROP : DROP_AT_KPP.test(text) ? 'กำแพงเพชร' : DROP_AT_NSW.test(text) ? 'นครสวรรค์' : '';
};
// Trips from the Excel template carry an explicit trailerDrop ('ไม่ตัด' | 'นครสวรรค์' | 'กำแพงเพชร'): it wins over
// guessing from the text, including 'ไม่ตัด', which turns off a false match in the job text.
const isDropAtNsw = (trip) => (clean(trip.trailerDrop) ? clean(trip.trailerDrop) === 'นครสวรรค์' : DROP_AT_NSW.test(tripNoteText(trip)));
const isDropAtKpp = (trip) => (clean(trip.trailerDrop) ? clean(trip.trailerDrop) === 'กำแพงเพชร' : DROP_AT_KPP.test(tripNoteText(trip)));
// Empty trailer towed to กพ. and LEFT there (sheet rule row "พ่วง ลากหางเปล่า ไปตัดไว้ที่ กำแพง"). The text must say both
// "empty trailer" and "left/dropped at กพ." — "ลากลูกเปล่าไปขึ้นน้ำตาล" (towed empty to load sugar) is not this rule.
export const EMPTY_KPP_DROP = 'กำแพงเพชร (หางเปล่า)'; // template "ตัดหางที่" option
// "empty trailer" FOLLOWED closely by "left/dropped at กพ." in the same phrase ("ลากหางเปล่า ไปตัดไว้ที่ กพ"), so
// "ตัดลูก กพ … ขากลับลากลูกเปล่า" (loaded trailer dropped, came back empty) does not match.
const EMPTY_LEFT_AT_KPP = /(?:หาง|ลูก)\s*เปล่า[^/,;]{0,25}?(?:ตัด|ถอด|ไว้|ทิ้ง)\s*(?:ลูก|หาง)?\s*(?:ไว้)?\s*(?:ที่)?\s*(?:กพ|กำแพง)/;
const isEmptyTrailerToKpp = (trip) => {
    const td = clean(trip.trailerDrop);
    if (td) return td === EMPTY_KPP_DROP;
    return EMPTY_LEFT_AT_KPP.test(tripNoteText(trip));
};
const HEAD_OF = { '18W': '10W', '6W_BOX': '6W' }; // towing class → its head running alone
const TOW_OF = { '10W': '18W', '6W': '6W_BOX' };  // head → towing class

// The same downhill fill must not be counted twice: once on the uphill board row and again on the
// คิวขาล่อง trip. Flag a downhill trip when the same driver's uphill trip in the 5 days before already
// carries a recorded downhill ไพศาล fill. results must be in trip order. allTrips (optional) = every trip
// of the same period, including downhill trips with no fill (they are not in results): a downhill trip of
// that driver in between means the uphill fill belonged to that one, not to this one.
// Pair by driver name AND by head plate: the daily board writes first names only while the Transport file and the
// template use full names, so the same driver can appear under two names (seen 17 Nov 2026: 0 of 38 board names
// match the driver master exactly).
// Statuses that hold a checked figure (and feed carry-over).
export const CHECKED = ['ok', 'over', 'under', 'wrong-pump'];
// A ลงไกล downhill trip whose column L names the uphill queue that already holds the downhill ไพศาล, and whose only fill
// is at the ลงไกล pump: that fill IS the sheet's extra (63 of 97 such trips Jul–Nov 2026) → judged against the class
// limit alone (ok / over) instead of "no rule yet, check by hand". Any other pump on the trip keeps the manual check.
export function markLongHaulOnlyDownhill(r, up) {
    const { pump, limit, tolerance = 0 } = r.longHaul;
    const at = Number(r.actual?.[pump]) || 0;
    const allow = Math.min(at, limit);
    const diff = r.actualTotal - allow;
    Object.assign(r, {
        status: diff > tolerance ? 'over' : 'ok', expected: { [pump]: allow }, expectedTotal: allow, diff,
        perPump: [{ key: pump, expected: allow, actual: at, diff: at - allow }],
        flags: [...r.flags.filter(f => !f.startsWith('เติมปั๊มอื่นแทนไพศาล')), `ไพศาลขาล่องบันทึกไว้ที่เที่ยวขาขึ้น ${up.trip.date} (${up.downActual} ลิตร) แล้ว — เที่ยวนี้ตรวจเฉพาะลิตรงานลงไกล`],
    });
    return r;
}
// A downhill fill at another pump after the uphill trip already holds the downhill ไพศาล fill → manual check.
export function markExtraDownhill(r, up) {
    Object.assign(r, {
        status: 'manual', diff: 0,
        reason: `เที่ยวขาขึ้น ${up.trip.date} บันทึกไพศาลขาล่อง ${up.downActual} ลิตรไว้แล้ว · ขาล่องเติมเพิ่ม ${r.actualTotal} ลิตร${r.trip.fuelText ? ` (${r.trip.fuelText})` : ''} — ตารางอัตรายังไม่มีกฎการเติมเพิ่มขาล่อง ตรวจเอง`,
    });
    return r;
}
const pairKeys = (t) => [clean(t.driver) && `D:${clean(t.driver)}`, plateKey(t.plate) && `P:${plateKey(t.plate)}`].filter(Boolean);
export function flagDoubleDownhill(results, allTrips = []) {
    const downTrips = {};
    for (const t of allTrips) if (clean(t.direction) === 'ขาล่อง') for (const k of pairKeys(t)) (downTrips[k] ||= []).push(t);
    const lastUp = {};
    for (const r of results) {
        const ks = pairKeys(r.trip);
        if (!ks.length) continue;
        // Only the most recent uphill trip (of this driver / truck) can share its downhill fill with the next downhill
        // trip. A new uphill replaces the previous one under ALL of that one's keys, so a driver who changed trucks
        // does not leave a stale entry on the old truck.
        if (r.leg !== 'down') {
            for (const k of ks) { const old = lastUp[k]; if (old) for (const x of pairKeys(old.trip)) if (lastUp[x] === old) delete lastUp[x]; }
            if (r.downhillRecorded) for (const k of ks) lastUp[k] = r;
            continue;
        }
        // Column L names the uphill queue this downhill belongs to ("(คิว<date>…)"): that exact reference wins over
        // guessing by "most recent uphill" — reconcileColumnL checks it. Guessing here paired many downhill trips with
        // the truck's NEXT uphill on the same day (55 false notes Jul–Nov 2026, found in the full check 17 Nov).
        // A named uphill that cannot be found gets its own note there.
        if (r.trip.fuelRef?.date) continue;
        const k = ks.find(x => lastUp[x]);
        const up = k && lastUp[k];
        // Any other downhill trip of this driver OR truck in between means the uphill fill belongs to that one —
        // except a column-L trip that names an EARLIER uphill (it is the return leg of that older queue).
        const keysBoth = [...new Set([...ks, ...(up ? pairKeys(up.trip) : [])])];
        const between = up && keysBoth.some(x => (downTrips[x] || []).some(t => t !== r.trip && t.id !== r.trip.id && t.date >= up.trip.date && t.date <= r.trip.date
            && !(t.fuelRef?.date && t.fuelRef.date < up.trip.date)));
        if (!up || between || (Date.parse(r.trip.date) - Date.parse(up.trip.date)) / 86400000 > 5) continue;
        const paisan = Number(r.actual?.[PAISAN]) || 0;
        if (paisan > 0) {
            // A ไพศาล fill on both legs may be the same fill written twice. New arrays, not push: results may be
            // shallow copies of cached ones.
            r.flags = [...r.flags, `อาจบันทึกขาล่องซ้ำ: เที่ยวขาขึ้น ${up.trip.date} บันทึกไพศาลขาล่อง ${up.downActual} ลิตรไว้แล้ว`];
            up.flags = [...up.flags, `อาจบันทึกขาล่องซ้ำ: เที่ยวขาล่อง ${r.trip.date} มีการเติมไพศาล ${paisan} ลิตรด้วย`];
        } else {
            // Fill at another pump (นิสสัน, เอกวิทัศน์) after the downhill ไพศาล was already filled on the uphill trip:
            // probably an extra fill. This pairing is a guess (driver OR truck within 5 days), so it is a NOTE only —
            // the status and the carry-over stay as audited (rule: loose matches are hints, never auto-applied).
            r.flags = [...r.flags, `อาจเป็นการเติมเพิ่มขาล่อง: เที่ยวขาขึ้น ${up.trip.date} บันทึกไพศาลขาล่อง ${up.downActual} ลิตรไว้แล้ว — ตรวจเอง`];
        }
        for (const x of pairKeys(up.trip)) if (lastUp[x] === up) delete lastUp[x]; // one downhill fill pairs with one downhill trip
    }
}

// Liters carried from trip to trip per driver, like TMS DriverPayService: what a driver filled over (+) or
// under (−) the rate is set against the next trip that has a rate. results must be in trip order.
// Adds carryIn / allot / carryOut to each result and returns { [driver]: balance }.
export function applyCarry(results) {
    const bal = {};
    for (const r of results) {
        const d = clean(r.trip.driver);
        // No driver name → nobody to carry to; never pool unnamed trips into one balance.
        if (!d) { r.carryIn = null; r.allot = null; r.carryOut = null; continue; }
        const before = bal[d] || 0;
        r.carryIn = before;
        if (CHECKED.includes(r.status)) {
            r.allot = Math.max(0, r.expectedTotal - before);
            r.carryOut = before + r.actualTotal - r.expectedTotal;
            bal[d] = r.carryOut;
        } else {
            r.allot = null;
            r.carryOut = before;
        }
    }
    return bal;
}

// Vehicle master row → { cls, model, partner, ngv } (cls null when no rate class applies).
export function vehicleClassOf(vehicle) {
    if (!vehicle) return { cls: null, reason: 'ไม่พบทะเบียนในหน้าทะเบียนรถ' };
    const type = clean(vehicle.vehicleType);
    const model = clean(vehicle.model).toLowerCase();
    if (clean(vehicle.driveType).includes('ร่วม') || type.includes('ร่วม')) return { cls: null, partner: true, reason: 'รถร่วม' };
    if (/ngv/i.test(type)) return { cls: null, reason: 'รถ NGV (ไม่มีอัตราในตาราง)' };
    let cls = null;
    if (type.includes('6ล้อพ่วงตู้') || (type.includes('6') && type.includes('ตู้') && type.includes('พ่วง'))) cls = '6W_BOX';
    else if (/^18/.test(type) || type.includes('พ่วง')) cls = '18W';
    else if (/^10/.test(type) || type.includes('สิบล้อ')) cls = '10W';
    else if (/^6/.test(type) || type.includes('หกล้อ')) cls = '6W';
    return cls ? { cls, model } : { cls: null, reason: `ประเภทรถ "${type || '-'}" จับคู่กับตารางอัตราไม่ได้` };
}

// Trips carry "head-trailer" plates ("70-8157-6436"); the vehicle master lists the head ("70-8157").
// Compare the first two dash-separated parts with spaces removed — never cut by length (plates like
// "1กข-1234" are 8 characters and must stay distinct).
export const normPlate = (p) => clean(p).replace(/\s+/g, '');
export const plateKey = (p) => normPlate(p).split('-').slice(0, 2).join('-');

// Build lookup tables once per render.
// Extra fill by pickup place (configurable in settings/fuelAudit.originExtras). Default from the company's old fuel
// base (Transport "ฐานคำนวนน้ำมันขาขึ้น": 53 L at เต็กย้ง on สหพัฒน์ / น้ำพริกฉั่วฮะเส็ง pickups, 228 rows) — user
// decision 17 Nov 2026. Real trips: สหพัฒน์ 111 of 122 and น้ำพริกฉั่วฮะเส็ง 10 of 10 fill it; คอลเกต alone and
// น้ำปลาฉั่วฮะเส็ง never do, and "สหพัฒน์ ลพ" never does in the base, so they are not included.
export const DEFAULT_ORIGIN_EXTRAS = [
    { label: 'รับของชลบุรี', keywords: ['สหพัฒน์', 'น้ำพริกฉั่วฮะเส็ง'], exclude: ['สหพัฒน์ ลพ'], pump: 'tekyong_chonburi', maxLiters: 53 },
];
// Clean a rules list coming from settings or the editor: drop rules without keywords / pump / a positive limit.
// ไพศาล is not allowed as a rule pump: its liters are split between uphill and downhill further down.
const words = (v) => (Array.isArray(v) ? v : String(v || '').split(',')).map(x => clean(x).replace(/\s+/g, ' ')).filter(Boolean);
export function normalizeOriginExtras(rules) {
    if (!Array.isArray(rules)) return [];
    return rules.map(r => ({
        label: clean(r?.label),
        keywords: words(r?.keywords),
        exclude: words(r?.exclude),
        pump: clean(r?.pump),
        maxLiters: Math.max(0, Number(r?.maxLiters) || 0),
    })).filter(r => r.keywords.length && r.pump && r.pump !== PAISAN && r.maxLiters > 0);
}
// Rules whose keyword appears in the trip's origin text (and no exclude word does). Spaces are ignored on both
// sides, so "สหพัฒน์ลพ" and "สหพัฒน์  ลพ" are caught by the exclude "สหพัฒน์ ลพ".
export function matchOriginExtras(origin, rules) {
    const squash = (s) => clean(s).replace(/\s+/g, '');
    const o = squash(origin);
    if (!o || !rules?.length) return [];
    return rules.filter(r => r.keywords.some(k => o.includes(squash(k))) && !r.exclude.some(x => o.includes(squash(x))));
}
// The limit of a matched rule for a truck class. When the rate set in force has a pickup sheet row for the rule's pump
// ("เก็บสหพัฒน์": 6 ล้อ 25 / 10 ล้อ 35 / 18 ล้อ 53, rate file of 1 Dec 2026) that row decides, per class; a class the
// sheet does not list gets 0 (never guessed from another class). Rate sets without that sheet (before 1 Dec 2026)
// keep the settings limit — user decision 2 Dec 2026: older periods are not touched.
// The sheet row is the one whose pickup the trip's origin names ("เก็บสหพัฒน์" ↔ origin "สหพัฒน์ ศรีราชา"); a pickup the
// sheet does not name (e.g. น้ำพริกฉั่วฮะเส็ง, also in the default rule) keeps the settings limit — not guessed.
// Returns { limit, source, unknownClass } — source: the sheet row, or null for the settings limit.
export function pickupLimitFor(rule, cls, ctx, origin = '') {
    const o = clean(origin).replace(/\s+/g, '');
    const rows = (ctx?.pickupLimits?.[rule.pump] || []).filter(s => o && o.includes(pickupPlace(s.destinationLabel)));
    if (!rows.length) return { limit: rule.maxLiters, source: null };
    // Several rows name this origin: the most specific place (longest name) wins; rows tied on that with different
    // liters contradict each other → 0 + a note (never one picked for the checker).
    const best = Math.max(...rows.map(s => pickupPlace(s.destinationLabel).length));
    const top = rows.filter(s => pickupPlace(s.destinationLabel).length === best);
    const row = top[0];
    if (!cls) return { limit: 0, source: row, unknownClass: true };
    // Only this truck class's figure matters (Codex round 2): rows differing in another class are not a conflict here.
    const valOf = (s) => (s.classLiters && cls in s.classLiters ? Number(s.classLiters[cls]) : null);
    if (top.some(s => valOf(s) !== valOf(row))) return { limit: 0, source: row, conflict: top };
    const v = Number(row.classLiters?.[cls]);
    return { limit: v > 0 ? v : 0, source: row };
}
const pickupLimitText = (rule, cls, lim) => (lim.source
    ? (lim.conflict
        ? `ชีต "${lim.source.sheet}" มีหลายแถวตรงกับต้นทางนี้แต่ลิตรไม่เท่ากัน (แถว ${lim.conflict.map(s => s.row).join(', ')}) — เติม${pumpThai(rule.pump)}นับเป็นเกิน ตรวจในไฟล์`
        : lim.unknownClass
        ? `ไม่รู้ประเภทรถ (ทะเบียนไม่อยู่ในหน้าทะเบียนรถ) จึงใช้ลิตรตามชีต "${lim.source.sheet}" ไม่ได้ — เติม${pumpThai(rule.pump)}นับเป็นเกิน`
        : lim.limit > 0
        ? `${pumpThai(rule.pump)} ได้เพิ่มไม่เกิน ${lim.limit} ลิตร (${AUDIT_CLASSES[cls] || cls} ตามชีต "${lim.source.sheet}")`
        : `ชีต "${lim.source.sheet}" ไม่มีลิตรของ${AUDIT_CLASSES[cls] || 'รถประเภทนี้'} — เติม${pumpThai(rule.pump)}นับเป็นเกิน (ถ้าควรได้ ให้ทีมเพิ่มลิตรในชีต)`)
    : `${pumpThai(rule.pump)} ได้เพิ่มไม่เกิน ${rule.maxLiters} ลิตร`);
// Liters allowed on top of the standard at each rule's pump: what was filled there BEYOND the standard for that
// pump, capped at the rule's limit for the truck class (so a pump already in the route rate is never counted twice).
// A rule whose class limit is 0 is still returned when something was filled there, so the reason can be shown.
function originAllowances(trip, actual, ctx, standardUp = {}, cls = '') {
    if (clean(trip.direction) !== 'ขาขึ้น') return [];
    const out = [];
    for (const rule of matchOriginExtras(trip.origin, ctx.originExtras)) {
        const beyond = Math.max(0, (Number(actual[rule.pump]) || 0) - (Number(standardUp[rule.pump]) || 0));
        const lim = pickupLimitFor(rule, cls, ctx, trip.origin);
        const allow = Math.min(beyond, lim.limit);
        if (allow > 0 || (beyond > 0 && lim.source)) out.push({ rule, allow, limit: lim.limit, text: pickupLimitText(rule, cls, lim) });
    }
    return out;
}

// Which downhill destinations go with which row of the ลงไกล sheet (settings/fuelAudit.longHaulMap). Trip destinations
// name customers ("วาไรตี้(สมุทรสาคร)"), the sheet names areas ("วาไรตี้ฟู้ดส์ บางโทรัด สมุทรสาคร"), so the link is
// a list the office can edit: place = a word of the sheet row, keywords = words in the trip's destination.
// Default from the real fills at เอกวิทัศน์, Jul–Nov 2026 (330 downhill trips, user decision 2 Dec 2026):
// มหาชัย/กระทุ่มแบน/วีอาร์ฟู้ด 15/20 · วาไรตี้ 30 · ไทยแทน & วีอาร์(ราชบุรี) 40 · สุชาวดี 50 · กุยบุรี 160 all match the
// sheet (วีอาร์(ราชบุรี) by its own name, not the whole province — a loose match is never applied); ฐิตินันท์(สมุทรสาคร) is filled 30 (26 trips) where the sheet's สมุทรสาคร row says 20 → the user chose the
// practice (วาไรตี้ row, with a note); น้ำปลาหอยหลอด → the ราชาชูรส row (assumed, 18W 30 seen). "ฉั่วฮะเส็ง" is NOT a
// keyword: น้ำพริกฉั่วฮะเส็ง / ฉั่วฮะเส็ง(สาย5) are other places (129 downhill trips, never filled at เอกวิทัศน์).
export const DEFAULT_LONG_HAUL_MAP = [
    { place: 'กระทุ่มแบน', keywords: ['กระทุ่มแบน', 'มหาชัย', 'วีอาร์ฟู้ด'], note: '' },
    { place: 'วาไรตี้', keywords: ['วาไรตี้'], note: '' },
    { place: 'วาไรตี้', keywords: ['ฐิตินัน'], note: 'ตามที่เติมจริง (ชีตเขียนสมุทรสาคร 20) — ผู้ใช้เลือก 2 ธ.ค. 69' },
    { place: 'ราชาชูรส', keywords: ['ราชาชูรส', 'หอยหลอด'], note: '' },
    { place: 'ไทยแทน', keywords: ['ไทยแทน', 'วีอาร์(ราชบุรี)', 'วีอาร์2(ราชบุรี)'], note: '' },
    { place: 'อัมพวา', keywords: ['อัมพวา', 'สุชาวดี'], note: '' },
    { place: 'หนองหญ้าปล้อง', keywords: ['หนองหญ้าปล้อง'], note: '' },
    { place: 'กุยบุรี', keywords: ['กุยบุรี'], note: '' },
];
export function normalizeLongHaulMap(list) {
    if (list === false || list == null) return [];
    const arr = Array.isArray(list) ? list : typeof list === 'object' ? Object.values(list) : [];
    return arr.map(e => ({ place: clean(e?.place), keywords: words(e?.keywords), note: clean(e?.note) }))
        .filter(e => squash(e.place) && e.keywords.some(k => squash(k)));
}
// Editor text: one line per entry "แถวในชีต = คำในปลายทาง, คำ … # หมายเหตุ".
export const longHaulMapText = (map) => (map || []).map(e => `${e.place} = ${e.keywords.join(', ')}${e.note ? ` # ${e.note}` : ''}`).join('\n');
// Returns { map, errors[] } — a line without "=" or without words on either side is reported, never half-read.
export function parseLongHaulMapText(text) {
    const map = [], errors = [];
    String(text || '').split(/\r?\n/).forEach((line, i) => {
        const raw = line.trim();
        if (!raw) return;
        const hash = raw.indexOf('#');
        const body = hash >= 0 ? raw.slice(0, hash) : raw;
        const note = hash >= 0 ? raw.slice(hash + 1).trim() : '';
        const eq = body.indexOf('=');
        const e = eq < 0 ? null : normalizeLongHaulMap([{ place: body.slice(0, eq), keywords: body.slice(eq + 1), note }])[0];
        if (e) map.push(e); else errors.push(`บรรทัด ${i + 1}: "${raw}" — ต้องเขียนแบบ แถวในชีต = คำในปลายทาง`);
    });
    return { map, errors };
}
// The ลงไกล allowance for a downhill trip: { pump, limit, row, entry, text } or null when the rate set in force has no
// usable ลงไกล row (sets before 1 Dec 2026 — untouched) or the destination is in no map entry (then { unmapped }).
// Several entries matching with different liters/pumps for this class, an entry whose place names no row (or more
// than one), an unknown truck class or a class the sheet does not list → limit 0 with the reason (never guessed).
export function longHaulLimitFor(destination, cls, ctx) {
    const rows = ctx?.longHaulRows || [];
    if (!rows.length) return null;
    const d = squash(destination);
    const entries = d ? (ctx.longHaulMap || []).filter(e => e.keywords.some(k => squash(k) && d.includes(squash(k)))) : [];
    if (!entries.length) return { unmapped: true, pumps: [...new Set(rows.map(s => s.pump))] };
    const resolved = entries.map(e => ({ e, hits: rows.filter(s => squash(s.destinationLabel).includes(squash(e.place))) }));
    const bad = resolved.find(x => x.hits.length !== 1);
    const sheetName = rows[0].sheet;
    const pumpOf = resolved.find(x => x.hits.length === 1)?.hits[0].pump || rows[0].pump;
    const zero = (text, extra = {}) => ({ pump: pumpOf, limit: 0, text, entry: entries[0], ...extra });
    if (bad) return zero(bad.hits.length
        ? `คำว่า "${bad.e.place}" ในรายการจับคู่ตรงกับหลายแถวในชีต "${sheetName}" (แถว ${bad.hits.map(s => s.row).join(', ')}) — แก้รายการจับคู่ให้ชี้แถวเดียว`
        : `ไม่พบแถว "${bad.e.place}" ในชีต "${sheetName}" ของตารางอัตราที่ใช้กับวันนี้ — แก้รายการจับคู่หรือไฟล์อัตรา`);
    const valOf = (s) => (cls && s.classLiters && cls in s.classLiters ? Number(s.classLiters[cls]) : null);
    const picked = resolved.map(x => x.hits[0]);
    const row = picked[0];
    // Entries pointing at DIFFERENT rows are ambiguous even when the liters happen to be equal: which area the trip
    // went to is not established (Codex round 1) → 0 + note.
    if (picked.some(s => s !== row)) {
        return zero(`ปลายทางนี้ตรงกับหลายแถวในรายการจับคู่ (${[...new Set(picked.map(s => s.destinationLabel))].join(' / ')}) — แก้รายการจับคู่ให้เหลือแถวเดียว`);
    }
    const at = `ปลายทางนี้ = แถว "${row.destinationLabel}" ชีต "${row.sheet}"${entries.find(e => e.note)?.note ? ` (${entries.find(e => e.note).note})` : ''}`;
    if (!cls) return zero(`${at} แต่ไม่รู้ประเภทรถ (ทะเบียนไม่อยู่ในหน้าทะเบียนรถ) — เติม${pumpThai(row.pump)}นับเป็นปั๊มอื่น`, { row });
    const v = valOf(row);
    if (!(v > 0)) return zero(`${at} แต่ชีตไม่มีลิตรของ${AUDIT_CLASSES[cls] || 'รถประเภทนี้'} — เติม${pumpThai(row.pump)}นับเป็นปั๊มอื่น (ถ้าควรได้ ให้ทีมเพิ่มลิตรในชีต)`, { row });
    return { pump: row.pump, limit: v, row, entry: entries[0], text: `${pumpThai(row.pump)} ได้เพิ่มไม่เกิน ${v} ลิตร (${AUDIT_CLASSES[cls] || cls}) · ${at}` };
}

export function buildAuditContext(standards, vehicles, opts = {}) {
    const std = {}, drop = {}, pickupLimits = {}, longHaulRows = [];
    let emptyKpp = null;
    for (const s of standards || []) {
        // Pickup rows by pump; a row with no liters at all or no readable place is never used.
        if (s.cls === PICKUP_CLASS) {
            if (s.pump && !s.duplicateOf && pickupPlace(s.destinationLabel) && Object.keys(s.classLiters || {}).length) (pickupLimits[s.pump] ||= []).push(s);
            continue;
        }
        // ลงไกล rows: a row marked "*" (filled at another pump), without a pump, place or liters is never used.
        if (s.cls === LONG_HAUL_CLASS) {
            // The same area twice with DIFFERENT figures is kept twice, so a trip mapped to it gets "หลายแถว" → 0 + note
            // (never the first row picked for the checker); an exact repeat is used once. (Codex round 1, 2 Dec 2026)
            const contradicts = (s.flags || []).some(f => f.startsWith('ขัดกับแถว'));
            if (s.pump && s.pump !== PAISAN && (!s.duplicateOf || contradicts) && !s.starred && squash(s.destinationLabel) && Object.keys(s.classLiters || {}).length) longHaulRows.push(s);
            continue;
        }
        if (s.cls === DROP_CLASS) { if (s.destination && !s.duplicateOf) drop[s.destination] = s; continue; }
        if (s.cls === EMPTY_KPP_CLASS) { if (!emptyKpp && Number(s.extraLiters) > 0) emptyKpp = s; continue; }
        if (!s.duplicateOf && s.destination) std[standardKey(s)] = s;
    }
    // The vehicle master lists a 10-wheel head twice: "70-8901" (10W, running alone) and "70-8901-8158"
    // (18W = head + trailer). Keep both: exact plate first, then by head.
    const vehFull = {}, vehHead = {};
    for (const v of vehicles || []) {
        const full = normPlate(v.registrationNumber);
        if (!full) continue;
        vehFull[full] = v;
        const h = vehHead[plateKey(full)] ||= { solo: null, pairs: [] };
        if (full.split('-').length >= 3) h.pairs.push(v); else h.solo = v;
    }
    const destinations = new Set((standards || []).map(s => s.destination).filter(Boolean));
    // Downhill (ขาล่อง) liters per truck class: the usual value in the sheet (พ่วง 180, สิบล้อ 120…). The victor
    // figure only counts rows that actually name one ("180 (victor190)").
    const downDefault = {};
    for (const cls of new Set((standards || []).map(s => s.cls))) {
        const rows = (standards || []).filter(s => s.cls === cls && s.down && !s.duplicateOf);
        if (!rows.length) continue;
        const down = modeOf(rows, 'down');
        const victorRows = rows.filter(s => s.downVictor && s.downVictor !== s.down);
        downDefault[cls] = { down, downVictor: victorRows.length ? modeOf(victorRows, 'downVictor') : down };
    }
    return { std, drop, emptyKpp, pickupLimits, longHaulRows, longHaulMap: normalizeLongHaulMap(opts.longHaulMap === undefined ? DEFAULT_LONG_HAUL_MAP : opts.longHaulMap), vehFull, vehHead, destinations, downDefault, originExtras: normalizeOriginExtras(opts.originExtras),
        downOnUphill: new Set(normalizeDestinationList(opts.downOnUphill === undefined ? DEFAULT_DOWN_ON_UPHILL : opts.downOnUphill)) };
}

// Which vehicle-master row describes the truck on this trip. Returns { vehicle, note }.
export function vehicleForPlate(plate, ctx) {
    const full = normPlate(plate);
    const h = ctx.vehHead?.[plateKey(full)];
    if (ctx.vehFull?.[full]) {
        const v = ctx.vehFull[full];
        const soloWithPairs = full.split('-').length < 3 && h?.pairs.length;
        return { vehicle: v, note: soloWithPairs ? `หัวนี้มีหางพ่วงในหน้าทะเบียนรถ (${h.pairs.map(p => p.registrationNumber).join(', ')}) — ถ้าเที่ยวนี้ลากหาง ให้เขียนเลขหางในกระดานคิว` : '', towOption: soloWithPairs ? h.pairs[0] : null };
    }
    if (!h) return { vehicle: null, note: '' };
    // head-trailer = exactly 3 parts ("70-8901-8158"); anything else unknown is left unmatched
    const towing = full.split('-').length === 3;
    if (towing) {
        if (h.pairs.length) return { vehicle: h.pairs[0], note: `ทะเบียนหาง "${clean(plate)}" ไม่ตรงกับในหน้าทะเบียนรถ — ใช้ประเภทของ ${h.pairs[0].registrationNumber}` };
        // A rigid truck towing a trailer runs on the trailer rate (as TMS TrailerClass: 10W → พ่วง, 6W → 6ล้อพ่วงตู้).
        const type = clean(h.solo?.vehicleType);
        const tow = /^10|สิบล้อ/.test(type) ? 'พ่วง' : /^6|หกล้อ/.test(type) ? '6ล้อพ่วงตู้' : type;
        return { vehicle: h.solo ? { ...h.solo, vehicleType: tow } : null, note: `ลากหาง ${clean(plate)} แต่ไม่มีคู่หัว-หางนี้ในหน้าทะเบียนรถ — ตรวจแบบ${tow}` };
    }
    const vehicle = h.solo || h.pairs[0];
    const both = h.solo && h.pairs.length;
    const note = both ? `หัวนี้มีหางพ่วงในหน้าทะเบียนรถ (${h.pairs.map(v => v.registrationNumber).join(', ')}) — ถ้าเที่ยวนี้ลากหาง ให้เขียนเลขหางในกระดานคิว` : '';
    return { vehicle, note, towOption: both ? h.pairs[0] : null };
}

// Downhill trip (from the Transport คิวขาล่อง sheet) with liters filled: compare with the class's downhill rate.
function auditDownhillTrip(trip, ctx, tolerance, actual, actualTotal, vc, baht, bahtTotal, plateNote) {
    const base = { trip, leg: 'down', cls: vc.cls, model: vc.model || '', origin: clean(trip.origin), destination: clean(trip.destination), actual, actualTotal, baht, bahtTotal, flags: plateNote ? [plateNote] : [], downStatus: '' };
    if (bahtTotal) base.flags.push(`เติมเป็นเงิน ${bahtTotal.toLocaleString()} บาท (ไม่มีอัตราเป็นเงิน)`);
    if (!actualTotal) return { ...base, status: 'no-rate', reason: 'เติมเป็นเงินอย่างเดียว ไม่มีลิตรให้เทียบ', diff: 0, expected: {}, expectedTotal: 0 };
    if (!vc.cls) return { ...base, status: 'no-rate', reason: vc.reason, diff: 0, expected: {}, expectedTotal: 0 };
    const def = ctx.downDefault?.[vc.cls];
    if (!def) return { ...base, status: 'no-rate', reason: `ไม่มีอัตราขาล่องของ ${AUDIT_CLASSES[vc.cls]}`, diff: 0, expected: {}, expectedTotal: 0 };
    const down = vc.model === 'victor' ? def.downVictor : def.down;
    const expected = { [PAISAN]: down };
    // ลงไกล (rate sets with that sheet, from 1 Dec 2026): what was filled at the sheet's pump counts as expected up to the
    // class limit — an ALLOWANCE (not filling it is not "under"; above the limit is "over").
    const lh = longHaulLimitFor(trip.destination, vc.cls, ctx);
    let longHaul = null;
    if (lh && !lh.unmapped) {
        const at = Number(actual[lh.pump]) || 0;
        const allow = Math.min(at, lh.limit);
        if (allow > 0) expected[lh.pump] = allow;
        if (at > 0) base.flags.push(`งานลงไกล: ${lh.text} (นับ ${allow})`);
        longHaul = { pump: lh.pump, limit: lh.limit, allow, tolerance };
    } else if (lh?.unmapped && lh.pumps.some(p => Number(actual[p]) > 0)) {
        base.flags.push(`ปลายทาง "${clean(trip.destination)}" ไม่อยู่ในรายการจับคู่งานลงไกล — ถ้าเป็นงานลงไกล ให้เพิ่มคำของปลายทางนี้ในการตั้งค่า "จับคู่ปลายทางงานลงไกล"`);
    }
    const expectedTotal = Object.values(expected).reduce((a, b) => a + b, 0);
    const perPump = [...new Set([PAISAN, ...Object.keys(actual)])].map(k => ({ key: k, expected: expected[k] || 0, actual: Number(actual[k]) || 0 })).map(p => ({ ...p, diff: p.actual - p.expected }));
    const off = perPump.filter(p => !p.expected && p.actual);
    if (off.length) base.flags.push(`เติมปั๊มอื่นแทนไพศาล: ${off.map(p => `${pumpThai(p.key)} ${p.actual} ลิตร`).join(', ')}`);
    const diff = actualTotal - expectedTotal;
    const status = diff > tolerance ? 'over' : diff < -tolerance ? 'under' : perPump.some(p => Math.abs(p.diff) > tolerance) ? 'wrong-pump' : 'ok';
    return { ...base, status, expected, expectedTotal, perPump, diff, down, ...(longHaul ? { longHaul } : {}) };
}

// Audit one trip. Returns null when the trip is out of scope (partner truck, no fuel at all).
// When the board wrote only the head plate of a truck that also runs with a trailer, check both ways:
// if the fill matches the trailer (พ่วง) rate in total but not the solo rate, the trailer was most likely
// just left off the board — use the trailer rate and say so.
// opts.vehicle: judge with this vehicle (entry-form suggestions: the plate or the typed class); opts.expectOnly: return
// the expected liters even when nothing was filled yet (used by suggestFill).
export function auditTrip(trip, ctx, tolerance = 0, opts = {}) {
    const { towOption } = vehicleForPlate(trip.plate, ctx);
    const uphill = clean(trip.direction) === 'ขาขึ้น';
    // Empty trailer left at กพ. (sheet rule, read from the rate data). Without the rule in the data the trip is a
    // manual check — never silently a full towing trip (the dispatcher said the trailer was left at กพ.).
    const emptyKpp = uphill && isEmptyTrailerToKpp(trip);
    const headMode = emptyKpp ? (ctx.emptyKpp ? 'kpp-empty' : 'kpp-empty-norule') : uphill && isDropAtNsw(trip) ? 'nsw' : '';
    if (opts.vehicle) {
        // A drop says the truck was towing: a solo head with a known pair is judged as the pair (same as below).
        const v = headMode && towOption && opts.vehicle !== towOption && vehicleClassOf(opts.vehicle).cls in TOW_OF ? towOption : opts.vehicle;
        return auditTripAs(trip, ctx, tolerance, v, headMode, !!opts.expectOnly);
    }
    // A trailer was dropped, so the truck WAS towing: judge it as its head+trailer pair (keeps e.g. a victor model).
    if (headMode && towOption) {
        const r = auditTripAs(trip, ctx, tolerance, towOption, headMode);
        if (r) r.flags = r.flags.filter(f => !f.startsWith('หัวนี้มีหางพ่วง'));
        return r;
    }
    const first = auditTripAs(trip, ctx, tolerance, null, headMode);
    if (!first || !towOption || first.leg === 'down' || first.status === 'no-rate' || first.status === 'manual' || headMode) return first;
    if (Math.abs(first.diff) <= tolerance) return first;
    const towed = auditTripAs(trip, ctx, tolerance, towOption, '');
    if (towed && towed.status !== 'no-rate' && Math.abs(towed.diff) <= tolerance) {
        towed.flags = [`กระดานคิวเขียนแค่ทะเบียนหัว แต่ลิตรรวมตรงกับอัตรา${AUDIT_CLASSES[towed.cls] || ''}ของ ${towOption.registrationNumber} — ตรวจแบบลากหาง (ควรเขียนเลขหางในกระดาน)`,
            ...towed.flags.filter(f => !f.startsWith('หัวนี้มีหางพ่วง'))];
        return towed;
    }
    return first;
}

// headMode: '' (normal) | 'nsw' (trailer dropped at นครสวรรค์) | 'kpp-empty' (empty trailer towed to กพ. and left
// there — sheet rule "พ่วง ลากหางเปล่า ไปตัดไว้ที่ กำแพง น้ำมันจ่ายเป็นรถสิบล้อ + เพิ่ม N ลิตร", user confirmed 17 Nov 2026)
// | 'kpp-empty-norule' (same, but the rule is not in the imported rate data yet → manual check).
// In both drop modes the uphill is charged at the head's own rate and the downhill at the towing rate.
function auditTripAs(trip, ctx, tolerance, forcedVehicle, headMode = '', expectOnly = false) {
    const dir = clean(trip.direction);
    if (dir !== 'ขาขึ้น' && dir !== 'ขาล่อง') return null;
    const actual = { ...(trip.gasStationsLiters || {}) };
    const baht = { ...(trip.gasStationsBaht || {}) };
    const actualTotal = Object.values(actual).reduce((a, b) => a + (Number(b) || 0), 0);
    const bahtTotal = Object.values(baht).reduce((a, b) => a + (Number(b) || 0), 0);
    if (!actualTotal && !bahtTotal && !expectOnly) return null;
    const found = vehicleForPlate(trip.plate, ctx);
    const vehicle = forcedVehicle || found.vehicle;
    const plateNote = forcedVehicle ? '' : found.note;
    const vc = vehicleClassOf(vehicle);
    if (vc.partner) return null;
    if (dir === 'ขาล่อง') return auditDownhillTrip(trip, ctx, tolerance, actual, actualTotal, vc, baht, bahtTotal, plateNote);
    const destination = canonDestination(trip.destination);
    const origin = canonOrigin(trip.origin);
    const base = { trip, cls: vc.cls, model: vc.model || '', origin, destination, actual, actualTotal, baht, bahtTotal, flags: plateNote ? [plateNote] : [] };
    if (bahtTotal) base.flags.push(`เติมเป็นเงิน ${bahtTotal.toLocaleString()} บาท (ไม่มีอัตราเป็นเงิน)`);
    const none = (reason) => ({ ...base, status: 'no-rate', reason, diff: 0, expected: {}, expectedTotal: 0, downStatus: '' });
    const manual = (reason) => ({ ...base, status: 'manual', reason, diff: 0, expected: {}, expectedTotal: 0, downStatus: '' });
    const EMPTY_LABEL = 'ลากหางเปล่าไปตัดไว้ที่กำแพงเพชร';
    if (headMode === 'kpp-empty-norule') return manual(`${EMPTY_LABEL} — ตารางอัตราในระบบยังไม่มีกฎ "เพิ่ม … ลิตร" (นำเข้าไฟล์อัตราใหม่) ตรวจเอง`);
    // The sheet writes the empty-trailer rule for พ่วง only ("จ่ายเป็นรถสิบล้อ"); other classes are not guessed.
    let mode = headMode;
    if (mode === 'kpp-empty' && vc.cls !== '18W') return manual(`${EMPTY_LABEL} — กฎในตารางอัตราเขียนไว้สำหรับรถพ่วงเท่านั้น (รถนี้เป็น${AUDIT_CLASSES[vc.cls] || 'ประเภทอื่น'}) ตรวจเอง`);
    // Trailer left at Kamphaeng Phet: the special table has total liters only (no pump) → manual check.
    // User rule (17 Nov 2026): "ถ้าเป็นรถพ่วง ไปสาขา กพ. จ่าย 80 ลิตร" — when the trip itself ends at กำแพงเพชร
    // (head delivers to a shop there, trailer left at the branch), it is an ordinary พ่วง trip to กพ.: the normal
    // rate row applies, so fall through. The special table is for heads that go on beyond กพ.
    const kppEndsHere = destination === 'กำแพงเพชร';
    if (isDropAtKpp(trip) && !kppEndsHere && mode !== 'kpp-empty') {
        const d = ctx.drop?.[destination];
        // The drop table has no downhill figure, but the ไพศาล downhill fill is often written on this trip —
        // name it so a normal downhill fill is not read as an overfill.
        const paisan = Number(actual[PAISAN]) || 0;
        const paisanNote = paisan ? ` · ในยอดนี้มีปั๊มไพศาล ${paisan} ลิตร ซึ่งอาจเป็นการเติมขาล่อง` : '';
        // The drop table has no pump split, so the whole fill at a rule's pump (up to the limit) is allowed on top.
        const extras = originAllowances(trip, actual, ctx, {}, vc.cls);
        const extra = extras.reduce((a, x) => a + x.allow, 0);
        const extraNote = extras.map(x => ` · ${x.rule.label || 'เติมเพิ่มตามต้นทาง'}: ${x.text} (นับ ${x.allow})`).join('');
        const allowed = d ? d.upTotal + extra : 0;
        const reason = d
            ? `เที่ยวถอดหางที่กำแพงเพชร — อัตราพิเศษ ${d.parts.map(p => `${p.part}→${p.destination} ${p.liters}`).join(' + ')} = ${d.upTotal} ลิตร (ไม่ระบุปั๊ม ไม่รวมขาล่อง)${extraNote} · เติมจริงรวม ${actualTotal} ลิตร (ต่าง ${actualTotal - allowed > 0 ? '+' : ''}${actualTotal - allowed})${paisanNote}`
            : `เที่ยวถอดหางที่กำแพงเพชร — ตารางถอดหางไม่มีปลายทาง "${clean(trip.destination) || '-'}" ตรวจกับหัวหน้างาน${extraNote}${paisanNote}`;
        return { ...base, status: 'manual', reason, diff: d ? actualTotal - allowed : 0, expected: {}, expectedTotal: allowed, downStatus: '' };
    }
    if (!vc.cls) return none(vc.reason);
    if (!origin) return none(`ต้นทาง "${clean(trip.origin)}" เป็นสาขาอื่น (ตารางมีแค่ กรุงเทพ / นครสวรรค์)`);
    if (!destination) return none(`ปลายทาง "${clean(trip.destination) || '-'}" ไม่อยู่ในตารางอัตรา`);
    // Trailer dropped (at นครสวรรค์, or an empty trailer at กพ.) (user rules, 17 Nov 2026): the head runs on alone at
    // its own rate — a พ่วง's head is a 10-wheeler, a 6-wheel box trailer's head a 6-wheeler — and comes back towing
    // the trailer, so the downhill fill follows the towing rate (seen on real trips: จิตตมาศ 50 + ไพศาล 180 to กพ.).
    // NSW: not when the trip ends at นครสวรรค์ itself (the trailer was towed the whole way).
    const pick = (cls, variant) => ctx.std[`${cls}|${origin}|${destination}|${variant}`];
    const pickV = (cls) => (vc.model === 'sino' && pick(cls, 'sino')) || pick(cls, 'standard');
    const viaRows = (cls) => Object.keys(VIA).map(v => (vc.model === 'sino' && pick(cls, `${v}_sino`)) || pick(cls, v)).filter(Boolean);
    const dropLabel = mode === 'kpp-empty' ? EMPTY_LABEL : 'ตัดหางที่นครสวรรค์';
    let headDrop = !!mode && (mode !== 'nsw' || destination !== 'นครสวรรค์') && (vc.cls in HEAD_OF || vc.cls in TOW_OF);
    let upCls = headDrop ? (HEAD_OF[vc.cls] || vc.cls) : vc.cls;
    const downCls = headDrop ? (TOW_OF[upCls] || vc.cls) : vc.cls;
    // Only "ตีเข้า กทม / ตีเข้า นครสวรรค์" rates for this place: the trip does not say which applies → manual check
    // with both figures (never one picked for the person). Checked for the head class, the towing class after a
    // fallback, and the towing class used for the downhill.
    const viaManual = (cls) => {
        if (pickV(cls) || !viaRows(cls).length) return null;
        const lbl = (x) => `${VIA[viaBase(x.variant)]} ${x.upTotal} ลิตร (${Object.entries(x.up || {}).map(([k, v]) => `${pumpThai(k)} ${v}`).join(' + ') || '-'})`;
        return manual(`ตารางแยกอัตรา${AUDIT_CLASSES[cls] || ''} ${origin} → ${destination} ตามการตีรถเข้า: ${viaRows(cls).map(lbl).join(' / ')} — เที่ยวไม่ได้ระบุว่าตีเข้าที่ไหน ตรวจเอง · เติมจริงรวม ${actualTotal} ลิตร`);
    };
    const viaUp = viaManual(upCls);
    if (viaUp) return viaUp;
    if (headDrop && !pickV(upCls)) {
        // Empty trailer: the rule is "สิบล้อ + N" — without a 10-wheel rate there is nothing to apply → manual.
        if (mode === 'kpp-empty') return manual(`${EMPTY_LABEL} แต่ตารางไม่มีอัตรา${AUDIT_CLASSES[upCls]}ไป ${destination} — ตรวจเอง`);
        // NSW drop: no head-alone rate for this route → fall back to the towing rate, and say so.
        base.flags.push(`${dropLabel} แต่ตารางไม่มีอัตรา${AUDIT_CLASSES[upCls]}ไป ${destination} — ใช้อัตรา${AUDIT_CLASSES[downCls]}แทน`);
        headDrop = false; upCls = downCls; base.rateCls = downCls;
    }
    const viaAny = viaManual(upCls) || (upCls !== downCls && viaManual(downCls));
    if (viaAny) return viaAny;
    const s = pickV(upCls);
    if (!s) return none(`ไม่มีอัตรา ${AUDIT_CLASSES[upCls]} ${origin} → ${destination}`);
    // Downhill comes from the towing class's row for THIS route only — a class-wide default may not match
    // the route, so when the row is missing the downhill fill is left unchecked (and the note says so).
    const sDown = upCls === downCls ? s : (pickV(downCls) || { down: 0, downVictor: 0 });
    if (headDrop) {
        base.rateCls = upCls;
        base.flags.push(sDown.down
            ? `${dropLabel} — ขาขึ้นคิดอัตรา${AUDIT_CLASSES[upCls]} (ตัวแม่) ขาล่องคิดอัตรา${AUDIT_CLASSES[downCls]} (ลากหางกลับ)`
            : `${dropLabel} — ขาขึ้นคิดอัตรา${AUDIT_CLASSES[upCls]} (ตัวแม่) · ไม่มีอัตราขาล่องของ${AUDIT_CLASSES[downCls]} จึงไม่ได้ตรวจขาล่อง`);
    }
    const emptyExtra = headDrop && mode === 'kpp-empty' ? Number(ctx.emptyKpp?.extraLiters) || 0 : 0;

    const down = vc.model === 'victor' ? sDown.downVictor : sDown.down;
    const expected = { ...s.up };
    // Extra fill allowed by pickup place (settings, e.g. "รับของชลบุรี: เต็กย้ง ได้ไม่เกิน 53 ลิตร" from the company's
    // old fuel base — the official sheet has no ชลบุรี origin). An ALLOWANCE, not a requirement: what was filled at
    // that pump counts as expected up to the limit, so not filling it is not "under" and an overfill still shows.
    // The truck that picked up is the whole vehicle (vc.cls), also when its trailer is dropped later on the way.
    for (const { rule, allow, text } of originAllowances(trip, actual, ctx, s.up, vc.cls)) {
        if (allow > 0) expected[rule.pump] = (expected[rule.pump] || 0) + allow;
        base.flags.push(`${rule.label || 'เติมเพิ่มตามต้นทาง'}: ${text} (นับ ${allow})`);
    }
    // Empty trailer left at กพ.: "+N ลิตร" on top of the head's rate, pump not named in the sheet → an allowance of up
    // to N liters over the standard, first at the other uphill pumps, then at ไพศาล (after its downhill share).
    let emptyLeft = emptyExtra; const emptyUsed = [];
    const takeEmpty = (k) => {
        const beyond = Math.max(0, (Number(actual[k]) || 0) - (expected[k] || 0));
        const take = Math.min(beyond, emptyLeft);
        if (take > 0) { expected[k] = (expected[k] || 0) + take; emptyLeft -= take; emptyUsed.push(`${pumpThai(k)} ${take}`); }
        return take;
    };
    if (emptyExtra) for (const k of Object.keys(actual)) if (k !== PAISAN && emptyLeft > 0) takeEmpty(k);
    // The downhill ไพศาล fill is often written on the uphill trip, but not always. Assume whichever reading
    // (downhill included or not) is closer to what was filled at ไพศาล, so an uphill overfill there is not
    // mistaken for a downhill fill that came up short.
    const upPaisan = s.up[PAISAN] || 0;
    const actPaisan = Number(actual[PAISAN]) || 0;
    let downhillRecorded = false;
    if (down) {
        if (Math.abs(actPaisan - (upPaisan + down)) < Math.abs(actPaisan - upPaisan)) { expected[PAISAN] = upPaisan + down; downhillRecorded = true; }
        else base.flags.push(`ขาล่องไพศาล ${down} ลิตร ไม่ได้บันทึกในเที่ยวนี้`);
    }
    const paisanExtra = emptyExtra && emptyLeft > 0 ? takeEmpty(PAISAN) : 0;
    if (emptyExtra) base.flags.push(`ลากหางเปล่า: ได้เพิ่มไม่เกิน ${emptyExtra} ลิตร ตามตารางอัตรา (${ctx.emptyKpp.sheet} แถว ${ctx.emptyKpp.row})${emptyUsed.length ? ` — นับ ${emptyUsed.join(', ')}` : ''}`);
    const expectedTotal = Object.values(expected).reduce((a, b) => a + b, 0);
    const pumps = [...new Set([...Object.keys(expected), ...Object.keys(actual)])];
    const perPump = pumps.map(k => ({ key: k, expected: expected[k] || 0, actual: Number(actual[k]) || 0 }))
        .map(p => ({ ...p, diff: p.actual - p.expected }));
    const offPumps = perPump.filter(p => !p.expected && p.actual);
    if (offPumps.length) base.flags.push(`เติมปั๊มที่ไม่อยู่ในอัตรา: ${offPumps.map(p => `${pumpThai(p.key)} ${p.actual} ลิตร`).join(', ')}`);
    const diff = actualTotal - expectedTotal;
    let status;
    if (diff > tolerance) status = 'over';
    else if (diff < -tolerance) status = 'under';
    else if (perPump.some(p => Math.abs(p.diff) > tolerance)) status = 'wrong-pump';
    else status = 'ok';
    if (s.flags.length) base.flags.push(`อัตราแถวนี้มีข้อสังเกต: ${s.flags.join('; ')}`);
    // Downhill (ขาล่อง) check: the ไพศาล fill written on the uphill trip, minus the uphill share and any empty-trailer
    // extra counted at ไพศาล.
    const downActual = downhillRecorded ? actPaisan - upPaisan - paisanExtra : 0;
    let downStatus = '';
    if (down) {
        if (!downhillRecorded) downStatus = 'missing';
        else if (downActual - down > tolerance) downStatus = 'over';
        else if (downActual - down < -tolerance) downStatus = 'under';
        else downStatus = 'ok';
    }
    return { ...base, status, standard: s, expected, expectedTotal, perPump, diff, down, downhillRecorded, downActual, downStatus };
}

export const DOWN_STATUS = {
    'ok': { label: 'ตรง', cls: 'text-green-400' },
    'over': { label: 'เกิน', cls: 'text-red-400' },
    'under': { label: 'ขาด', cls: 'text-amber-300' },
    'missing': { label: 'ไม่ได้บันทึก', cls: 'text-gray-400' },
};

export const AUDIT_STATUS = {
    'ok': { label: 'ตรง', cls: 'bg-green-700' },
    'over': { label: 'เติมเกิน', cls: 'bg-red-700' },
    'under': { label: 'เติมขาด', cls: 'bg-amber-700' },
    'wrong-pump': { label: 'ผิดปั๊ม', cls: 'bg-purple-700' },
    'manual': { label: 'ต้องตรวจเอง', cls: 'bg-sky-700' },
    'no-rate': { label: 'ไม่มีอัตรา', cls: 'bg-slate-600' },
};

// ---- Driver name aliases (board short names → full names), confirmed by the user (17 Nov 2026) ----
// Stored in settings/fuelAudit.driverAliases as [{ from, to }] (false = none); used only when auditing — the stored
// trips keep their board names.
export function normalizeDriverAliases(list) {
    const map = {};
    for (const a of Object.values(list || {})) {
        const from = clean(a?.from), to = clean(a?.to);
        if (from && to && from !== to) map[from] = to;
    }
    return map;
}
// The trip as the audit sees it: board name replaced by the confirmed full name (board name kept in driverBoard).
export function applyDriverAlias(trip, map) {
    const key = clean(trip?.driver);
    // Own keys only: a driver named like an Object property ("constructor", "toString") must not match.
    const full = map && Object.prototype.hasOwnProperty.call(map, key) ? map[key] : '';
    return full ? { ...trip, driver: full, driverBoard: trip.driver } : trip;
}

/**
 * The confirmed proposal file (sheet "จับคู่ชื่อ": ชื่อในกระดานคิว | … | ชื่อเต็มที่เสนอ | … | ยืนยัน) → aliases.
 * "ยืนยัน" = ใช่ / ถูก / yes / ✓ → the proposed full name; ไม่ / ไม่ใช่ / ผิด / no / ✗ or blank → not used; any other
 * text = the full name the user typed instead. Nothing ambiguous is saved: a full name missing from the drivers
 * master, a board name confirmed to two different people, a board name that is itself another driver's full name,
 * or a chain (a target that is also a board name) goes to `conflicts` for the user to fix in the file.
 */
export function parseDriverAliasSheet(rows, masterNames = []) {
    const hi = (rows || []).slice(0, 5).findIndex(r => { const h = (r || []).map(clean); return h.includes('ชื่อในกระดานคิว') && h.includes('ยืนยัน'); });
    const H = hi >= 0 ? rows[hi].map(clean) : [];
    const iS = H.indexOf('ชื่อในกระดานคิว'), iP = H.indexOf('ชื่อเต็มที่เสนอ'), iY = H.indexOf('ยืนยัน');
    const empty = { aliases: [], skipped: [], conflicts: [] };
    if (iS < 0 || iP < 0 || iY < 0) return { ...empty, error: 'ไม่ใช่ไฟล์จับคู่ชื่อคนขับ (ต้องมีช่อง ชื่อในกระดานคิว / ชื่อเต็มที่เสนอ / ยืนยัน)' };
    const master = new Set(masterNames.map(clean).filter(Boolean));
    if (!master.size) return { ...empty, error: 'ยังไม่มีรายชื่อคนขับในระบบ (หน้า "คนขับ") — ตรวจชื่อเต็มไม่ได้ ลองใหม่อีกครั้ง' };
    const YES = /^(ใช่|ถูก|ถูกต้อง|ยืนยัน|yes|y|ok|✓|✔|1|true)$/i;
    const NO = /^(ไม่|ไม่ใช่|ผิด|ไม่ถูก|ไม่ยืนยัน|no|n|x|✗|✘|0|false|-)$/i;
    const picked = [], skipped = [], conflicts = [];
    for (const r of rows.slice(hi + 1)) {
        const from = clean(r?.[iS]);
        if (!from) continue;
        const said = clean(r?.[iY]);
        if (!said || NO.test(said)) { skipped.push(from); continue; }
        const to = YES.test(said) ? clean(r?.[iP]) : said;
        if (!to) { skipped.push(from); continue; }
        if (!master.has(to)) { conflicts.push({ from, to, reason: 'ชื่อเต็มไม่อยู่ในหน้า "คนขับ"' }); continue; }
        if (from !== to) picked.push({ from, to });
    }
    // Ambiguity checks over the whole file.
    const targets = {}; for (const a of picked) (targets[a.from] ||= new Set()).add(a.to);
    const froms = new Set(picked.map(a => a.from));
    const aliases = [], seen = new Set();
    for (const a of picked) {
        if (targets[a.from].size > 1) { conflicts.push({ ...a, reason: `ชื่อในกระดานนี้ถูกยืนยันเป็นหลายคน (${[...targets[a.from]].join(' / ')})` }); continue; }
        if (master.has(a.from)) { conflicts.push({ ...a, reason: 'ชื่อในกระดานตรงกับชื่อเต็มของคนขับอีกคน' }); continue; }
        if (froms.has(a.to)) { conflicts.push({ ...a, reason: 'ชื่อเต็มนี้ถูกจับคู่ต่ออีกทอด' }); continue; }
        if (seen.has(a.from)) continue; // same pair listed twice
        seen.add(a.from);
        aliases.push(a);
    }
    return { aliases, skipped, conflicts, error: '' };
}

// ---- What the entry forms should suggest (user, 17 Nov 2026: "ผมว่าคุณผิดแล้ว" — the form card still read the old
// route table, e.g. 18W โกดังสาย 3 → พิษณุโลก จิตตมาศ 180, while the official sheet says จิตตมาศ 80 + ไพศาล ขาล่อง 180).
// Built on auditTrip itself (expectOnly), so the form suggests exactly what the audit will expect — trailer drops,
// head+trailer pairs, victor/sino, origin extras all included — and the two can never drift apart.

// Destinations whose downhill ไพศาล fill the board writes on the UPHILL record (settings/fuelAudit.downOnUphill).
// Default from real trips Jul–Nov 2026: 99–100% for these; 0% for เชียงใหม่ แม่สอด ลำพูน แม่สาย เชียงราย แพร่.
export const DEFAULT_DOWN_ON_UPHILL = ['นครสวรรค์', 'พิษณุโลก', 'กำแพงเพชร', 'เพชรบูรณ์', 'ตาก', 'บึงสามพัน'];
export function normalizeDestinationList(list) {
    if (list === false || list == null) return [];
    const arr = Array.isArray(list) ? list : typeof list === 'object' ? Object.values(list) : String(list).split(',');
    return [...new Set(arr.map(x => canonDestination(x) || clean(x)).filter(Boolean))];
}

/**
 * q: { vehicleType, plate, origin, destination, direction, jobDetail, notes, queueType, trailerDrop }.
 * Returns { ok:true, cls, rateCls, model, origin, destination, up, down, downOnUp, fillUp, fillWithDown, fill, extras,
 *           notes, sheet, row } or { ok:false, reason }. fill = the default (with the downhill when downOnUp).
 */
export function suggestFill(q, ctx) {
    const dir = clean(q.direction) || 'ขาขึ้น';
    // Vehicle: the plate's master row; a head typed with a towing class uses its pair; unknown plate → typed class.
    let vehicle = null; const notes = [];
    if (clean(q.plate)) {
        const f = vehicleForPlate(q.plate, ctx);
        vehicle = f.vehicle;
        const typed = clean(q.vehicleType) ? vehicleClassOf({ vehicleType: q.vehicleType, driveType: 'รถบริษัท' }).cls : null;
        if (vehicle && typed && f.towOption && vehicleClassOf(vehicle).cls !== typed && vehicleClassOf(f.towOption).cls === typed) vehicle = f.towOption;
        if (!vehicle) notes.push('ทะเบียนนี้ไม่อยู่ในหน้าทะเบียนรถ — หน้าตรวจการเติมจะตรวจเที่ยวนี้ไม่ได้ (เพิ่มทะเบียนก่อน)');
    }
    if (!vehicle) vehicle = { vehicleType: q.vehicleType, driveType: 'รถบริษัท' };
    const vc = vehicleClassOf(vehicle);
    if (vc.partner) return { ok: false, reason: 'รถร่วม — ไม่มีอัตราในตาราง' };
    if (!vc.cls) return { ok: false, reason: vc.reason };
    const model = vc.model || '';
    if (dir === 'ขาล่อง') {
        const def = ctx.downDefault?.[vc.cls];
        if (!def) return { ok: false, reason: `ไม่มีอัตราขาล่องของ ${AUDIT_CLASSES[vc.cls]}` };
        const down = model === 'victor' ? def.downVictor : def.down;
        notes.push('ถ้าเที่ยวขาขึ้นของรอบนี้บันทึกไพศาลขาล่องไว้แล้ว (เส้นเหนือล่าง เช่น นว./พิษณุโลก/กพ.) ไม่ต้องเติมซ้ำในเที่ยวขาล่อง');
        return { ok: true, cls: vc.cls, rateCls: vc.cls, model, origin: clean(q.origin), destination: clean(q.destination), up: {}, down, downOnUp: false,
            fillUp: {}, fillWithDown: { [PAISAN]: down }, fill: {}, extras: [], notes, sheet: '', row: '', downOnly: true };
    }
    if (!clean(q.origin) || !clean(q.destination)) return { ok: false, reason: 'กรอกต้นทางและปลายทางให้ครบ' };
    const trip = { direction: 'ขาขึ้น', plate: clean(q.plate), origin: q.origin, destination: q.destination, jobDetail: q.jobDetail || '',
        notes: q.notes || '', queueType: q.queueType || '', trailerDrop: q.trailerDrop || '', gasStationsLiters: {}, gasStationsBaht: {} };
    const r = auditTrip(trip, ctx, 0, { vehicle, expectOnly: true });
    if (!r) return { ok: false, reason: 'คำนวณไม่ได้' };
    if (r.status === 'no-rate' || r.status === 'manual') return { ok: false, reason: r.reason, notes };
    // With nothing filled the audit's ไพศาล reading leaves the downhill out of `expected` — exactly the uphill part.
    const up = Object.fromEntries(Object.entries(r.expected || {}).filter(([, v]) => v > 0));
    const down = r.down || 0;
    const fillWithDown = { ...up };
    if (down) fillWithDown[PAISAN] = (fillWithDown[PAISAN] || 0) + down;
    const downOnUp = !!down && ctx.downOnUphill?.has(r.destination);
    for (const f of r.flags) if (!f.startsWith('ขาล่องไพศาล') && !f.startsWith('อัตราแถวนี้มีข้อสังเกต')) notes.push(f);
    return { ok: true, cls: r.cls, rateCls: r.rateCls || r.cls, model: r.model, origin: r.origin, destination: r.destination, up, down, downOnUp,
        // Each matched rule with its limit for this truck class (the pickup sheet of the rate set in force wins).
        fillUp: up, fillWithDown, fill: downOnUp ? fillWithDown : up,
        // r.cls = the class the audit used (a solo head that drops its trailer is judged as its head+trailer pair).
        extras: matchOriginExtras(q.origin, ctx.originExtras).map(x => { const lim = pickupLimitFor(x, r.cls, ctx, q.origin); return { ...x, maxLiters: lim.limit, text: pickupLimitText(x, r.cls, lim) }; }),
        notes, rateFlags: r.standard?.flags || [], sheet: r.standard?.sheet || '', row: r.standard?.row || '' };
}
