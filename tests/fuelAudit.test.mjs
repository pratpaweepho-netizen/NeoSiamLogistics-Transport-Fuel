// Run: node tests/fuelAudit.test.mjs   (no network, no Excel file needed)
import { parseRateSheet, buildAuditContext, auditTrip, canonDestination, applyCarry, flagDoubleDownhill, ratesMissingFrom, rateVersionFor, makeRateContexts, planRateSave, buildRateSaveValue } from '../src/fuelAudit.js';

let fail = 0;
const eq = (name, a, b) => {
    const ok = JSON.stringify(a) === JSON.stringify(b);
    if (!ok) fail++;
    console.log(ok ? 'PASS' : 'FAIL', name, ok ? '' : `${JSON.stringify(a)} != ${JSON.stringify(b)}`);
};

// A small rate sheet in the same shape as "อัตราเติมน้ำมันประจำ ปั๊ม ต่างๆ"
const HDR = ['ต้นทาง', 'ปลายทาง', 'ปั๊มจิตตมาศ', 'ปั๊มศรีนครคลองขลุง', 'ปั๊มสยามนิสสัน สิงห์บุรี', 'รวมยอดขาขึ้น/ลิตร', 'ปั๊มไพศาลน.ว', 'เบี้ยขับ'];
const sheet = [
    ['สถานที่', '', 'รายการเติมน้ำมัน (พ่วง) ขาขึ้น', '', '', '', 'ขาล่อง'],
    HDR,
    ['จาก กรุงเทพ', 'พิษณุโลก', 80, '***', '***', 80, '180 (victor190)', 'เบี้ยขับ 600'],
    ['จาก กรุงเทพ', 'เชียงใหม่', '80+175', 50, '***', 305, '180 (victor190)', 'เบี้ยขับ 2000'],
    ['จาก กรุงเทพ', 'เชียงใหม่', '80+185', 50, '***', 315, '180 (victor190)', 'เบี้ยขับ 2000 (รถsino)'],
    ['จาก กรุงเทพ', 'แพร่', '80+120', '***', '***', 200, '179 (victor190)', 'เบี้ยขับ 1300'],
    ['จาก นครสวรรค์', 'กำแพงเพชร', '***', '***', 80, 80, '180 (victor190)', 'เบี้ยขับ 600'],
    [],
    ['สถานที่', '', 'รายการเติมน้ำมัน(หกล้อใหม่ isuzu) ขาขึ้น (ยกเลิก)'],
    HDR,
    ['จาก กรุงเทพ', 'ลำพูน', '50+50', 50, '***', 150, 100, 'เบี้ยขับ 1200'],
];
const { standards } = parseRateSheet({ 'เหนือ': sheet });
const std = (d, v = 'standard') => standards.find(s => s.destination === d && s.variant === v);
eq('parsed rows (cancelled section skipped)', standards.length, 5);
eq('plus-sum cell', std('เชียงใหม่').up, { jittamas_bangpain: 255, srinakorn_klongklung: 50 });
eq('sino variant', std('เชียงใหม่', 'sino').up, { jittamas_bangpain: 265, srinakorn_klongklung: 50 });
eq('downhill + victor', [std('พิษณุโลก').down, std('พิษณุโลก').downVictor], [180, 190]);
eq('excel row number', std('พิษณุโลก').row, 3);
eq('odd downhill flagged', std('แพร่').flags.some(f => f.includes('179')), true);
eq('NSW origin at Singburi pump flagged', std('กำแพงเพชร').flags.some(f => f.includes('นิสสัน')), true);
eq('canon destination typo', canonDestination('นครสรรค์'), 'นครสวรรค์');
eq('canon destination district', canonDestination('บึงสามพัน เพชรบูรณ์'), 'บึงสามพัน');

const vehicles = [
    { registrationNumber: '70-1111', vehicleType: '18W', driveType: 'รถบริษัท' },
    { registrationNumber: '70-2222', vehicleType: '18W', driveType: 'รถบริษัท', model: 'victor' },
    { registrationNumber: '70-3333', vehicleType: '18W', driveType: 'รถบริษัท', model: 'sino' },
    { registrationNumber: '75-9999', vehicleType: 'รถร่วม', driveType: 'รถร่วม' },
];
const ctx = buildAuditContext(standards, vehicles);
const trip = (o) => ({ direction: 'ขาขึ้น', origin: 'HiQ', plate: '70-1111-6436', destination: 'พิษณุโลก', gasStationsLiters: {}, ...o });
const run = (o, tol = 0) => auditTrip(trip(o), ctx, tol);
eq('ok incl. downhill', run({ gasStationsLiters: { jittamas_bangpain: 80, daopaisan_nakhonsawan: 180 } }).status, 'ok');
eq('ok without downhill on this trip', run({ gasStationsLiters: { jittamas_bangpain: 80 } }).status, 'ok');
eq('over', [run({ gasStationsLiters: { jittamas_bangpain: 100 } }).status, run({ gasStationsLiters: { jittamas_bangpain: 100 } }).diff], ['over', 20]);
eq('under', run({ gasStationsLiters: { jittamas_bangpain: 60 } }).status, 'under');
eq('wrong pump', run({ gasStationsLiters: { srinakorn_klongklung: 80 } }).status, 'wrong-pump');
eq('tolerance', run({ gasStationsLiters: { jittamas_bangpain: 100 } }, 20).status, 'ok');
eq('victor downhill 190', run({ plate: '70-2222', gasStationsLiters: { jittamas_bangpain: 80, daopaisan_nakhonsawan: 190 } }).status, 'ok');
eq('sino rate used', run({ plate: '70-3333', destination: 'เชียงใหม่', gasStationsLiters: { jittamas_bangpain: 265, srinakorn_klongklung: 50 } }).status, 'ok');
eq('partner truck skipped', run({ plate: '75-9999', gasStationsLiters: { jittamas_bangpain: 80 } }), null);
eq('downhill trip with liters is audited as a downhill leg', run({ direction: 'ขาล่อง', gasStationsLiters: { jittamas_bangpain: 80 } }).leg, 'down');
eq('no fuel skipped', run({}), null);
eq('unknown plate → no-rate', run({ plate: '99-0000', gasStationsLiters: { jittamas_bangpain: 80 } }).status, 'no-rate');
eq('destination outside sheet → no-rate', run({ destination: 'สาย 3', gasStationsLiters: { jittamas_bangpain: 80 } }).status, 'no-rate');
eq('NSW branch origin', run({ origin: 'ย่อย นว', destination: 'กำแพงเพชร', gasStationsLiters: { nissan_singburi: 80 } }).origin, 'นครสวรรค์');
eq('other branch origin → no-rate', run({ origin: 'สาขา ชม', gasStationsLiters: { jittamas_bangpain: 80 } }).status, 'no-rate');

// --- downhill (ขาล่อง ไพศาล written on the uphill trip) ---
eq('downhill recorded ok', run({ gasStationsLiters: { jittamas_bangpain: 80, daopaisan_nakhonsawan: 180 } }).downStatus, 'ok');
eq('downhill not recorded', run({ gasStationsLiters: { jittamas_bangpain: 80 } }).downStatus, 'missing');
const dOver = run({ gasStationsLiters: { jittamas_bangpain: 80, daopaisan_nakhonsawan: 200 } });
eq('downhill over', [dOver.downStatus, dOver.downActual, dOver.down], ['over', 200, 180]);

// --- trailer left at Kamphaeng Phet (sheet "ถอดหางกำแพงเพชร") ---
const dropSheet = [
    [], ['', '', '', '', 'แบบปัจจุบัน (เริ่ม 7 เม.ย. 69)'],
    ['', 'ต้นทาง', 'ปลายทาง', 'จำนวนน้ำมันที่เติม(ลิตร)', 'ประเภทรถ', 'ปลายทาง', 'จำนวน น้ำมัน (ลิตร)', 'เบี้ยขับ'],
    ['', 'กำแพงเพชร', 'แม่สอด', 120, 'แม่', 'แม่สอด', 130, 500],
    ['', '', '', '', 'ลูก', 'กำแพงเพชร', 80, 300],
    ['', '', '', '', '', '', 210, 800],
];
const dropStd = parseRateSheet({ 'เหนือ': sheet, 'ถอดหางกำแพงเพชร': dropSheet }).standards.filter(s => s.cls === 'KPP_DROP');
eq('trailer-drop rows parsed', dropStd.map(s => [s.destination, s.upTotal, s.allowance, s.row]), [['แม่สอด', 210, 800, 4]]);
eq('old table difference flagged', dropStd[0].flags.some(f => f.includes('120') && f.includes('130')), true);
const ctxDrop = buildAuditContext([...standards, ...dropStd], vehicles);
const drop = auditTrip(trip({ destination: 'แม่สอด', jobDetail: 'แม่ตรงร้าน วาไรตี้/ ตัดลูก กพ  ลนต.', gasStationsLiters: { jittamas_bangpain: 150, daopaisan_nakhonsawan: 80 } }), ctxDrop);
eq('trailer-drop trip → manual check with total', [drop.status, drop.expectedTotal, drop.diff], ['manual', 210, 20]);
eq('drop at Nakhon Sawan is not a KPP drop', auditTrip(trip({ jobDetail: 'แม่ กพ /ตัดลูก นว', gasStationsLiters: { jittamas_bangpain: 80 } }), ctxDrop).status !== 'manual', true);
// User rule 17 Nov 2026: trailer dropped at นว → head (10-wheeler) rate uphill, towing rate downhill.
const nswStd = [
    { cls: '10W', origin: 'กรุงเทพ', destination: 'กำแพงเพชร', variant: 'standard', up: { jittamas_bangpain: 50 }, down: 120, downVictor: 120, flags: [] },
    { cls: '18W', origin: 'กรุงเทพ', destination: 'กำแพงเพชร', variant: 'standard', up: { jittamas_bangpain: 80 }, down: 180, downVictor: 190, flags: [] },
];
const ctxNsw = buildAuditContext(nswStd, [{ registrationNumber: '70-8901-8158', vehicleType: '18W', driveType: 'รถบริษัท' }]);
const nsw = (L, job = 'แม่ กพ /ตัดลูก นว ตัดลูกนว.') => auditTrip({ direction: 'ขาขึ้น', origin: 'สหพัฒน์', plate: '70-8901-8158', destination: 'กำแพงเพชร', jobDetail: job, gasStationsLiters: L }, ctxNsw);
eq('NSW drop: 10W uphill + towing downhill = ok', [nsw({ jittamas_bangpain: 50, daopaisan_nakhonsawan: 180 }).status, nsw({ jittamas_bangpain: 50, daopaisan_nakhonsawan: 180 }).expectedTotal], ['ok', 230]);
// User rule 17 Nov 2026: "ถ้าเป็นรถพ่วง ไปสาขากพ. จ่าย 80 ลิตร" — trailer left at กพ. and the trip ends at กพ.
// = an ordinary พ่วง trip to กำแพงเพชร (real trips: จิตตมาศ 80 + ไพศาล 180 downhill), not a manual check.
const kpp = (L, o = {}) => auditTrip({ direction: 'ขาขึ้น', origin: 'สหพัฒน์', plate: '70-8901-8158', destination: 'กำแพงเพชร', jobDetail: 'แม่ตรงร้าน วาไรตี้ กพ/ ตัดลูก กพ', gasStationsLiters: L, ...o }, ctxNsw);
eq('KPP drop ending at กพ. → พ่วง rate 80 + downhill 180 = ok', [kpp({ jittamas_bangpain: 80, daopaisan_nakhonsawan: 180 }).status, kpp({ jittamas_bangpain: 80, daopaisan_nakhonsawan: 180 }).expectedTotal], ['ok', 260]);
eq('KPP drop ending at กพ. with an extra เต็กย้ง 53 → over +53', [kpp({ jittamas_bangpain: 80, daopaisan_nakhonsawan: 180, tekyong_chonburi: 53 }).status, kpp({ jittamas_bangpain: 80, daopaisan_nakhonsawan: 180, tekyong_chonburi: 53 }).diff], ['over', 53]);
eq('template trailerDrop กำแพงเพชร ending at กพ. → normal rate too', kpp({ jittamas_bangpain: 80, daopaisan_nakhonsawan: 180 }, { jobDetail: '', trailerDrop: 'กำแพงเพชร' }).status, 'ok');
eq('NSW drop typo "ตักลูกนว." recognised', nsw({ jittamas_bangpain: 50, daopaisan_nakhonsawan: 180 }, 'ตักลูกนว.').status, 'ok');
// review fixes for the NSW rule
const ctxNsw2 = buildAuditContext([...nswStd,
    { cls: '18W', origin: 'กรุงเทพ', destination: 'นครสวรรค์', variant: 'standard', up: {}, down: 180, downVictor: 190, flags: [] },
    { cls: '18W', origin: 'กรุงเทพ', destination: 'พิษณุโลก', variant: 'standard', up: { jittamas_bangpain: 80 }, down: 180, downVictor: 190, flags: [] }],
    [{ registrationNumber: '70-8901', vehicleType: '10W', driveType: 'รถบริษัท' }, { registrationNumber: '70-8901-8158', vehicleType: '18W', driveType: 'รถบริษัท', model: 'victor' }]);
const n2 = (o) => auditTrip({ direction: 'ขาขึ้น', origin: 'HiQ', plate: '70-8901-8158', jobDetail: 'ตัดลูก นว', gasStationsLiters: {}, ...o }, ctxNsw2);
eq('NSW drop, no 10W rate for the route → towing rate with a note', [n2({ destination: 'พิษณุโลก', gasStationsLiters: { jittamas_bangpain: 80 } }).status, n2({ destination: 'พิษณุโลก', gasStationsLiters: { jittamas_bangpain: 80 } }).flags.some(f => f.includes('ใช้อัตรา'))], ['ok', true]);
eq('destination นครสวรรค์ itself → no drop rule', n2({ destination: 'นครสวรรค์', gasStationsLiters: { daopaisan_nakhonsawan: 190 } }).status, 'ok');
eq('head-only plate on NSW drop uses the pair (victor 190 downhill)', auditTrip({ direction: 'ขาขึ้น', origin: 'HiQ', plate: '70-8901', jobDetail: 'ตัดลูกนว.', destination: 'กำแพงเพชร', gasStationsLiters: { jittamas_bangpain: 50, daopaisan_nakhonsawan: 190 } }, ctxNsw2).status, 'ok');
eq('"ลูกนวล" is not a drop', auditTrip({ direction: 'ขาขึ้น', origin: 'HiQ', plate: '70-8901-8158', jobDetail: 'ส่งร้านลูกนวล', destination: 'กำแพงเพชร', gasStationsLiters: { jittamas_bangpain: 80, daopaisan_nakhonsawan: 190 } }, ctxNsw2).rateCls, undefined);
eq('fallback to towing rate shows the class used', n2({ destination: 'พิษณุโลก', gasStationsLiters: { jittamas_bangpain: 80 } }).rateCls, '18W');
// Codex P2: route has a 10W row but no 18W row → downhill must not borrow the 18W class-wide default.
const ctxNsw3 = buildAuditContext([...nswStd,
    { cls: '10W', origin: 'กรุงเทพ', destination: 'ตาก', variant: 'standard', up: { jittamas_bangpain: 60 }, down: 120, downVictor: 120, flags: [] }],
    [{ registrationNumber: '70-8901-8158', vehicleType: '18W', driveType: 'รถบริษัท' }]);
const n3 = auditTrip({ direction: 'ขาขึ้น', origin: 'HiQ', plate: '70-8901-8158', jobDetail: 'ตัดลูกนว.', destination: 'ตาก', gasStationsLiters: { jittamas_bangpain: 60, daopaisan_nakhonsawan: 170 } }, ctxNsw3);
eq('NSW drop, no towing row for the route → downhill not checked, no class default', [n3.expectedTotal, n3.flags.some(f => f.includes('ไม่ได้ตรวจขาล่อง'))], [60, true]);
eq('typo นครสรรค์ is a drop', n2({ jobDetail: 'ตัดลูก นครสรรค์', destination: 'กำแพงเพชร', gasStationsLiters: { jittamas_bangpain: 50, daopaisan_nakhonsawan: 190 } }).status, 'ok');
eq('no drop: full trailer rate', auditTrip({ direction: 'ขาขึ้น', origin: 'สหพัฒน์', plate: '70-8901-8158', destination: 'กำแพงเพชร', gasStationsLiters: { jittamas_bangpain: 50, daopaisan_nakhonsawan: 180 } }, ctxNsw).status, 'under');

// --- liters carried to the driver's next trip (like TMS) ---
const seq = [
    run({ date: '2026-11-01', gasStationsLiters: { jittamas_bangpain: 100 } }),               // +20 over
    run({ date: '2026-11-02', destination: 'สาย 3', gasStationsLiters: { jittamas_bangpain: 50 } }), // no rate: balance unchanged
    run({ date: '2026-11-03', gasStationsLiters: { jittamas_bangpain: 70 } }),                // allot 80−20=60, filled 70 → carry out 20+70−80 = +10
    { ...run({ date: '2026-11-04', gasStationsLiters: { jittamas_bangpain: 50 } }), trip: { ...trip({ driver: 'B' }), date: '2026-11-04' } }, // other driver: 50−80 = −30
    run({ date: '2026-11-05', gasStationsLiters: { jittamas_bangpain: 60 } }),                // allot 80−10=70, filled 60 → 10+60−80 = −10
];
seq.forEach((r, i) => { if (i !== 3) r.trip.driver = 'A'; });
const bal = applyCarry(seq);
// TMS DriverPayService: carry_out = carry_in + filled − standard; allot = max(0, standard − carry_in)
eq('carry chain', seq.map(r => [r.carryIn, r.allot, r.carryOut]), [[0, 80, 20], [20, null, 20], [20, 60, 10], [0, 80, -30], [10, 70, -10]]);
eq('balances per driver', bal, { A: -10, B: -30 });

// --- review fixes ---
const dropTwice = [...dropSheet,
    ['', '', '', '', 'ประเภทรถ', 'ปลายทาง', 'จำนวน น้ำมัน (ลิตร)', 'เบี้ยขับ'],
    ['', '', '', '', 'แม่', 'แม่สอด', 150, 500],
    ['', '', '', '', 'ลูก', 'กำแพงเพชร', 80, 300]];
const dupDrop = parseRateSheet({ 'ถอดหางกำแพงเพชร': dropTwice }).standards;
eq('conflicting drop rows flagged as conflict', dupDrop.every(s => s.flags.some(f => f.startsWith('ขัดกับ'))), true);
eq('audit uses the first drop row', buildAuditContext(dupDrop, vehicles).drop['แม่สอด'].upTotal, 210);
const dropPaisan = auditTrip(trip({ destination: 'แม่สอด', jobDetail: 'ตัดลูก กพ', gasStationsLiters: { jittamas_bangpain: 130, daopaisan_nakhonsawan: 260 } }), ctxDrop);
eq('drop trip names a possible downhill fill', dropPaisan.reason.includes('ไพศาล 260'), true);
const unnamed = [run({ date: '2026-11-01', driver: '', gasStationsLiters: { jittamas_bangpain: 120 } }), run({ date: '2026-11-02', driver: '  ', gasStationsLiters: { jittamas_bangpain: 80 } })];
unnamed.forEach(r => { r.trip.driver = r.trip.driver ?? ''; });
const balU = applyCarry(unnamed);
eq('unnamed drivers are not pooled', [unnamed.map(r => [r.carryIn, r.carryOut]), balU], [[[null, null], [null, null]], {}]);

// --- downhill trips (คิวขาล่อง) once the team fills ปั๊มไพศาล ---
const down = (o) => auditTrip({ direction: 'ขาล่อง', origin: 'เกษตรไทย(ตาคลี)', destination: 'สุชาวดี(สมุทรสงคราม)', plate: '70-1111-6436', gasStationsLiters: {}, ...o }, ctx);
eq('downhill trip without liters skipped', down({}), null);
eq('downhill trip ok at class rate', [down({ gasStationsLiters: { daopaisan_nakhonsawan: 180 } }).status, down({ gasStationsLiters: { daopaisan_nakhonsawan: 180 } }).leg], ['ok', 'down']);
eq('downhill trip over', [down({ gasStationsLiters: { daopaisan_nakhonsawan: 200 } }).status, down({ gasStationsLiters: { daopaisan_nakhonsawan: 200 } }).diff], ['over', 20]);
eq('downhill victor 190', down({ plate: '70-2222', gasStationsLiters: { daopaisan_nakhonsawan: 190 } }).status, 'ok');
eq('downhill other pump → wrong pump', down({ gasStationsLiters: { nissan_singburi: 180 } }).status, 'wrong-pump');
eq('downhill partner skipped', down({ plate: '75-9999', gasStationsLiters: { daopaisan_nakhonsawan: 180 } }), null);
const pair = [
    { ...run({ gasStationsLiters: { jittamas_bangpain: 80, daopaisan_nakhonsawan: 180 } }) },
    down({ gasStationsLiters: { daopaisan_nakhonsawan: 180 } }),
];
pair[0].trip = { ...pair[0].trip, driver: 'C', date: '2026-11-10' };
pair[1].trip = { ...pair[1].trip, driver: 'C', date: '2026-11-12' };
flagDoubleDownhill(pair);
eq('same downhill fill on both records is flagged', pair.map(r => r.flags.some(f => f.startsWith('อาจบันทึกขาล่องซ้ำ'))), [true, true]);
eq('downhill trip moves the carry balance', applyCarry(pair).C, 0);

// --- 10-wheel head listed twice in the vehicle master: alone (10W) and with its trailer (18W) ---
const vehPair = [
    { registrationNumber: '70-8901', vehicleType: '10W', driveType: 'รถบริษัท' },
    { registrationNumber: '70-8901-8158', vehicleType: '18W', driveType: 'รถบริษัท' },
    { registrationNumber: '70-5555', vehicleType: '10W', driveType: 'รถบริษัท' },
];
const ctxPair = buildAuditContext(standards, vehPair);
const tp = (plate) => auditTrip(trip({ plate, destination: 'เชียงใหม่', gasStationsLiters: { jittamas_bangpain: 255, srinakorn_klongklung: 50 } }), ctxPair);
eq('head+trailer plate uses the 18W row', [tp('70-8901-8158').cls, tp('70-8901-8158').status], ['18W', 'ok']);
eq('head alone uses the 10W row, with a hint', [tp('70-8901').cls, tp('70-8901').flags.some(f => f.includes('70-8901-8158'))], ['10W', true]);
eq('other trailer number on a known head → that head\'s pair', tp('70-8901-9999').cls, '18W');
eq('10W head towing an unknown trailer → พ่วง rate', tp('70-5555-1234').cls, '18W');
// review fixes for downhill
const dd = buildAuditContext([{ cls: '18W', origin: 'กรุงเทพ', destination: 'ตาก', variant: 'standard', up: { jittamas_bangpain: 130 }, down: 180, downVictor: 190, flags: [] },
    { cls: '18W', origin: 'กรุงเทพ', destination: 'แพร่', variant: 'standard', up: { jittamas_bangpain: 200 }, down: 180, downVictor: 180, flags: [] },
    { cls: '18W', origin: 'กรุงเทพ', destination: 'ลำปาง', variant: 'standard', up: { jittamas_bangpain: 200 }, down: 180, downVictor: 180, flags: [] }], []).downDefault['18W'];
eq('victor downhill taken from rows that name it', dd, { down: 180, downVictor: 190 });
const seq2 = [
    run({ gasStationsLiters: { jittamas_bangpain: 80, daopaisan_nakhonsawan: 180 } }),
    down({ gasStationsLiters: { daopaisan_nakhonsawan: 180 } }),
    run({ gasStationsLiters: { jittamas_bangpain: 80 } }),
    down({ gasStationsLiters: { daopaisan_nakhonsawan: 180 } }),
];
['2026-11-01', '2026-11-02', '2026-11-03', '2026-11-04'].forEach((d, i) => { seq2[i].trip = { ...seq2[i].trip, driver: 'D', date: d }; seq2[i].flags = []; });
flagDoubleDownhill(seq2);
eq('only the matching pair is flagged', seq2.map(r => r.flags.length), [1, 1, 0, 0]);
const bahtOnlyDown = auditTrip({ direction: 'ขาล่อง', plate: '70-1111', gasStationsLiters: {}, gasStationsBaht: { daourai_sai3: 3000 } }, ctx);
eq('baht-only downhill trip is listed, not dropped', [bahtOnlyDown?.status, bahtOnlyDown?.bahtTotal], ['no-rate', 3000]);
eq('pump names in Thai', down({ gasStationsLiters: { nissan_singburi: 180 } }).flags.some(f => f.includes('nissan_singburi')), false);

// Codex round: a downhill trip with no fill in between breaks the pairing; malformed plates stay unmatched
const seq3 = [run({ gasStationsLiters: { jittamas_bangpain: 80, daopaisan_nakhonsawan: 180 } }), down({ gasStationsLiters: { daopaisan_nakhonsawan: 180 } })];
seq3[0].trip = { ...seq3[0].trip, driver: 'E', date: '2026-11-01', id: 'u1' }; seq3[0].flags = [];
seq3[1].trip = { ...seq3[1].trip, driver: 'E', date: '2026-11-04', id: 'd2' }; seq3[1].flags = [];
flagDoubleDownhill(seq3, [seq3[0].trip, { id: 'd1', direction: 'ขาล่อง', driver: 'E', date: '2026-11-02' }, seq3[1].trip]);
eq('downhill trip without fill in between → no duplicate flag', seq3.map(r => r.flags.length), [0, 0]);
eq('4-part plate does not inherit the trailer rate', tp('70-8901-8158-X').cls !== '18W' || tp('70-8901-8158-X').flags.some(f => f.startsWith('กระดานคิวเขียนแค่ทะเบียนหัว')), true);

// User decision 17 Nov 2026: pickups in ชลบุรี (สหพัฒน์ / น้ำพริกฉั่วฮะเส็ง) may fill เต็กย้ง up to 53 L (old fuel base).
const { DEFAULT_ORIGIN_EXTRAS, normalizeOriginExtras, matchOriginExtras } = await import('../src/fuelAudit.js');
const ctxOx = buildAuditContext(nswStd, [{ registrationNumber: '70-8901-8158', vehicleType: '18W', driveType: 'รถบริษัท' }], { originExtras: DEFAULT_ORIGIN_EXTRAS });
const ox = (origin, L) => auditTrip({ direction: 'ขาขึ้น', origin, plate: '70-8901-8158', destination: 'กำแพงเพชร', gasStationsLiters: L }, ctxOx);
eq('สหพัฒน์ + เต็กย้ง 53 → ok', [ox('สหพัฒน์', { jittamas_bangpain: 80, daopaisan_nakhonsawan: 180, tekyong_chonburi: 53 }).status, ox('สหพัฒน์', { jittamas_bangpain: 80, daopaisan_nakhonsawan: 180, tekyong_chonburi: 53 }).expectedTotal], ['ok', 313]);
eq('สหพัฒน์ without เต็กย้ง → ok (allowance, not required)', ox('สหพัฒน์', { jittamas_bangpain: 80, daopaisan_nakhonsawan: 180 }).status, 'ok');
eq('เต็กย้ง 553 → over +500', [ox('สหพัฒน์', { jittamas_bangpain: 80, daopaisan_nakhonsawan: 180, tekyong_chonburi: 553 }).status, ox('สหพัฒน์', { jittamas_bangpain: 80, daopaisan_nakhonsawan: 180, tekyong_chonburi: 553 }).diff], ['over', 500]);
eq('น้ำพริกฉั่วฮะเส็ง + 53 → ok', ox('น้ำพริกฉั่วฮะเส็ง', { jittamas_bangpain: 80, daopaisan_nakhonsawan: 180, tekyong_chonburi: 53 }).status, 'ok');
eq('คอลเกต alone + เต็กย้ง → over (not in the rule)', ox('คอลเกต', { jittamas_bangpain: 80, daopaisan_nakhonsawan: 180, tekyong_chonburi: 53 }).status, 'over');
eq('คอลเกต+สหพัฒน์ matches', ox('คอลเกต+สหพัฒน์', { jittamas_bangpain: 80, daopaisan_nakhonsawan: 180, tekyong_chonburi: 53 }).status, 'ok');
eq('"สหพัฒน์ ลพ" excluded', matchOriginExtras('สหพัฒน์  ลพ', normalizeOriginExtras(DEFAULT_ORIGIN_EXTRAS)).length, 0);
eq('Bangkok pickup with เต็กย้ง → still over', ox('HiQ', { jittamas_bangpain: 80, daopaisan_nakhonsawan: 180, tekyong_chonburi: 53 }).status, 'over');
eq('no rules passed → no extras (pure module default is empty)', auditTrip({ direction: 'ขาขึ้น', origin: 'สหพัฒน์', plate: '70-8901-8158', destination: 'กำแพงเพชร', gasStationsLiters: { jittamas_bangpain: 80, daopaisan_nakhonsawan: 180, tekyong_chonburi: 53 } }, ctxNsw).status, 'over');
// review: a rule on a pump that is already in the route rate allows only liters BEYOND the rate
const ctxNis = buildAuditContext([{ cls: '18W', origin: 'นครสวรรค์', destination: 'กำแพงเพชร', variant: 'standard', up: { nissan_singburi: 80 }, down: 180, downVictor: 190, flags: [] }],
    [{ registrationNumber: '70-8901-8158', vehicleType: '18W', driveType: 'รถบริษัท' }], { originExtras: [{ label: 'x', keywords: ['นว'], pump: 'nissan_singburi', maxLiters: 30 }] });
const nis = (L) => auditTrip({ direction: 'ขาขึ้น', origin: 'นว', plate: '70-8901-8158', destination: 'กำแพงเพชร', gasStationsLiters: L }, ctxNis);
eq('rule on a pump already in the rate: exact rate fill = ok (not under -30)', [nis({ nissan_singburi: 80, daopaisan_nakhonsawan: 180 }).status, nis({ nissan_singburi: 80, daopaisan_nakhonsawan: 180 }).expectedTotal], ['ok', 260]);
eq('… rate + 30 extra = ok, rate + 40 = over +10', [nis({ nissan_singburi: 110, daopaisan_nakhonsawan: 180 }).status, nis({ nissan_singburi: 120, daopaisan_nakhonsawan: 180 }).diff], ['ok', 10]);
// review: ไพศาล cannot be a rule pump (its liters are split uphill/downhill)
eq('ไพศาล rule is dropped', normalizeOriginExtras([{ keywords: ['ก'], pump: 'daopaisan_nakhonsawan', maxLiters: 50 }]).length, 0);
// review: spaces ignored in matching
eq('exclude matches without the space ("สหพัฒน์ลพ")', matchOriginExtras('สหพัฒน์ลพ', normalizeOriginExtras(DEFAULT_ORIGIN_EXTRAS)).length, 0);
eq('exclude typed with two spaces still works', matchOriginExtras('สหพัฒน์ ลพ', normalizeOriginExtras([{ keywords: ['สหพัฒน์'], exclude: ['สหพัฒน์  ลพ'], pump: 'tekyong_chonburi', maxLiters: 53 }])).length, 0);
// review: downhill trips never get the allowance
eq('downhill trip: no origin allowance', auditTrip({ direction: 'ขาล่อง', origin: 'สหพัฒน์', plate: '70-8901-8158', destination: 'กรุงเทพ', gasStationsLiters: { tekyong_chonburi: 53 } }, ctxOx).flags.some(f => f.includes('ได้เพิ่มไม่เกิน')), false);
// review: KPP drop beyond กพ. (manual) counts the allowance in its diff
const ctxDropOx = buildAuditContext([...standards, ...dropStd], vehicles, { originExtras: DEFAULT_ORIGIN_EXTRAS });
const kppOx = auditTrip(trip({ origin: 'สหพัฒน์', destination: 'แม่สอด', jobDetail: 'ตัดลูก กพ', gasStationsLiters: { jittamas_bangpain: 210, tekyong_chonburi: 53 } }), ctxDropOx);
const kppNo = auditTrip(trip({ origin: 'สหพัฒน์', destination: 'แม่สอด', jobDetail: 'ตัดลูก กพ', gasStationsLiters: { jittamas_bangpain: 210, tekyong_chonburi: 53 } }), ctxDrop);
eq('KPP drop beyond กพ.: เต็กย้ง allowance taken off the diff', [kppOx.status, kppOx.diff, kppNo.diff - kppOx.diff], ['manual', kppNo.diff - 53, 53]);
// User confirmed 17 Nov 2026: sheet rule "พ่วง ลากหางเปล่า ไปตัดไว้ที่ กำแพง น้ำมันจ่ายเป็นรถสิบล้อ+เพิ่ม 20 ลิตร".
const { EMPTY_KPP_CLASS, EMPTY_KPP_DROP } = await import('../src/fuelAudit.js');
const ruleSheet = [
    ['สถานที่', '', 'รายการเติมน้ำมัน (พ่วง) ขาขึ้น', '', '', '', 'ขาล่อง'],
    HDR,
    ['จาก กรุงเทพ', 'กำแพงเพชร', 80, '***', '***', 80, 180, 'เบี้ยขับ 900'],
    ['          พ่วง ลากหางเปล่า ไปตัดไว้ที่ กำแพง น้ำมันจ่ายเป็นรถสิบล้อ+เพิ่ม 20  ลิตร', '', '***', '***', '', '', '180 (victor190)'],
];
const pr = parseRateSheet({ เหนือบน: ruleSheet });
const er = pr.standards.find(s => s.cls === EMPTY_KPP_CLASS);
eq('parser reads the empty-trailer rule from the sheet (+20, row 4)', [er?.extraLiters, er?.row, pr.standards.filter(s => s.cls === '18W').length], [20, 4, 1]);
const ctxE = buildAuditContext([...nswStd, er], [{ registrationNumber: '70-8901-8158', vehicleType: '18W', driveType: 'รถบริษัท' }]);
const em = (L, o = {}) => auditTrip({ direction: 'ขาขึ้น', origin: 'HiQ', plate: '70-8901-8158', destination: 'กำแพงเพชร', jobDetail: 'ลากหางเปล่า ไปตัดไว้ที่ กพ', gasStationsLiters: L, ...o }, ctxE);
eq('empty trailer left at กพ.: 10W 50 + 20 + downhill 180 = ok', [em({ jittamas_bangpain: 70, daopaisan_nakhonsawan: 180 }).status, em({ jittamas_bangpain: 70, daopaisan_nakhonsawan: 180 }).rateCls], ['ok', '10W']);
eq('… without the extra 20 → ok too (allowance)', em({ jittamas_bangpain: 50, daopaisan_nakhonsawan: 180 }).status, 'ok');
eq('… 50 + 30 → over +10', [em({ jittamas_bangpain: 80, daopaisan_nakhonsawan: 180 }).status, em({ jittamas_bangpain: 80, daopaisan_nakhonsawan: 180 }).diff], ['over', 10]);
eq('… not the KPP-drop manual check', em({ jittamas_bangpain: 70, daopaisan_nakhonsawan: 180 }, { jobDetail: 'ลากหางเปล่า ตัดลูก กพ' }).status, 'ok');
eq('template option "กำแพงเพชร (หางเปล่า)" uses the same rule', em({ jittamas_bangpain: 70, daopaisan_nakhonsawan: 180 }, { jobDetail: '', trailerDrop: EMPTY_KPP_DROP }).status, 'ok');
eq('"ลากลูกเปล่าไปขึ้นน้ำตาล" (towed empty to LOAD) is not this rule', em({ jittamas_bangpain: 80, daopaisan_nakhonsawan: 180 }, { jobDetail: 'กำแพงเพชร//ลากลูกเปล่า**ไปขึ้นน้ำตาลต่อ' }).rateCls, undefined);
// review: rule not in the imported rate data yet → manual check (never silently the full towing rate)
const noRule = (o) => auditTrip({ direction: 'ขาขึ้น', origin: 'HiQ', plate: '70-8901-8158', destination: 'กำแพงเพชร', gasStationsLiters: { jittamas_bangpain: 80, daopaisan_nakhonsawan: 180 }, ...o }, ctxNsw);
eq('rule missing from the rate data → manual, says to import the rate file', [noRule({ jobDetail: 'ลากหางเปล่า ไปตัดไว้ที่ กพ' }).status, noRule({ trailerDrop: EMPTY_KPP_DROP }).status, /นำเข้าไฟล์อัตราใหม่/.test(noRule({ trailerDrop: EMPTY_KPP_DROP }).reason)], ['manual', 'manual', true]);
// review: rule is written for พ่วง only
const ctxE6 = buildAuditContext([...nswStd, er,
    { cls: '6W', origin: 'กรุงเทพ', destination: 'กำแพงเพชร', variant: 'standard', up: { jittamas_bangpain: 50 }, down: 100, downVictor: 100, flags: [] },
    { cls: '6W_BOX', origin: 'กรุงเทพ', destination: 'กำแพงเพชร', variant: 'standard', up: { jittamas_bangpain: 70 }, down: 150, downVictor: 150, flags: [] }],
    [{ registrationNumber: '70-1-2', vehicleType: '6W_BOX', driveType: 'รถบริษัท' }]);
eq('6W_BOX with the empty-trailer text → manual (rule is for พ่วง)', auditTrip({ direction: 'ขาขึ้น', origin: 'HiQ', plate: '70-1-2', destination: 'กำแพงเพชร', jobDetail: 'ลากหางเปล่า ไปตัดไว้ที่ กพ', gasStationsLiters: { jittamas_bangpain: 70 } }, ctxE6).status, 'manual');
// review: the +20 may be filled at ไพศาล (on the way to กพ.)
const emP = em({ jittamas_bangpain: 50, daopaisan_nakhonsawan: 200 });
eq('empty trailer: extra 20 at ไพศาล → ok, downhill reading stays 180', [emP.status, emP.downActual, emP.downStatus], ['ok', 180, 'ok']);
// review: loaded trailer dropped, came back empty → NOT the empty-trailer rule
const back = em({ jittamas_bangpain: 80, daopaisan_nakhonsawan: 180 }, { jobDetail: 'ตัดลูก กพ ส่งตาก ขากลับลากลูกเปล่ากลับ', destination: 'ตาก' });
eq('"ตัดลูก กพ … ขากลับลากลูกเปล่า" → KPP-drop table check, not the empty-trailer rule', [back.status, back.reason.startsWith('เที่ยวถอดหางที่กำแพงเพชร')], ['manual', true]);
// review: empty trailer beyond กพ. with no 10-wheel rate there → manual (not the full towing rate)
eq('empty trailer beyond กพ., no 10W rate for the destination → manual', em({ jittamas_bangpain: 80 }, { destination: 'นครสวรรค์' }).status, 'manual');
// review: parser — merged cell (rule text in column B), Thai digits, unreadable number warned
const pr2 = parseRateSheet({ s: [ruleSheet[0], ruleSheet[1], ruleSheet[2], ['', 'พ่วง ลากหางเปล่า ไปตัดไว้ที่ กำแพง น้ำมันจ่ายเป็นรถสิบล้อ+เพิ่ม ๒๕ ลิตร']] });
eq('rule in column B with Thai digits → +25', pr2.standards.find(s => s.cls === EMPTY_KPP_CLASS)?.extraLiters, 25);
const pr3 = parseRateSheet({ s: [ruleSheet[0], ruleSheet[1], ruleSheet[2], ['พ่วง ลากหางเปล่า ไปตัดไว้ที่ กำแพง น้ำมันจ่ายเป็นรถสิบล้อ']] });
eq('rule without a number → warning, no rule', [pr3.standards.some(s => s.cls === EMPTY_KPP_CLASS), pr3.warnings.some(w => w.includes('ลากหางเปล่า'))], [false, true]);
// review: two rule rows with different extras → reported as a conflict, not "same"
const pr4 = parseRateSheet({ a: ruleSheet, b: [ruleSheet[0], ruleSheet[1], ['พ่วง ลากหางเปล่า ไปตัดไว้ที่ กำแพง +30 ลิตร']] });
eq('two empty-trailer rules with different extras → conflict flag', pr4.standards.filter(s => s.cls === EMPTY_KPP_CLASS).some(s => s.flags.some(f => f.startsWith('ขัดกับแถว'))), true);
// Driver aliases (user-confirmed file, 17 Nov 2026)
const { parseDriverAliasSheet, normalizeDriverAliases, applyDriverAlias } = await import('../src/fuelAudit.js');
const AH = ['ชื่อในกระดานคิว', 'จำนวนเที่ยว', 'ชื่อเต็มที่เสนอ', 'หลักฐาน', 'ความมั่นใจ', 'ยืนยัน'];
const MASTER = ['สกล แปลกชัยภูมิ', 'สุชาติ เรืองศิริ', 'วรวุฒิ รุ่งน้อย', 'สมชาย ใจดี', 'สมชาย มีสุข', 'วิชัย', 'วิชัย ทองดี'];
const aliasRows = [AH,
    ['สกล', 253, 'สกล แปลกชัยภูมิ', '', 'สูง', 'ใช่'],
    ['สุชาตื', 2, '', '', 'ไม่พบ', 'สุชาติ เรืองศิริ'],   // user typed the right name
    ['XX', 10, '', '', 'ไม่พบ', ''],                        // not confirmed
    ['วรวุฒิ', 5, 'วรวุฒิ รุ่งน้อย', '', 'กลาง', '✓'],
    ['ใคร', 1, 'ไม่มีในระบบ', '', 'ต่ำ', 'ใช่'],              // full name not in the master
    ['ปิยะ', 1, 'สกล แปลกชัยภูมิ', '', 'ต่ำ', 'ไม่ใช่'],       // rejected
];
const ar = parseDriverAliasSheet(aliasRows, MASTER);
eq('alias file: confirmed / typed name / skipped (blank + rejected) / conflicts', [ar.aliases, ar.skipped, ar.conflicts.map(c => c.from)],
    [[{ from: 'สกล', to: 'สกล แปลกชัยภูมิ' }, { from: 'สุชาตื', to: 'สุชาติ เรืองศิริ' }, { from: 'วรวุฒิ', to: 'วรวุฒิ รุ่งน้อย' }], ['XX', 'ปิยะ'], ['ใคร']]);
eq('not an alias file → error', !!parseDriverAliasSheet([['a', 'b']], MASTER).error, true);
eq('drivers master not loaded → error, nothing saved', [!!parseDriverAliasSheet(aliasRows, []).error, parseDriverAliasSheet(aliasRows, []).aliases.length], [true, 0]);
const amb = parseDriverAliasSheet([AH, ['สมชาย', 3, 'สมชาย ใจดี', '', 'สูง', 'ใช่'], ['สมชาย', 2, 'สมชาย มีสุข', '', 'สูง', 'ใช่']], MASTER);
eq('one board name confirmed as two people → conflict, not saved', [amb.aliases.length, amb.conflicts.length], [0, 2]);
eq('board name that is another driver\'s full name → conflict', parseDriverAliasSheet([AH, ['วิชัย', 3, 'วิชัย ทองดี', '', 'สูง', 'ใช่']], MASTER).conflicts.length, 1);
const chain = parseDriverAliasSheet([AH, ['ก', 1, 'สกล แปลกชัยภูมิ', '', '', 'ใช่'], ['สกล แปลกชัยภูมิ', 1, 'สุชาติ เรืองศิริ', '', '', 'ใช่']], MASTER);
eq('chain (a target is also a board name) → conflict', chain.conflicts.some(c => c.reason.includes('อีกทอด')), true);
eq('header below a title row is found', parseDriverAliasSheet([['จับคู่ชื่อคนขับ 17/11'], ...aliasRows], MASTER).aliases.length, 3);
eq('aliases from settings (object form; false = none) → map', [normalizeDriverAliases({ 0: { from: ' สกล ', to: 'สกล แปลกชัยภูมิ' }, 1: { from: 'x', to: 'x' }, 2: { from: '', to: 'y' } }), normalizeDriverAliases(false)], [{ 'สกล': 'สกล แปลกชัยภูมิ' }, {}]);
// the real alias function + carry-over + double-downhill pairing
const amap = normalizeDriverAliases(ar.aliases);
const tA = applyDriverAlias({ id: 'a', driver: ' สกล ', plate: '70-1' }, amap);
eq('applyDriverAlias: full name, board name kept, untouched trip returned as is', [tA.driver, tA.driverBoard, applyDriverAlias({ driver: 'อื่น' }, amap).driver], ['สกล แปลกชัยภูมิ', ' สกล ', 'อื่น']);
const resA = [{ status: 'over', actualTotal: 90, expectedTotal: 80, trip: applyDriverAlias({ driver: 'สกล' }, amap) }, { status: 'ok', actualTotal: 80, expectedTotal: 80, trip: { driver: 'สกล แปลกชัยภูมิ' } }];
// Entry-form suggestion from the official sheet (user correction 17 Nov 2026: card used the old route table).
const { suggestFill } = await import('../src/fuelAudit.js');
const ctxS = buildAuditContext([...nswStd, { cls: '18W', origin: 'กรุงเทพ', destination: 'พิษณุโลก', variant: 'standard', up: { jittamas_bangpain: 80 }, down: 180, downVictor: 190, flags: [] }],
    [{ registrationNumber: '70-8901-8158', vehicleType: '18W', driveType: 'รถบริษัท', model: 'victor' }, { registrationNumber: '70-1', vehicleType: '18W', driveType: 'รถร่วม' }], { originExtras: DEFAULT_ORIGIN_EXTRAS });
const sg = suggestFill({ vehicleType: '18W', origin: 'โกดังสาย 3', destination: 'พิษณุโลก', direction: 'ขาขึ้น' }, ctxS);
eq('18W โกดังสาย 3 → พิษณุโลก: จิตตมาศ 80 + ไพศาล ขาล่อง 180 (not จิตตมาศ 180)', [sg.ok, sg.up, sg.down, sg.fill], [true, { jittamas_bangpain: 80 }, 180, { jittamas_bangpain: 80, daopaisan_nakhonsawan: 180 }]);
const ctxCM = buildAuditContext([{ cls: '18W', origin: 'กรุงเทพ', destination: 'เชียงใหม่', variant: 'standard', up: { jittamas_bangpain: 255, srinakorn_klongklung: 50 }, down: 180, downVictor: 190, flags: [] }], []);
const sgCM = suggestFill({ vehicleType: '18W', origin: 'HiQ', destination: 'เชียงใหม่', direction: 'ขาขึ้น' }, ctxCM);
eq('เชียงใหม่ (downhill recorded on the downhill trip in practice) → default fill = uphill only', [sgCM.downOnUp, sgCM.fill, sgCM.fillWithDown.daopaisan_nakhonsawan], [false, { jittamas_bangpain: 255, srinakorn_klongklung: 50 }, 180]);
eq('พิษณุโลก → default includes the downhill ไพศาล', sg.downOnUp, true);
eq('victor plate → downhill 190', suggestFill({ vehicleType: '18W', plate: '70-8901-8158', origin: 'HiQ', destination: 'พิษณุโลก', direction: 'ขาขึ้น' }, ctxS).down, 190);
eq('สหพัฒน์ pickup shows the เต็กย้ง allowance', suggestFill({ vehicleType: '18W', origin: 'สหพัฒน์', destination: 'กำแพงเพชร', direction: 'ขาขึ้น' }, ctxS).extras.length, 1);
eq('destination not in the sheet → reason, no fill', [suggestFill({ vehicleType: '18W', origin: 'HiQ', destination: 'ภูเก็ต', direction: 'ขาขึ้น' }, ctxS).ok, /ไม่อยู่ในตารางอัตรา/.test(suggestFill({ vehicleType: '18W', origin: 'HiQ', destination: 'ภูเก็ต', direction: 'ขาขึ้น' }, ctxS).reason)], [false, true]);
eq('partner truck → no suggestion', suggestFill({ plate: '70-1', origin: 'HiQ', destination: 'พิษณุโลก', direction: 'ขาขึ้น' }, ctxS).ok, false);
eq('downhill trip → nothing pre-filled by default (avoid booking the ไพศาล twice), class downhill offered', [suggestFill({ vehicleType: '18W', direction: 'ขาล่อง' }, ctxS).fill, suggestFill({ vehicleType: '18W', direction: 'ขาล่อง' }, ctxS).fillWithDown], [{}, { daopaisan_nakhonsawan: 180 }]);
// review: the suggestion follows the audit's own rules (it is computed BY auditTrip)
const ctxS2 = buildAuditContext([...nswStd, { cls: '18W', origin: 'กรุงเทพ', destination: 'พิษณุโลก', variant: 'standard', up: { jittamas_bangpain: 80 }, down: 180, downVictor: 190, flags: [] },
    { cls: '10W', origin: 'กรุงเทพ', destination: 'พิษณุโลก', variant: 'standard', up: { jittamas_bangpain: 50 }, down: 120, downVictor: 120, flags: [] }],
    [{ registrationNumber: '70-8901', vehicleType: '10W', driveType: 'รถบริษัท' }, { registrationNumber: '70-8901-8158', vehicleType: '18W', driveType: 'รถบริษัท' }]);
const nswS = suggestFill({ vehicleType: '18W', plate: '70-8901-8158', origin: 'HiQ', destination: 'พิษณุโลก', direction: 'ขาขึ้น', jobDetail: 'ตัดลูกนว.' }, ctxS2);
eq('ตัดลูก นว. in the job → 10W uphill (50) + towing downhill (180), like the audit', [nswS.up, nswS.down, nswS.rateCls], [{ jittamas_bangpain: 50 }, 180, '10W']);
const filledAsSuggested = auditTrip({ direction: 'ขาขึ้น', origin: 'HiQ', plate: '70-8901-8158', destination: 'พิษณุโลก', jobDetail: 'ตัดลูกนว.', gasStationsLiters: nswS.fillWithDown }, ctxS2);
eq('a trip filled exactly as suggested audits as ok', filledAsSuggested.status, 'ok');
eq('head plate + typed 18W → the pair (towing) rate', suggestFill({ vehicleType: '18W', plate: '70-8901', origin: 'HiQ', destination: 'พิษณุโลก', direction: 'ขาขึ้น' }, ctxS2).up, { jittamas_bangpain: 80 });
const unk = suggestFill({ vehicleType: '18W', plate: '99-9999', origin: 'HiQ', destination: 'พิษณุโลก', direction: 'ขาขึ้น' }, ctxS2);
eq('unknown plate → typed class suggestion + note that the audit cannot check it', [unk.ok, unk.notes.some(n => n.includes('ไม่อยู่ในหน้าทะเบียนรถ'))], [true, true]);
const ctxDou = buildAuditContext(ctxS2 === null ? [] : [{ cls: '18W', origin: 'กรุงเทพ', destination: 'พิษณุโลก', variant: 'standard', up: { jittamas_bangpain: 80 }, down: 180, downVictor: 190, flags: [] }], [], { downOnUphill: false });
eq('downOnUphill set to none in settings → พิษณุโลก no longer includes the downhill', suggestFill({ vehicleType: '18W', origin: 'HiQ', destination: 'พิษณุโลก', direction: 'ขาขึ้น' }, ctxDou).downOnUp, false);
const { normalizeDestinationList } = await import('../src/fuelAudit.js');
eq('destination list from text / object / false', [normalizeDestinationList('พิษณุโลก, กำแพงเพชร, ,'), normalizeDestinationList({ 0: 'ตาก' }), normalizeDestinationList(false)], [['พิษณุโลก', 'กำแพงเพชร'], ['ตาก'], []]);
eq('driver named like an Object property is not aliased', [applyDriverAlias({ driver: 'constructor' }, amap).driver, applyDriverAlias({ driver: 'toString' }, {}).driver], ['constructor', 'toString']);
eq('carry-over: board name and full name become one balance', applyCarry(resA), { 'สกล แปลกชัยภูมิ': 10 });
eq('rules from settings (object form, text keywords) are normalised; bad rules dropped',
    normalizeOriginExtras(Object.values({ 0: { label: 'x', keywords: 'ก, ข', pump: 'nissan_singburi', maxLiters: '20' }, 1: { keywords: [], pump: 'x', maxLiters: 5 }, 2: { keywords: ['ค'], pump: '', maxLiters: 5 } })),
    [{ label: 'x', keywords: ['ก', 'ข'], exclude: [], pump: 'nissan_singburi', maxLiters: 20 }]);

// Sheet layout of the team's update (17 Nov 2026): origin written without "จาก", new places พิจิตร / สุโขทัย,
// เพชรบูรณ์ split by "(ตีเข้า กทม)" / "(ตีเข้า นครสวรรค์)", and a stray origin cell with no destination.
const sheetNew = [
    ['สถานที่', '', 'รายการเติมน้ำมัน (สิบล้อ) ขาขึ้น', '', '', '', 'ขาล่อง'],
    ['ต้นทาง', 'ปลายทาง', 'ปั๊มจิตตมาศ', 'ปั๊มศรีนครคลองขลุง', 'ปั๊มสยามนิสสัน สิงห์บุรี', 'รวมยอดขาขึ้น/ลิตร', 'ปั๊มไพศาลน.ว', 'เบี้ยขับ', 'ระยะทาง'],
    ['กรุงเทพ', 'นครสวรรค์', '***', '***', '***', '***', 120, ' - ', ' -500-'],
    ['กรุงเทพ', 'พิจิตร', 50, '***', '***', 50, 120, ' เบี้ยขับ 400'],
    ['กรุงเทพ', 'สุโขทัย', 100, '***', '***', 100, 120, ' เบี้ยขับ 500'],
    ['กรุงเทพ', 'อ.บึงสามพัน จ.เพชรบูรณ์  (ตีเข้า กทม)', 20, '***', '***', 20, 120, ' เบี้ยขับ 500'],
    ['กรุงเทพ', 'อ.บึงสามพัน จ.เพชรบูรณ์  (ตีเข้า นครสวรรค์)', 50, '***', '***', 50, 120, ' เบี้ยขับ 500'],
    ['จาก นครสวรรค์', '', '***', '***', '***', '***', 120],
];
const pn = parseRateSheet({ 'เหนือล่าง(ใหม่)': sheetNew });
eq('new layout: origin without "จาก" is read', pn.standards.map(s => `${s.origin}>${s.destination}:${s.variant}`),
    ['กรุงเทพ>นครสวรรค์:standard', 'กรุงเทพ>พิจิตร:standard', 'กรุงเทพ>สุโขทัย:standard', 'กรุงเทพ>บึงสามพัน:via_bkk', 'กรุงเทพ>บึงสามพัน:via_nsw']);
eq('new layout: "ตีเข้า" pair is not a conflict', pn.standards.some(s => s.flags.some(f => f.startsWith('ขัดกับ'))), false);
eq('new layout: origin with no destination → warning, not a rate', pn.warnings.some(w => w.includes('แถว 8') && w.includes('ไม่มีปลายทาง')), true);
eq('canon พิจิตร / สุโขทัย; multi-drop label keeps its old place', [canonDestination('พิจิตร'), canonDestination('สุโขทัย'), canonDestination('พิจิตร+นครสวรรค์')], ['พิจิตร', 'สุโขทัย', 'นครสวรรค์']);
const ctxNew = buildAuditContext(pn.standards, [{ registrationNumber: '70-4444', vehicleType: '10W', driveType: 'รถบริษัท' }]);
const viaTrip = auditTrip({ direction: 'ขาขึ้น', origin: 'HiQ', plate: '70-4444', destination: 'บึงสามพัน เพชรบูรณ์', gasStationsLiters: { jittamas_bangpain: 50, daopaisan_nakhonsawan: 120 } }, ctxNew, 0);
eq('"ตีเข้า" route: manual check naming both rates, never one picked', [viaTrip.status, /ตีเข้า กทม 20/.test(viaTrip.reason), /ตีเข้า นครสวรรค์ 50/.test(viaTrip.reason)], ['manual', true, true]);
const pjTrip = auditTrip({ direction: 'ขาขึ้น', origin: 'HiQ', plate: '70-4444', destination: 'พิจิตร', gasStationsLiters: { jittamas_bangpain: 50, daopaisan_nakhonsawan: 120 } }, ctxNew, 0);
eq('new place พิจิตร is audited', [pjTrip.status, pjTrip.expectedTotal], ['ok', 170]);

// review round (17 Nov 2026)
const HDR2 = sheetNew[1];
const pr5 = parseRateSheet({ s: [sheetNew[0], HDR2,
    ['นครสวรรค์', 'พิจิตร (ตีเข้า นครสวรรค์)', '***', '***', 50, 50, 120, 'เบี้ยขับ 400'],   // r3: place ≠ the "ตีเข้า" town
    ['', 'พิจิตร (ตีเข้า กทม)', '***', '***', 20, 20, 120, 'เบี้ยขับ 400'],                // r4: merged origin cell
    ['นครสรรค์', 'สุโขทัย', '***', '***', 50, 50, 120, 'เบี้ยขับ 500'],                    // r5: origin typo
    ['กรุงเทพ', 'เมืองเพชรบูรณ์ (ตีเข้า นครสรรค์)', 90, '***', '***', 90, 120, 'เบี้ยขับ 500'], // r6: target typo
    ['กรุงเทพ', 'เมืองเพชรบูรณ์ (ตีเข้า กทม)', 60, '***', '***', 60, 120, 'เบี้ยขับ 500'],
    ['กรุงเทพ', 'เมืองเพชรบูรณ์ (ตีเข้า กทม)', 70, '***', '***', 70, 120, 'เบี้ยขับ 500 (รถsino)'], // r8: sino via
    ['กรุงเทพ', 'ตาก (ตีเข้า ลำปาง)', 100, '***', '***', 100, 120, 'เบี้ยขับ 500'],           // r9: unreadable target
    ['หมายเหตุ', 'ตาก', 10, '***', '***', 10, 120],                                          // r10: unreadable origin
    ['', '', '', '', '', '', '', '', 'สิ้นเปลือง 70'],                                         // r11: note row
] });
const s5 = (row) => pr5.standards.find(s => s.row === row);
eq('"(ตีเข้า นครสวรรค์)" is stripped before reading the place', [s5(3).destination, s5(3).variant], ['พิจิตร', 'via_nsw']);
eq('blank origin cell under an origin = merged cell (same origin)', [s5(4)?.origin, s5(4)?.variant], ['นครสวรรค์', 'via_bkk']);
eq('origin typo "นครสรรค์" is read', s5(5)?.origin, 'นครสวรรค์');
eq('"ตีเข้า นครสรรค์" (typo) is via_nsw, never the plain rate', s5(6).variant, 'via_nsw');
eq('sino via row keeps its own key (no false conflict)', [s5(8).variant, pr5.standards.some(s => s.flags.some(f => f.startsWith('ขัดกับ')))], ['via_bkk_sino', false]);
eq('unreadable "ตีเข้า" target → via_other + flag', [s5(9).variant, s5(9).flags.some(f => f.includes('ตีเข้า'))], ['via_other', true]);
eq('row with a place and figures but no readable origin → warning, not silently dropped', [!!s5(10), pr5.warnings.some(w => w.includes('แถว 10') && w.includes('ต้นทาง'))], [false, true]);
eq('note row skipped quietly', pr5.warnings.some(w => w.includes('แถว 11')), false);
const ctx5 = buildAuditContext(pr5.standards, [{ registrationNumber: '70-5151', vehicleType: '10W', driveType: 'รถบริษัท', model: 'sino' }]);
const sinoVia = auditTrip({ direction: 'ขาขึ้น', origin: 'HiQ', plate: '70-5151', destination: 'เพชรบูรณ์', gasStationsLiters: { jittamas_bangpain: 70 } }, ctx5, 0);
eq('sino truck on a "ตีเข้า" route sees the sino figure', [sinoVia.status, /ตีเข้า กทม 70/.test(sinoVia.reason)], ['manual', true]);
// NSW drop: the head (10W) has no rate, the towing class (18W) has only "ตีเข้า" rows → manual with both, not "no rate"
const ctxVia18 = buildAuditContext([
    { cls: '18W', origin: 'กรุงเทพ', destination: 'บึงสามพัน', destinationLabel: 'บึงสามพัน (ตีเข้า กทม)', variant: 'via_bkk', up: { jittamas_bangpain: 20 }, upTotal: 20, down: 180, downVictor: 190, flags: [] },
    { cls: '18W', origin: 'กรุงเทพ', destination: 'บึงสามพัน', destinationLabel: 'บึงสามพัน (ตีเข้า นครสวรรค์)', variant: 'via_nsw', up: { jittamas_bangpain: 50 }, upTotal: 50, down: 180, downVictor: 190, flags: [] },
], [{ registrationNumber: '70-8901-8158', vehicleType: '18W', driveType: 'รถบริษัท' }]);
const viaDrop = auditTrip({ direction: 'ขาขึ้น', origin: 'HiQ', plate: '70-8901-8158', destination: 'บึงสามพัน', trailerDrop: 'นครสวรรค์', gasStationsLiters: { jittamas_bangpain: 50 } }, ctxVia18, 0);
eq('towing class with only "ตีเข้า" rows → manual, not no-rate', viaDrop.status, 'manual');
// double downhill: a column-L trip that names an OLDER uphill does not shield the newer uphill from the next downhill
const u18 = { leg: 'up', downhillRecorded: true, downActual: 180, flags: [], trip: { id: 'a1', date: '2026-10-18', direction: 'ขาขึ้น', driver: 'Q', plate: '70-7777' } };
const u24 = { leg: 'up', downhillRecorded: true, downActual: 180, flags: [], trip: { id: 'a2', date: '2026-10-24', direction: 'ขาขึ้น', driver: 'Q', plate: '70-7777' } };
const dL = { leg: 'down', status: 'ok', flags: [], actual: { daopaisan_nakhonsawan: 180 }, trip: { id: 'a3', date: '2026-10-24', direction: 'ขาล่อง', driver: 'Q', plate: '70-7777', fuelFrom: 'colL', fuelRef: { date: '2026-10-18' } } };
const d26 = { leg: 'down', status: 'ok', flags: [], actual: { daopaisan_nakhonsawan: 180 }, trip: { id: 'a4', date: '2026-10-26', direction: 'ขาล่อง', driver: 'Q', plate: '70-7777' } };
const seq7 = [u18, u24, dL, d26];
flagDoubleDownhill(seq7, seq7.map(r => r.trip));
// rate versions by effective date (user decision 17 Nov 2026: new sheet from 13 Nov 2026)
const vOld = { effectiveFrom: '', standards: [{ cls: '10W', origin: 'กรุงเทพ', destination: 'เพชรบูรณ์', variant: 'standard', up: { jittamas_bangpain: 80 }, upTotal: 80, down: 120, downVictor: 120, flags: [] }] };
const vNew = { effectiveFrom: '2026-11-13', standards: [{ cls: '10W', origin: 'กรุงเทพ', destination: 'เพชรบูรณ์', variant: 'via_bkk', up: { jittamas_bangpain: 60 }, upTotal: 60, down: 120, downVictor: 120, flags: [] },
    { cls: '10W', origin: 'กรุงเทพ', destination: 'เพชรบูรณ์', variant: 'via_nsw', up: { jittamas_bangpain: 90 }, upTotal: 90, down: 120, downVictor: 120, flags: [] }] };
eq('version by trip date', [rateVersionFor([vOld, vNew], '2026-11-12'), rateVersionFor([vOld, vNew], '2026-11-13'), rateVersionFor([vNew, vOld], '2026-12-01'), rateVersionFor([vOld, vNew], '')], [vOld, vNew, vNew, vNew]);
eq('no version covers the date → null', rateVersionFor([vNew], '2026-10-01'), null);
const ctxForDate = makeRateContexts([vOld, vNew], [{ registrationNumber: '70-4545', vehicleType: '10W', driveType: 'รถบริษัท' }]);
const pe = (date) => auditTrip({ direction: 'ขาขึ้น', origin: 'HiQ', plate: '70-4545', destination: 'เมืองเพชรบูรณ์', date, gasStationsLiters: { jittamas_bangpain: 80 } }, ctxForDate(date), 0);
eq('trip before 13 Nov judged by the old set, from 13 Nov by the new one', [pe('2026-11-12').status, pe('2026-11-13').status], ['ok', 'manual']);
eq('one context per version (cached)', ctxForDate('2026-01-01') === ctxForDate('2026-05-05'), true);
eq('uncovered date → empty context, not another period', makeRateContexts([vNew], [])('2026-10-01').std, {});
eq('save from 13 Nov: current archived and still used, later sets retired', planRateSave({ effectiveFrom: '' }, [{ id: 'h1', effectiveFrom: '2026-11-20' }, { id: 'h2', effectiveFrom: '2026-01-01' }, { id: 'h3', effectiveFrom: '2026-12-01', retired: true }], '2026-11-13'),
    { archiveCurrent: true, archivedRetired: false, retire: ['h1'] });
eq('re-import for the same date replaces the current set', planRateSave({ effectiveFrom: '2026-11-13' }, [], '2026-11-13').archivedRetired, true);
eq('"all months" retires everything', planRateSave({ effectiveFrom: '2026-11-13' }, [{ id: 'h1', effectiveFrom: '' }], ''), { archiveCurrent: true, archivedRetired: true, retire: ['h1'] });
eq('first import: nothing to archive', planRateSave(null, [], '').archiveCurrent, false);
// the actual write: the user's case — current set (no start date) archived and still used before 13 Nov
const curStored = { meta: { fileName: 'old.xlsx', importedAt: '17/11/2569 13:06:31', count: 81 }, rows: { r001: { cls: '18W' } } };
const upd = buildRateSaveValue(curStored, { r001: { cls: '10W' } }, { fileName: 'new.xlsx', importedAt: 'T2', count: 88, effectiveFrom: '2026-11-13', saveId: 'S1' }, 'K1', '');
eq('save writes the new set with its start date', [upd.meta.effectiveFrom, upd.meta.saveId, upd.rows.r001.cls], ['2026-11-13', 'S1', '10W']);
eq('the old set moves to history, still in use, rows kept', [upd.history.K1.meta.retired, upd.history.K1.meta.effectiveFrom, upd.history.K1.meta.fileName, upd.history.K1.rows.r001.cls], [false, '', 'old.xlsx', '18W']);
eq('no undefined values', JSON.stringify(upd, (k, v) => v === undefined ? 'UNDEF' : v).includes('UNDEF'), false);
eq('first ever save: nothing archived, no history key', Object.keys(buildRateSaveValue(null, { r001: {} }, { fileName: 'first.xlsx', importedAt: 'T', count: 1, effectiveFrom: '', saveId: 'S0' }, 'K2', '')), ['meta', 'rows']);
eq('stored set changed since the preview → refused (null)', [buildRateSaveValue(upd, {}, { saveId: 'S9' }, 'K9', ''), buildRateSaveValue(curStored, {}, { saveId: 'S9' }, 'K9', 'S1')], [null, null]);
const upd3 = buildRateSaveValue(upd, { r1: {} }, { fileName: 'fix.xlsx', importedAt: 'T3', effectiveFrom: '2026-11-13', saveId: 'S2' }, 'K3', 'S1');
eq('re-import for the same date: the replaced set is retired, the older one stays in use', [upd3.history.K3.meta.retired, upd3.history.K1.meta.retired, upd3.history.K1.rows.r001.cls], [true, false, '18W']);
const upd4 = buildRateSaveValue(upd, { r1: {} }, { fileName: 'all.xlsx', importedAt: 'T4', effectiveFrom: '', saveId: 'S3' }, 'K4', 'S1');
eq('"all months": every earlier set retired, rows kept as backup', [upd4.history.K1.meta.retired, upd4.history.K4.meta.retired, !!upd4.history.K1.rows], [true, true, true]);
const lostList = ratesMissingFrom([...standards, { cls: 'EMPTY_TRAILER_KPP', origin: '', destination: '', variant: 'standard', extraLiters: 20 }], standards.filter(s => s.destination !== 'แพร่'));
eq('import preview names rates the file would drop (incl. the empty-trailer rule)', [lostList.length, lostList.some(x => x.includes('แพร่')), lostList.some(x => x.includes('+20'))], [2, true, true]);
eq('older-queue column-L trip in between does not hide the next real double', [d26.flags.some(f => f.startsWith('อาจบันทึกขาล่องซ้ำ')), u24.flags.some(f => f.startsWith('อาจบันทึกขาล่องซ้ำ'))], [true, true]);

// rate file diff (19 Nov 2026)
{
    const { rateDiff } = await import('../src/fuelAudit.js');
    const r = (dest, up, extra = {}) => ({ cls: '18W', origin: 'กรุงเทพ', destination: dest, destinationLabel: dest, variant: 'standard', up, down: 180, downVictor: 190, allowanceText: 'เบี้ยขับ 2000', flags: [], ...extra });
    const before = [r('เชียงใหม่', { jittamas_bangpain: 255, srinakorn_klongklung: 50 }), r('ตาก', { jittamas_bangpain: 130 }), r('แพร่', { jittamas_bangpain: 200 })];
    const after = [r('เชียงใหม่', { jittamas_bangpain: 265, srinakorn_klongklung: 40 }), r('ตาก', { jittamas_bangpain: 130 }), r('พิจิตร', { jittamas_bangpain: 70 })];
    const d = rateDiff(before, after);
    eq('rate diff: changed figures old → new, added, removed, unchanged', [d.changed.map(c => c.fields.map(f => `${f.field}:${f.from}->${f.to}`).join(',')), d.added.map(a => a.label), d.removed.map(a => a.label), d.unchanged, d.isFirst],
        [['up:jittamas_bangpain:255->265,up:srinakorn_klongklung:50->40'], ['พ่วง กรุงเทพ → พิจิตร'], ['พ่วง กรุงเทพ → แพร่'], 1, false]);
    eq('rate diff: first upload / identical file', [rateDiff([], after).isFirst, rateDiff(after, after).changed.length], [true, 0]);
}

// Rate file update 1 Dec 2026, sheet "เก็บสหพัฒน์": เต็กย้ง limit by truck class (6 ล้อ 25 / 10 ล้อ 35 / 18 ล้อ 53).
// User 2 Dec 2026: the new file applies from 1 Dec 2026 only; older periods keep the settings limit (53 for all).
{
    const { PICKUP_CLASS, rateDiff, suggestFill: sf } = await import('../src/fuelAudit.js');
    // Same shape as the real sheet: used range starts at column B (SheetJS rows start there), units row under the classes.
    const pickupRows = [
        ['ปลายทาง', 'ปั๊มคาลเท็กซ์ เต็กย้ง เครือสหพัฒน์', '', ''],
        ['', '6 ล้อ', '10ล้อ', '18ล้อ'],
        ['', '(จำนวนลิตร)', '(จำนวนลิตร)', '(จำนวนลิตร)'],
        ['เก็บสหพัฒน์', 25, 35, 53],
    ];
    const parsed = parseRateSheet({ 'เหนือ': sheet, 'เก็บสหพัฒน์': { rows: pickupRows, startRow: 2 } });
    const pk = parsed.standards.filter(s => s.cls === PICKUP_CLASS);
    eq('pickup sheet parsed (not skipped): pump, class liters, Excel row', [pk.length, pk[0]?.pump, pk[0]?.classLiters, pk[0]?.row, pk[0]?.flags, parsed.skippedSheets],
        [1, 'tekyong_chonburi', { '6W': 25, '10W': 35, '18W': 53 }, 6, [], []]);
    eq('pickup row adds no destination / downhill default', [parsed.standards.length, pk[0]?.destination, pk[0]?.down], [standards.length + 1, '', 0]);
    const odd = parseRateSheet({ p: [['ปลายทาง', 'ปั๊มเต็กย้ง', '', '', ''], ['', '6 ล้อ', '10ล้อ', '18ล้อ', '6 ล้อพ่วง'], ['เก็บสหพัฒน์', 90.47619, '', 53, 30]] }).standards[0];
    eq('pickup: unrounded liters, empty cell and an unknown class header are flagged, not guessed',
        [odd.classLiters, odd.flags.length, odd.flags.some(f => f.includes('ไม่เป็นจำนวนเต็ม')), odd.flags.some(f => f.includes('10ล้อ ไม่มีจำนวนลิตร')), odd.flags.some(f => f.includes('6 ล้อพ่วง'))],
        [{ '6W': 90.47619, '18W': 53 }, 3, true, true, true]);
    eq('a sheet without a pickup pump is still skipped', parseRateSheet({ 'ไนน์สตาร์ ระยอง': [['เติมที่ ปั๊ม นิสสัน สิงห์บุรี']] }).skippedSheets, ['ไนน์สตาร์ ระยอง']);

    const veh = [
        { registrationNumber: '70-1010', vehicleType: '10W', driveType: 'รถบริษัท' },
        { registrationNumber: '70-1818', vehicleType: '18W', driveType: 'รถบริษัท' },
        { registrationNumber: '70-0606', vehicleType: '6ล้อพ่วงตู้', driveType: 'รถบริษัท' },
    ];
    const withSheet = buildAuditContext([...nswStd, ...pk], veh, { originExtras: DEFAULT_ORIGIN_EXTRAS });
    const run = (ctx, plate, L, origin = 'สหพัฒน์') => auditTrip({ direction: 'ขาขึ้น', origin, plate, destination: 'กำแพงเพชร', gasStationsLiters: L }, ctx);
    const r10 = run(withSheet, '70-1010', { jittamas_bangpain: 50, daopaisan_nakhonsawan: 120, tekyong_chonburi: 53 });
    eq('sheet in force: 10 ล้อ เต็กย้ง 53 → over +18 (limit 35)', [r10.status, r10.diff, r10.flags.some(f => f.includes('ไม่เกิน 35 ลิตร') && f.includes('เก็บสหพัฒน์'))], ['over', 18, true]);
    eq('sheet in force: 10 ล้อ เต็กย้ง 35 → ok', run(withSheet, '70-1010', { jittamas_bangpain: 50, daopaisan_nakhonsawan: 120, tekyong_chonburi: 35 }).status, 'ok');
    eq('sheet in force: 18 ล้อ เต็กย้ง 53 → ok', run(withSheet, '70-1818', { jittamas_bangpain: 80, daopaisan_nakhonsawan: 180, tekyong_chonburi: 53 }).status, 'ok');
    eq('sheet in force: pickup still an allowance (no เต็กย้ง → ok)', run(withSheet, '70-1010', { jittamas_bangpain: 50, daopaisan_nakhonsawan: 120 }).status, 'ok');
    eq('sheet in force: non-matching origin gets nothing', run(withSheet, '70-1818', { jittamas_bangpain: 80, daopaisan_nakhonsawan: 180, tekyong_chonburi: 53 }, 'HiQ').status, 'over');
    // A class the sheet does not list (หกล้อ isuzu + หางตู้) → 0, with the reason shown — never another class's figure.
    const ctxBox = buildAuditContext([{ cls: '6W_BOX', origin: 'กรุงเทพ', destination: 'กำแพงเพชร', variant: 'standard', up: { jittamas_bangpain: 60 }, down: 0, downVictor: 0, flags: [] }, ...pk], veh, { originExtras: DEFAULT_ORIGIN_EXTRAS });
    const rBox = run(ctxBox, '70-0606', { jittamas_bangpain: 60, tekyong_chonburi: 25 });
    eq('class not in the sheet → no allowance + reason', [rBox.status, rBox.diff, rBox.flags.some(f => f.includes('ไม่มีลิตรของหกล้อ isuzu + หางตู้'))], ['over', 25, true]);

    // Rate versions: before 1 Dec 2026 the set has no pickup sheet → the settings limit 53 for every class.
    const ctxForDate = makeRateContexts([{ effectiveFrom: '2026-11-13', standards: nswStd }, { effectiveFrom: '2026-12-01', standards: [...nswStd, ...pk] }], veh, { originExtras: DEFAULT_ORIGIN_EXTRAS });
    const L10 = { jittamas_bangpain: 50, daopaisan_nakhonsawan: 120, tekyong_chonburi: 53 };
    const nov = run(ctxForDate('2026-11-30'), '70-1010', L10), dec = run(ctxForDate('2026-12-01'), '70-1010', L10);
    eq('10 ล้อ เต็กย้ง 53: 30 Nov (old set) ok · 1 Dec (new set) over +18', [nov.status, dec.status, dec.diff], ['ok', 'over', 18]);

    // KPP trailer drop beyond กพ. (manual): the class limit is what is taken off the diff.
    const kppVeh = [{ registrationNumber: '70-1818', vehicleType: '18W', driveType: 'รถบริษัท' }];
    const kppTrip = { direction: 'ขาขึ้น', origin: 'สหพัฒน์', plate: '70-1818', destination: 'แม่สอด', jobDetail: 'ตัดลูก กพ', gasStationsLiters: { jittamas_bangpain: 210, tekyong_chonburi: 53 } };
    const kpp18 = auditTrip(kppTrip, buildAuditContext([...standards, ...dropStd, ...pk], kppVeh, { originExtras: DEFAULT_ORIGIN_EXTRAS }));
    const kppNone = auditTrip(kppTrip, buildAuditContext([...standards, ...dropStd], kppVeh));
    eq('KPP drop: 18 ล้อ class limit 53 counted, note names the sheet', [kpp18.status, kpp18.expectedTotal - kppNone.expectedTotal, kpp18.reason.includes('ไม่เกิน 53 ลิตร (พ่วง ตามชีต')], ['manual', 53, true]);

    // Entry form card: the limit shown follows the truck class.
    const sug = sf({ plate: '70-1010', vehicleType: '10W', origin: 'สหพัฒน์', destination: 'กำแพงเพชร', direction: 'ขาขึ้น' }, withSheet);
    eq('entry form: 10 ล้อ sees 35 from the sheet', [sug.ok, sug.extras.map(x => x.maxLiters)], [true, [35]]);
    const sugOld = sf({ plate: '70-1010', vehicleType: '10W', origin: 'สหพัฒน์', destination: 'กำแพงเพชร', direction: 'ขาขึ้น' }, buildAuditContext(nswStd, veh, { originExtras: DEFAULT_ORIGIN_EXTRAS }));
    eq('entry form: without the sheet the settings limit 53', sugOld.extras.map(x => x.maxLiters), [53]);

    // Review fixes (2 Dec 2026, Claude high review):
    // 1) liters typed as text are read; a row without any liters is never used (would allow 0 for every class).
    const txt = parseRateSheet({ p: [['ปลายทาง', 'ปั๊มเต็กย้ง', '', ''], ['', '6 ล้อ', '10ล้อ', '18ล้อ'], ['เก็บสหพัฒน์', '25', '35', '53']] }).standards[0];
    eq('review: text liters read', [txt?.classLiters, txt?.flags], [{ '6W': 25, '10W': 35, '18W': 53 }, []]);
    const emptyRow = { ...pk[0], classLiters: {} };
    eq('review: a pickup row with no liters is not used (settings limit stays)', run(buildAuditContext([...nswStd, emptyRow], veh, { originExtras: DEFAULT_ORIGIN_EXTRAS }), '70-1818', { jittamas_bangpain: 80, daopaisan_nakhonsawan: 180, tekyong_chonburi: 53 }).status, 'ok');
    // 2) the block ends at a blank row / next header: a second table or notes below are not read as more rows.
    const two = parseRateSheet({ p: [['ปลายทาง', 'ปั๊มเต็กย้ง', '', ''], ['', '6 ล้อ', '10ล้อ', '18ล้อ'], ['เก็บสหพัฒน์', 25, 35, 53], [], ['1. หมายเหตุ', 5, 5, 5],
        ['ปลายทาง', 'ปั๊มอื่น', '', ''], ['', '6 ล้อ', '10ล้อ', '18ล้อ'], ['เก็บที่อื่น', 10, 20, 30]] }).standards;
    eq('review: block stops at the blank row', two.map(s => s.destinationLabel), ['เก็บสหพัฒน์']);
    // 3) the sheet's liters apply only to the pickup it names; น้ำพริกฉั่วฮะเส็ง (also in the default rule) keeps 53.
    const nam = run(withSheet, '70-1010', { jittamas_bangpain: 50, daopaisan_nakhonsawan: 120, tekyong_chonburi: 53 }, 'น้ำพริกฉั่วฮะเส็ง');
    eq('review: pickup not named in the sheet keeps the settings limit 53', [nam.status, nam.flags.some(f => f.includes('ไม่เกิน 53 ลิตร') && !f.includes('ตามชีต'))], ['ok', true]);
    eq('review: "สหพัฒน์ ศรีราชา" matches the sheet row (spaces ignored)', run(withSheet, '70-1010', L10, 'สหพัฒน์ ศรีราชา').diff, 18);
    // 4) entry form card uses the class the audit uses (solo head + trailer dropped at นว → judged as the pair).
    const vehPair = [{ registrationNumber: '70-1010', vehicleType: '10W', driveType: 'รถบริษัท' }, { registrationNumber: '70-1010-2020', vehicleType: '18W', driveType: 'รถบริษัท' }];
    const ctxPair = buildAuditContext([...nswStd, ...pk], vehPair, { originExtras: DEFAULT_ORIGIN_EXTRAS });
    const sp = sf({ plate: '70-1010', vehicleType: '10W', origin: 'สหพัฒน์', destination: 'กำแพงเพชร', direction: 'ขาขึ้น', jobDetail: 'ตัดลูกนว.' }, ctxPair);
    eq('review: entry form limit = audit class (pair 18W → 53)', [sp.cls, sp.extras.map(x => x.maxLiters)], ['18W', [53]]);
    // 5) unknown vehicle on a KPP drop beyond กพ.: the note says the class is unknown, not that the sheet lacks it.
    const unk = auditTrip({ ...kppTrip, plate: '99-9999' }, buildAuditContext([...standards, ...dropStd, ...pk], kppVeh, { originExtras: DEFAULT_ORIGIN_EXTRAS }));
    eq('review: unknown vehicle → "ไม่รู้ประเภทรถ" note', unk.reason.includes('ไม่รู้ประเภทรถ'), true);

    // Codex round 1 (2 Dec 2026):
    // P2 a second pump table to the right in the same header row is not read into the เต็กย้ง row.
    const side = parseRateSheet({ p: [['ปลายทาง', 'ปั๊มเต็กย้ง', '', '', 'ปั๊มอื่น', '', ''], ['', '6 ล้อ', '10ล้อ', '18ล้อ', '6 ล้อ', '10ล้อ', '18ล้อ'], ['เก็บสหพัฒน์', 25, 35, 53, 1, 2, 3]] }).standards;
    eq('codex: only the columns under the เต็กย้ง header', side.map(s => s.classLiters), [{ '6W': 25, '10W': 35, '18W': 53 }]);
    // P2 a row of 0 / "-" is imported (0 = no extra), not dropped back to the settings 53.
    const zero = parseRateSheet({ p: [['ปลายทาง', 'ปั๊มเต็กย้ง', '', ''], ['', '6 ล้อ', '10ล้อ', '18ล้อ'], ['', '(จำนวนลิตร)', '(จำนวนลิตร)', '(จำนวนลิตร)'], ['เก็บสหพัฒน์', 0, '-', 53]] }).standards[0];
    eq('codex: 0 kept, "-" flagged, units row skipped', [zero?.classLiters, zero?.flags.some(f => f.includes('อ่านจำนวนลิตรไม่ออก ("-")')), zero?.row], [{ '6W': 0, '18W': 53 }, true, 4]);
    const allZero = { ...pk[0], classLiters: { '6W': 0, '10W': 0, '18W': 0 } };
    eq('codex: all-0 row in force → 10 ล้อ เต็กย้ง 35 is over (not the settings 53)', run(buildAuditContext([...nswStd, allZero], veh, { originExtras: DEFAULT_ORIGIN_EXTRAS }), '70-1010', { jittamas_bangpain: 50, daopaisan_nakhonsawan: 120, tekyong_chonburi: 35 }).diff, 35);
    // P2 several rows match one origin: the most specific place wins; a tie with different liters → note, 0.
    const sri = { ...pk[0], destinationLabel: 'เก็บสหพัฒน์ ศรีราชา', variant: 'x', row: 7, classLiters: { '6W': 20, '10W': 30, '18W': 40 } };
    const ctxTwo = buildAuditContext([...nswStd, ...pk, sri], veh, { originExtras: DEFAULT_ORIGIN_EXTRAS });
    eq('codex: "สหพัฒน์ ศรีราชา" uses the ศรีราชา row (30), plain "สหพัฒน์" the general row (35)',
        [run(ctxTwo, '70-1010', L10, 'สหพัฒน์ ศรีราชา').diff, run(ctxTwo, '70-1010', L10, 'สหพัฒน์').diff], [23, 18]);
    const dup = { ...pk[0], variant: 'y', row: 8, classLiters: { '6W': 25, '10W': 40, '18W': 53 } };
    const rDup = run(buildAuditContext([...nswStd, ...pk, dup], veh, { originExtras: DEFAULT_ORIGIN_EXTRAS }), '70-1010', L10);
    eq('codex: two rows for the same place with different liters → no allowance + note', [rDup.diff, rDup.flags.some(f => f.includes('หลายแถวตรงกับต้นทางนี้'))], [53, true]);

    // Codex round 2: rows tied on the place that differ only in ANOTHER class are not a conflict for this truck.
    const dup6 = { ...pk[0], variant: 'z', row: 9, classLiters: { '6W': 30, '10W': 35, '18W': 53 } };
    const ctxDup6 = buildAuditContext([...nswStd, ...pk, dup6], veh, { originExtras: DEFAULT_ORIGIN_EXTRAS });
    eq('codex r2: 10 ล้อ unaffected by a 6 ล้อ difference (limit 35 → over +18)', run(ctxDup6, '70-1010', L10).diff, 18);
    // Codex round 3: a pump header typed in every cell (not merged) is still one table with all its classes.
    const rep = parseRateSheet({ p: [['ปลายทาง', 'ปั๊มเต็กย้ง', 'ปั๊มเต็กย้ง', 'ปั๊มเต็กย้ง'], ['', '6 ล้อ', '10ล้อ', '18ล้อ'], ['เก็บสหพัฒน์', 25, 35, 53]] }).standards;
    eq('codex r3: repeated pump header → one row with all classes', rep.map(s => s.classLiters), [{ '6W': 25, '10W': 35, '18W': 53 }]);
    // Import preview diff: the new sheet shows as added, a changed class figure as old → new.
    const d1 = rateDiff(nswStd, [...nswStd, ...pk]);
    eq('rate diff: pickup row added with its class liters', [d1.added.map(a => a.label), d1.added[0]?.now], [['เติมเพิ่มที่จุดรับของ เก็บสหพัฒน์ (เต็กย้งทวีโชค (ชลบุรี))'], { 'class:6W': 25, 'class:10W': 35, 'class:18W': 53 }]);
    const d2 = rateDiff([...nswStd, ...pk], [...nswStd, { ...pk[0], classLiters: { ...pk[0].classLiters, '10W': 40 } }]);
    eq('rate diff: class figure change 35 → 40', d2.changed.map(c => c.fields.map(f => `${f.field}:${f.from}->${f.to}`).join(',')), ['class:10W:35->40']);
}

// Rate file update 1 Dec 2026, sheet "ลงไกล สมุทรสาคร สงคราม เพชรบุรี": downhill extra at เอกวิทัศน์ by delivery area.
{
    const { rateDiff, LONG_HAUL_CLASS, DEFAULT_LONG_HAUL_MAP, normalizeLongHaulMap, parseLongHaulMapText, longHaulMapText } = await import('../src/fuelAudit.js');
    const { reconcileColumnL } = await import('../src/downhillFuel.js');
    const lhRows = [
        ['เติมที่ปั๊ม เอกวิทัศน์ นนทบุรี', '', 'ใหม่ ใช้ระบบน้ำมัน (ลิตร) '],
        ['สถานที่', 'ระยะทาง', '10w / 6w พ่วง', '18w / 10wพ่วง', 'หมายเหตุ'],
        ['กระทุ่มแบน , สมุทรสาคร , มหาชัย ', 60, 15, 20, 'แวะเก็บงานขากลับ 10w = 100 / 18w = 200'],
        ['วาไรตี้ฟู้ดส์ บางโทรัด สมุทรสาคร', 100, 25, 30, ''],
        ['อำเภออัมพวา สมุทรสงคราม', 160, 40, 50, ''],
        ['บ้านไร่* - ศรีเทพ จ.เพชรบูรณ์', '', '', 100, 'จ่ายค่าน้ำมัน เพิ่ม 18w = 1200'],
        [],
        ['* รถเข้าบ้านไร่ เติมปั๊มไพศาล'],
    ];
    const sugar = [['ปั๊ม', 'ต้นทาง', 'ปลายทาง', 'ระยะทาง', 'ประเภทรถ', 'จำนวนน้ำมัน', 'ประเภทรถ', 'จำนวนน้ำมัน'], ['จิตตมาศ', 'พุทธมณฑล(กทม) - เกษตรไทยตาคลี', 'กทม - นครปฐม - สมุทรปราการ', 420, '10w', 100, '18w', 140]];
    const parsed = parseRateSheet({ 'ลงไกล': { rows: lhRows, startRow: 1 }, 'ตีเปล่าไปขึ้นน้ำตาล': sugar });
    const lh = parsed.standards.filter(s => s.cls === LONG_HAUL_CLASS);
    eq('ลงไกล: 4 rows, sugar sheet still skipped', [lh.length, parsed.skippedSheets], [4, ['ตีเปล่าไปขึ้นน้ำตาล']]);
    eq('ลงไกล: 10w / 6w พ่วง → 10W + 6W_BOX, 18w / 10wพ่วง → 18W, pump เอกวิทัศน์, Excel row', [lh[0].classLiters, lh[0].pump, lh[0].row, lh[0].flags], [{ '10W': 15, '6W_BOX': 15, '18W': 20 }, 'ekawitat_nonthaburi', 4, []]);
    eq('ลงไกล: "*" row flagged with the footnote, never applied; missing 10w flagged', [lh[3].starred, lh[3].flags.some(f => f.includes('รถเข้าบ้านไร่ เติมปั๊มไพศาล')), lh[3].flags.some(f => f.includes('ไม่มีจำนวนลิตร'))], [true, true, true]);

    const v = [{ registrationNumber: '70-1818', vehicleType: '18W', driveType: 'รถบริษัท' }, { registrationNumber: '70-1010', vehicleType: '10W', driveType: 'รถบริษัท' },
        { registrationNumber: '70-6060', vehicleType: '6W', driveType: 'รถบริษัท' }, { registrationNumber: '70-6161', vehicleType: '6ล้อพ่วงตู้', driveType: 'รถบริษัท' }];
    const downRates = [{ cls: '18W', origin: 'กรุงเทพ', destination: 'พิษณุโลก', variant: 'standard', up: {}, down: 180, downVictor: 190, flags: [] },
        { cls: '10W', origin: 'กรุงเทพ', destination: 'พิษณุโลก', variant: 'standard', up: {}, down: 120, downVictor: 120, flags: [] },
        { cls: '6W', origin: 'กรุงเทพ', destination: 'พิษณุโลก', variant: 'standard', up: {}, down: 80, downVictor: 80, flags: [] },
        { cls: '6W_BOX', origin: 'กรุงเทพ', destination: 'พิษณุโลก', variant: 'standard', up: {}, down: 120, downVictor: 120, flags: [] }];
    const ctxNew = buildAuditContext([...downRates, ...lh], v);
    const ctxOld = buildAuditContext(downRates, v);
    const dn = (ctx, plate, dest, L, extra = {}) => auditTrip({ direction: 'ขาล่อง', plate, origin: 'เกษตรไทย(ตาคลี)', destination: dest, date: '2026-12-02', gasStationsLiters: L, ...extra }, ctx);
    const r1 = dn(ctxNew, '70-1818', 'วาไรตี้(สมุทรสาคร)', { daopaisan_nakhonsawan: 180, ekawitat_nonthaburi: 30 });
    eq('ลงไกล: พ่วง วาไรตี้ ไพศาล 180 + เอกวิทัศน์ 30 → ok, expected 210, no off-pump flag',
        [r1.status, r1.diff, r1.expectedTotal, r1.flags.some(f => f.startsWith('เติมปั๊มอื่นแทนไพศาล')), r1.flags.some(f => f.startsWith('งานลงไกล:') && f.includes('30'))], ['ok', 0, 210, false, true]);
    const r1old = dn(ctxOld, '70-1818', 'วาไรตี้(สมุทรสาคร)', { daopaisan_nakhonsawan: 180, ekawitat_nonthaburi: 30 });
    eq('ลงไกล: rate set without the sheet (before 1 Dec) unchanged → over 30 + off-pump', [r1old.status, r1old.diff, r1old.flags.some(f => f.startsWith('เติมปั๊มอื่นแทนไพศาล'))], ['over', 30, true]);
    eq('ลงไกล: over the limit (40 vs 30) → over 10', [dn(ctxNew, '70-1818', 'วาไรตี้(สมุทรสาคร)', { daopaisan_nakhonsawan: 180, ekawitat_nonthaburi: 40 }).status, dn(ctxNew, '70-1818', 'วาไรตี้(สมุทรสาคร)', { daopaisan_nakhonsawan: 180, ekawitat_nonthaburi: 40 }).diff], ['over', 10]);
    const r0 = dn(ctxNew, '70-1818', 'วาไรตี้(สมุทรสาคร)', { daopaisan_nakhonsawan: 180 });
    eq('ลงไกล: an allowance — not filling it is ok, no note', [r0.status, r0.flags.length], ['ok', 0]);
    const rT = dn(ctxNew, '70-1818', 'ฐิตินันท์(สมุทรสาคร)', { daopaisan_nakhonsawan: 180, ekawitat_nonthaburi: 30 });
    eq('ลงไกล: ฐิตินันท์ → วาไรตี้ row 30 (user decision) with the note', [rT.status, rT.flags.some(f => f.includes('ตามที่เติมจริง'))], ['ok', true]);
    eq('ลงไกล: typo "ฐิตินัน(สมุทรสาคร)" also matched', dn(ctxNew, '70-1818', 'ฐิตินัน(สมุทรสาคร)', { daopaisan_nakhonsawan: 180, ekawitat_nonthaburi: 30 }).status, 'ok');
    eq('ลงไกล: หยั่นหว่อหยุ่น(มหาชัย) 18W 20 / 10W 15 / 6W_BOX 15', [
        dn(ctxNew, '70-1818', 'หยั่นหว่อหยุ่น(มหาชัย)', { daopaisan_nakhonsawan: 180, ekawitat_nonthaburi: 20 }).status,
        dn(ctxNew, '70-1010', 'หยั่นหว่อหยุ่น(มหาชัย)', { daopaisan_nakhonsawan: 120, ekawitat_nonthaburi: 20 }).diff,
        dn(ctxNew, '70-6161', 'หยั่นหว่อหยุ่น(มหาชัย)', { daopaisan_nakhonsawan: 120, ekawitat_nonthaburi: 15 }).status], ['ok', 5, 'ok']);
    const r6 = dn(ctxNew, '70-6060', 'วาไรตี้(สมุทรสาคร)', { daopaisan_nakhonsawan: 80, ekawitat_nonthaburi: 20 });
    eq('ลงไกล: 6 ล้อ (not in the sheet) → 0 + note, fill counted as another pump', [r6.status, r6.diff, r6.flags.some(f => f.includes('ไม่มีลิตรของหกล้อ'))], ['over', 20, true]);
    const rU = dn(ctxNew, '70-1818', 'สยามรุ่งเรืองฟู้ดส์(สมุทรสาคร)', { daopaisan_nakhonsawan: 180, ekawitat_nonthaburi: 20 });
    eq('ลงไกล: unmapped destination → no allowance + "ไม่อยู่ในรายการจับคู่" note', [rU.status, rU.diff, rU.flags.some(f => f.includes('ไม่อยู่ในรายการจับคู่งานลงไกล'))], ['over', 20, true]);
    eq('ลงไกล: น้ำพริกฉั่วฮะเส็ง is not in the default map', DEFAULT_LONG_HAUL_MAP.some(e => e.keywords.some(k => 'น้ำพริกฉั่วฮะเส็ง'.includes(k))), false);
    const unkV = dn(ctxNew, '99-9999', 'วาไรตี้(สมุทรสาคร)', { daopaisan_nakhonsawan: 180, ekawitat_nonthaburi: 30 });
    eq('ลงไกล: unknown plate → no rate (class unknown), never an allowance', unkV.status, 'no-rate');
    // ambiguous: two entries with different liters for this class; a place naming no row; a "*" row
    const amb = buildAuditContext([...downRates, ...lh], v, { longHaulMap: [{ place: 'วาไรตี้', keywords: ['วาไรตี้'] }, { place: 'อัมพวา', keywords: ['สมุทรสาคร'] }] });
    const rA = dn(amb, '70-1818', 'วาไรตี้(สมุทรสาคร)', { daopaisan_nakhonsawan: 180, ekawitat_nonthaburi: 30 });
    eq('ลงไกล: two map entries with different liters → 0 + note', [rA.diff, rA.flags.some(f => f.includes('หลายแถวในรายการจับคู่'))], [30, true]);
    // Codex round 1: different rows with EQUAL liters are still ambiguous; a contradicting duplicate area is not picked;
    // a "*" outside the place cell still blocks the row.
    const eqL = buildAuditContext([...downRates, ...lh, { ...lh[1], destinationLabel: 'ที่อื่น สมุทรสาคร', variant: 'x2', row: 98 }], v, { longHaulMap: [{ place: 'วาไรตี้', keywords: ['วาไรตี้'] }, { place: 'ที่อื่น', keywords: ['สมุทรสาคร'] }] });
    eq('codex: two rows with equal liters → still ambiguous (0 + note)', dn(eqL, '70-1818', 'วาไรตี้(สมุทรสาคร)', { daopaisan_nakhonsawan: 180, ekawitat_nonthaburi: 30 }).diff, 30);
    const dupP = parseRateSheet({ 'ลงไกล': [...lhRows.slice(0, 4), ['วาไรตี้ฟู้ดส์ บางโทรัด สมุทรสาคร', 100, 25, 40, '']] }).standards;
    const rDupL = dn(buildAuditContext([...downRates, ...dupP], v), '70-1818', 'วาไรตี้(สมุทรสาคร)', { daopaisan_nakhonsawan: 180, ekawitat_nonthaburi: 30 });
    eq('codex: same area twice with different liters → 0 + note (not the first row)', [rDupL.diff, rDupL.flags.some(f => f.includes('ตรงกับหลายแถวในชีต'))], [30, true]);
    const exact = parseRateSheet({ 'ลงไกล': [...lhRows.slice(0, 4), ['วาไรตี้ฟู้ดส์ บางโทรัด สมุทรสาคร', 100, 25, 30, '']] }).standards;
    eq('codex: an exact repeat row is used once', dn(buildAuditContext([...downRates, ...exact], v), '70-1818', 'วาไรตี้(สมุทรสาคร)', { daopaisan_nakhonsawan: 180, ekawitat_nonthaburi: 30 }).status, 'ok');
    const starCell = parseRateSheet({ 'ลงไกล': [...lhRows.slice(0, 3), ['วาไรตี้ฟู้ดส์ บางโทรัด สมุทรสาคร', '100*', 25, 30, '']] }).standards.find(s => s.destinationLabel.startsWith('วาไรตี้'));
    eq('codex: "*" in another cell marks the row starred', starCell.starred, true);
    const same = buildAuditContext([...downRates, ...lh], v, { longHaulMap: [{ place: 'วาไรตี้', keywords: ['วาไรตี้'] }, { place: 'วาไรตี้', keywords: ['สมุทรสาคร'] }] });
    eq('ลงไกล: two entries pointing at the same row are fine', dn(same, '70-1818', 'วาไรตี้(สมุทรสาคร)', { daopaisan_nakhonsawan: 180, ekawitat_nonthaburi: 30 }).status, 'ok');
    const star = buildAuditContext([...downRates, ...lh], v, { longHaulMap: [{ place: 'ศรีเทพ', keywords: ['ศรีเทพ'] }] });
    const rS = dn(star, '70-1818', 'ศรีเทพ', { daopaisan_nakhonsawan: 180, ekawitat_nonthaburi: 100 });
    eq('ลงไกล: the "*" row is never applied (ไม่พบแถว note, fill not allowed)', [rS.diff, rS.flags.some(f => f.includes('ไม่พบแถว "ศรีเทพ"'))], [100, true]);
    const wide = buildAuditContext([...downRates, ...lh], v, { longHaulMap: [{ place: 'สมุทร', keywords: ['วาไรตี้'] }] });
    eq('ลงไกล: a place word matching several rows → 0 + note', dn(wide, '70-1818', 'วาไรตี้(สมุทรสาคร)', { daopaisan_nakhonsawan: 180, ekawitat_nonthaburi: 30 }).flags.some(f => f.includes('ตรงกับหลายแถวในชีต')), true);
    const none = buildAuditContext([...downRates, ...lh], v, { longHaulMap: false });
    eq('ลงไกล: map saved empty (false) → nothing mapped', dn(none, '70-1818', 'วาไรตี้(สมุทรสาคร)', { daopaisan_nakhonsawan: 180, ekawitat_nonthaburi: 30 }).diff, 30);
    const up = auditTrip({ direction: 'ขาขึ้น', plate: '70-1818', origin: 'กรุงเทพ', destination: 'พิษณุโลก', date: '2026-12-02', gasStationsLiters: { daopaisan_nakhonsawan: 180, ekawitat_nonthaburi: 30 } }, ctxNew);
    eq('ลงไกล: uphill trips are not given the allowance', up.flags.some(f => f.startsWith('งานลงไกล')), false);
    // Column L names the uphill queue that already holds the downhill ไพศาล: เอกวิทัศน์ only → judged by the sheet.
    const upR = { leg: undefined, downhillRecorded: true, downActual: 180, trip: { date: '2026-12-01', plate: '70-1818', driver: 'ก' }, flags: [] };
    const colL = (L) => dn(ctxNew, '70-1818', 'วาไรตี้(สมุทรสาคร)', L, { driver: 'ก', fuelFrom: 'colL', fuelRef: { date: '2026-12-01' } });
    const c1 = colL({ ekawitat_nonthaburi: 30 }), c2 = colL({ ekawitat_nonthaburi: 35 }), c3 = colL({ ekawitat_nonthaburi: 30, nissan_singburi: 40 });
    reconcileColumnL([upR, c1, c2, c3], new Set(['2026-12']));
    eq('ลงไกล + column L: เอกวิทัศน์ 30 only → ok (not "ตรวจเอง")', [c1.status, c1.expectedTotal, c1.flags.some(f => f.startsWith('ไพศาลขาล่องบันทึกไว้ที่เที่ยวขาขึ้น'))], ['ok', 30, true]);
    eq('ลงไกล + column L: เอกวิทัศน์ 35 only → over 5', [c2.status, c2.diff], ['over', 5]);
    eq('ลงไกล + column L: another pump too → still manual', c3.status, 'manual');
    // Claude review (2 Dec 2026): limit 0 (6 ล้อ not in the sheet) or a baht fill → still a manual check, never "over"/"ok".
    const c6 = dn(ctxNew, '70-6060', 'วาไรตี้(สมุทรสาคร)', { ekawitat_nonthaburi: 20 }, { driver: 'ข', fuelFrom: 'colL', fuelRef: { date: '2026-12-01' } });
    const cB = colL({ ekawitat_nonthaburi: 30 }); cB.bahtTotal = 500; cB.baht = { nissan_singburi: 500 };
    const up6 = { downhillRecorded: true, downActual: 80, trip: { date: '2026-12-01', plate: '70-6060', driver: 'ข' }, flags: [] };
    reconcileColumnL([upR, up6, c6, cB], new Set(['2026-12']));
    eq('review: column L + limit 0 → manual (not over)', c6.status, 'manual');
    eq('review: column L + a baht fill at another pump → manual (not ok)', cB.status, 'manual');
    // Codex round 2: an ambiguous map (limit 0) on a column-L trip with only the long-haul fill stays manual.
    const cA = dn(amb, '70-1818', 'วาไรตี้(สมุทรสาคร)', { ekawitat_nonthaburi: 20 }, { driver: 'ก', fuelFrom: 'colL', fuelRef: { date: '2026-12-01' } });
    reconcileColumnL([{ ...upR, flags: [] }, cA], new Set(['2026-12']));
    eq('codex r2: column L + ambiguous map (limit 0) → manual', [cA.longHaul.limit, cA.status], [0, 'manual']);
    const ctxRb = buildAuditContext([...downRates, ...lh, { ...lh[0], destinationLabel: 'เมืองสมุทรสงคราม  ,  ไทยแทนราชบุรี', variant: 'rb', row: 99, classLiters: { '10W': 35, '6W_BOX': 35, '18W': 40 } }], v);
    const abc = dn(ctxRb, '70-1818', 'ABC(ราชบุรี)', { daopaisan_nakhonsawan: 180, ekawitat_nonthaburi: 40 });
    eq('review: "ราชบุรี" alone is not a keyword (loose match), วีอาร์(ราชบุรี) / ไทยแทน are', [abc.diff, abc.flags.some(f => f.includes('ไม่อยู่ในรายการจับคู่')),
        dn(ctxRb, '70-1818', 'วีอาร์ 2 (ราชบุรี)', { daopaisan_nakhonsawan: 180, ekawitat_nonthaburi: 40 }).status,
        dn(ctxRb, '70-1818', 'ไทยแทน(ราชบุรี)', { daopaisan_nakhonsawan: 180, ekawitat_nonthaburi: 40 }).status], [40, true, 'ok', 'ok']);
    const { periodsHit } = { periodsHit: (await import('../src/periods.js')).longHaulMapClosedHit };
    eq('review: closed months re-judged by a map change = from the first set with ลงไกล rows',
        [periodsHit([{ effectiveFrom: '2026-12-01', standards: lh }, { effectiveFrom: '', standards: downRates }], { '2026-11': {}, '2026-12': {}, '2027-01': {} }),
         periodsHit([{ effectiveFrom: '', standards: downRates }], { '2026-12': {} })], [['2026-12', '2027-01'], []]);
    const second = parseRateSheet({ 'ลงไกล': [...lhRows, ['สถานที่', 'ระยะทาง', '10w / 6w พ่วง', '18w / 10wพ่วง'], ['ที่อื่น', 1, 2, 3]] });
    eq('review: a second table in the sheet → warning, not silently dropped', [second.standards.length, second.warnings.some(w => w.includes('ตารางที่สอง'))], [4, true]);
    // settings text editor
    const { map, errors } = parseLongHaulMapText('วาไรตี้ = วาไรตี้, ฐิตินัน # ตามที่เติมจริง\n\nผิดรูปแบบ\nอัมพวา = ');
    eq('ลงไกล map text: read + bad lines reported', [map, errors.length], [[{ place: 'วาไรตี้', keywords: ['วาไรตี้', 'ฐิตินัน'], note: 'ตามที่เติมจริง' }], 2]);
    eq('ลงไกล map text: default round-trips', parseLongHaulMapText(longHaulMapText(DEFAULT_LONG_HAUL_MAP)).map, normalizeLongHaulMap(DEFAULT_LONG_HAUL_MAP));
    const d = rateDiff(downRates, [...downRates, ...lh]);
    eq('ลงไกล: import preview lists the rows as added', [d.added.length, d.added[0].label, d.added[0].now['class:18W']], [4, 'เติมเพิ่มงานลงไกล กระทุ่มแบน , สมุทรสาคร , มหาชัย (เอกวิทัศน์ (นนทบุรี))', 20]);
}

console.log(fail ? `FAILED ${fail}` : 'ALL PASS');
process.exit(fail ? 1 : 0);
