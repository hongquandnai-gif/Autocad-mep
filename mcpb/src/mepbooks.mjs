// The electrical and plumbing calculations as live Excel workbooks: the inputs in yellow cells (loads, lengths, people,
// norms, fixture counts) and the rest as formulas of them (currents, breakers and cables chosen from their tables,
// voltage drops, flows, pipe sizes, tank, septic tank, quantities), so the sheets calculate again when a value changes.
import { CABLES, RATINGS } from './electrical.mjs';
import { FIXTURES, PPR } from './plumbing.mjs';
import { sref, xlsx } from './xlsx.mjs';

const inp = (v) => ({ v, s: typeof v === 'number' ? 'input' : 'inputText' });
const f = (formula, s = 'num2') => ({ f: formula, s });
const tx = (v, s = 'text') => ({ v, s });

const NOTE = {
  vi: {
    e: 'Ô màu vàng: số liệu nhập, sửa được; các ô khác là công thức, tự tính lại. Bảng tính sơ bộ: kỹ sư điện có chứng chỉ hành nghề kiểm tra, tính lại và ký xác nhận trước khi thi công.',
    p: 'Ô màu vàng: số liệu nhập, sửa được; các ô khác là công thức, tự tính lại. Bảng tính sơ bộ: kỹ sư cấp thoát nước có chứng chỉ hành nghề kiểm tra, tính lại và ký xác nhận trước khi thi công.',
  },
  en: {
    e: 'Yellow cells: inputs you may change; the others are formulas. Preliminary: a licensed electrical engineer checks, recalculates and signs it before construction.',
    p: 'Yellow cells: inputs you may change; the others are formulas. Preliminary: a licensed plumbing engineer checks, recalculates and signs it before construction.',
  },
};

/** Parameter sheet helper: rows [label, value, unit, note], refs by key. */
function params(name, title, note, en) {
  const rows = [[tx(title, 'title')], [tx(note, 'note')], [], [tx(en ? 'PARAMETER' : 'THÔNG SỐ', 'head'), tx(en ? 'VALUE' : 'GIÁ TRỊ', 'head'), tx(en ? 'UNIT' : 'ĐƠN VỊ', 'head'), tx(en ? 'NOTE' : 'GHI CHÚ', 'head')]];
  const at = {};
  return {
    rows, at,
    add(key, label, value, unit = '', n = '') {
      rows.push([tx(label), value, tx(unit), tx(n)]);
      at[key] = rows.length;
    },
    ref: (key) => sref(name, 1, at[key]),
  };
}

/** The smallest value of the list (sorted) at least x: nested IFs (works in Excel and LibreOffice without arrays). */
const ladder = (x, list, last) => list.reduceRight((acc, v) => `IF(${x}<=${v},${v},${acc})`, String(last));

// ---------------------------------------------------------------- electrical

/** The smallest breaker and cable of each kind of circuit (the defaults of the design). */
const MIN_IN = { light: 10, socket: 20, ac: 16, heater: 20, hob: 32, pump: 16 };
const MIN_S = { light: 1.5, socket: 2.5, ac: 2.5, heater: 2.5, hob: 4, pump: 2.5 };

export function electricalWorkbook(D, Q, lang = 'vi') {
  const en = lang === 'en';
  const S1 = en ? 'Parameters' : 'Thông số', S2 = en ? 'Loads' : 'Phụ tải', S3 = en ? 'Quantities' : 'Khối lượng';
  const O = D.options;
  // the codes of the design: TĐ-T, Ptt, Itt, Kđt in Vietnamese; MDB, Pd, Id, Kd in English
  const K = D.codes ?? { main: D.main.id, P: 'Ptt', I: 'Itt', kdt: 'Kđt' };
  const p = params(S1, en ? 'ELECTRICAL CALCULATION - PARAMETERS' : 'BẢNG TÍNH ĐIỆN - THÔNG SỐ', NOTE[lang]?.e ?? NOTE.vi.e, en);
  p.add('U', en ? 'Voltage U' : 'Điện áp U', inp(O.voltage), 'V', en ? '1 phase' : '1 pha');
  p.add('cos', 'cos φ', inp(O.cosphi));
  p.add('rho', en ? 'Copper resistivity ρ' : 'Điện trở suất đồng ρ', inp(O.rho), 'Ω mm²/m');
  for (const [k, vi, enl] of [['light', 'Knc (Ks) chiếu sáng', 'Knc (Ks) lighting'], ['socket', 'Knc (Ks) ổ cắm', 'Knc (Ks) sockets'], ['ac', 'Knc (Ks) điều hòa', 'Knc (Ks) air conditioners'], ['heater', 'Knc (Ks) bình nóng lạnh', 'Knc (Ks) water heaters'], ['hob', 'Knc (Ks) bếp', 'Knc (Ks) hob'], ['pump', 'Knc (Ks) bơm', 'Knc (Ks) pump']]) {
    p.add(`ks_${k}`, en ? enl : vi, inp(O.ks[k] ?? 1), '', 'TCVN 9206:2012');
  }
  p.add('kdt', en ? `${K.kdt} diversity between the floor boards` : `${K.kdt} giữa các tủ tầng`, inp(O.kdt), '', 'TCVN 9206:2012');
  p.add('du', en ? 'Allowed voltage drop ΔU' : 'Sụt áp cho phép ΔU', inp(O.du_max ?? 5), '%', 'TCVN 9207:2012 (≤ 5%)');
  p.add('allow', en ? 'Cable allowance' : 'Hệ số hao hụt dây', inp(0.1));
  p.rows.push([], [tx(en ? 'CABLE Cu/PVC (mm²)' : 'DÂY Cu/PVC (mm²)', 'head'), tx('Iz (A)', 'head')]);
  const cab = {};
  for (const [S, iz] of CABLES) {
    p.rows.push([inp(S), inp(iz)]);
    cab[S] = p.rows.length;
  }
  const cs = CABLES.map(([S]) => S);
  const iz = (S) => sref(S1, 1, cab[S]), sv = (S) => sref(S1, 0, cab[S]);
  // smallest cable S >= Smin with Iz >= In
  const cableF = (In, Smin) => cs.reduceRight((acc, S) => `IF(AND(${sv(S)}>=${Smin},${iz(S)}>=${In}),${sv(S)},${acc})`, '"?"');
  const sheets = [{ name: S1, rows: p.rows, widths: [44, 14, 12, 30] }];

  // ---- loads
  const H = en ? ['BOARD', 'CIRCUIT', 'FEEDS', 'P (W)', 'Ks', `${K.P} (W)`, `${K.I} (A)`, 'In min (A)', 'In (A)', 'BREAKER', 'S min (mm²)', 'S (mm²)', 'L (m)', 'ΔU (%)', 'CHECK']
    : ['TỦ', 'MẠCH', 'PHỤ TẢI', 'P (W)', 'Ks', `${K.P} (W)`, `${K.I} (A)`, 'In min (A)', 'In (A)', 'THIẾT BỊ', 'S min (mm²)', 'S (mm²)', 'L (m)', 'ΔU (%)', 'KIỂM TRA'];
  const rows = [[tx(en ? 'LOADS, BREAKERS AND CABLES' : 'BẢNG TÍNH PHỤ TẢI, CHỌN THIẾT BỊ BẢO VỆ VÀ DÂY DẪN', 'title')], [tx(NOTE[lang]?.e ?? NOTE.vi.e, 'note')], [], H.map((h) => tx(h, 'head'))];
  const U = p.ref('U'), COS = p.ref('cos'), RHO = p.ref('rho'), DU = p.ref('du');
  const OK = en ? 'OK' : 'ĐẠT', NO = en ? 'FAILS' : 'KHÔNG ĐẠT';
  const boardRows = [];
  for (const B of D.boards) {
    const first = rows.length + 1;
    for (const C of B.circuits) {
      const r = rows.length + 1;
      const share = C.kind === 'light' || C.kind === 'socket' ? `*E${r}` : '';
      rows.push([tx(B.id), tx(C.id), tx(`${C.name}: ${C.rooms.join(', ')}`), inp(C.P), f(p.ref(`ks_${C.kind}`)), f(`D${r}*E${r}`, 'num2'),
        f(`D${r}${share}/(${U}*${COS})`), inp(MIN_IN[C.kind] ?? 10), f(ladder(`MAX(G${r},H${r})`, RATINGS, 100), 'int'),
        inp(C.breaker.replace(/ \d+A$/, '')), inp(MIN_S[C.kind] ?? 1.5), f(cableF(`I${r}`, `K${r}`)), inp(C.length),
        f(`2*M${r}*G${r}*${RHO}/L${r}/${U}*100`), f(`IF(N${r}<=${DU},"${OK}","${NO}")`, 'text')]);
    }
    const last = rows.length;
    const r = rows.length + 1;
    rows.push([tx(B.id, 'bold'), tx(en ? 'TOTAL' : 'TỔNG', 'bold'), tx(en ? `${B.floors.join(', ')}; feeder from ${D.main.id}` : `${B.floors.join(', ')}; cáp cấp từ ${D.main.id}`, 'bold'),
      f(`SUM(D${first}:D${last})`, 'boldNum'), tx(''), f(`SUM(F${first}:F${last})`, 'boldNum'), f(`F${r}/(${U}*${COS})`, 'boldNum'), inp(32),
      f(ladder(`MAX(G${r},H${r})`, RATINGS, 100), 'int'), inp('MCB 2P'), inp(6), f(cableF(`I${r}`, `K${r}`)), inp(B.feeder_length),
      f(`2*M${r}*G${r}*${RHO}/L${r}/${U}*100`), f(`IF(N${r}<=${DU},"${OK}","${NO}")`, 'text')]);
    boardRows.push(r);
  }
  const rm = rows.length + 1;
  rows.push([tx(D.main.id, 'bold'), tx(en ? 'MAIN' : 'TỔNG', 'bold'), tx(en ? `all floor boards x ${K.kdt}` : `các tủ tầng x ${K.kdt}`, 'bold'), f(boardRows.map((r) => `D${r}`).join('+'), 'boldNum'),
    f(p.ref('kdt')), f(`E${rm}*(${boardRows.map((r) => `F${r}`).join('+')})`, 'boldNum'), f(`F${rm}/(${U}*${COS})`, 'boldNum'), inp(63),
    f(ladder(`MAX(G${rm},H${rm})`, RATINGS, 100), 'int'), inp('MCB 2P'), inp(16), f(cableF(`I${rm}`, `K${rm}`)), inp(15), f(`2*M${rm}*G${rm}*${RHO}/L${rm}/${U}*100`), f(`IF(N${rm}<=${DU},"${OK}","${NO}")`, 'text')]);
  rows.push([], [tx(en ? `In: smallest rating ≥ ${K.I} and In min; S: smallest cable with Icp (Iz) ≥ In and ≥ S min; ΔU ≤ ${O.du_max ?? 5}% (TCVN 9207:2012). Earthing R ≤ 4 Ω / lightning R ≤ 10 Ω (TCVN 9385:2012).`
    : `In: cỡ nhỏ nhất ≥ Itt và In min; S: tiết diện nhỏ nhất có Icp (Iz) ≥ In và ≥ S min; sụt áp ΔU ≤ ${O.du_max ?? 5}% (TCVN 9207:2012). Tiếp địa an toàn R ≤ 4 Ω, chống sét R ≤ 10 Ω (TCVN 9385:2012).`, 'note')]);
  const lastLoad = rm;
  sheets.push({ name: S2, rows, widths: [9, 9, 52, 10, 7, 10, 9, 10, 8, 16, 10, 9, 9, 9, 12], freeze: 5 });

  // ---- quantities: devices (from the drawing), breakers and cables (from the loads)
  const q = [[tx(en ? 'BILL OF QUANTITIES - ELECTRICAL' : 'BẢNG KHỐI LƯỢNG VẬT TƯ ĐIỆN', 'title')], [tx(NOTE[lang]?.e ?? NOTE.vi.e, 'note')], [],
    [tx(en ? 'No.' : 'STT', 'head'), tx(en ? 'ITEM' : 'HẠNG MỤC', 'head'), tx(en ? 'UNIT' : 'ĐƠN VỊ', 'head'), tx(en ? 'QUANTITY' : 'KHỐI LƯỢNG', 'head'), tx(en ? 'MADE UP OF' : 'DIỄN GIẢI', 'head')]];
  const L2 = (c) => `'${S2}'!$${c}$5:$${c}$${lastLoad}`;
  let n = 0;
  for (const r of Q.rows) {
    if (r.head) {
      q.push([tx('', 'section'), tx(r.item, 'section'), tx('', 'section'), tx('', 'section'), tx('', 'section')]);
      continue;
    }
    const m = /Cu\/PVC (\d+(?:,\d+)?)x(\d+(?:,\d+)?)\+E/.exec(r.item);
    let cell = inp(r.q);
    if (m && /^(Dây|Cable)/.test(r.item)) cell = f(`SUMIF(${L2('L')},${m[2].replace(',', '.')},${L2('M')})*(1+${p.ref('allow')})`);
    else if (/^(Ống luồn|PVC conduit)/.test(r.item)) cell = f(`SUM(${L2('M')})*(1+${p.ref('allow')})`);
    else {
      const b = /^(MCB|RCBO) (\dP)(?: 30mA)? (\d+)A$/.exec(r.item);
      if (b) cell = f(`COUNTIFS(${L2('J')},"${r.item.replace(/ \d+A$/, '')}",${L2('I')},${b[3]})${r.plus ? `+${r.plus}` : ''}`, 'int');
    }
    q.push([++n, tx(r.item), tx(r.unit), cell, tx(r.how ?? '')]);
  }
  sheets.push({ name: S3, rows: q, widths: [6, 60, 10, 14, 40], freeze: 5 });
  return xlsx(sheets);
}

// ---------------------------------------------------------------- plumbing

export function plumbingWorkbook(D, Q, lang = 'vi') {
  const en = lang === 'en';
  const S1 = en ? 'Parameters' : 'Thông số', S2 = en ? 'Supply' : 'Cấp nước', S3 = en ? 'Drainage' : 'Thoát nước', S4 = en ? 'Septic tank' : 'Bể tự hoại', S5 = en ? 'Quantities' : 'Khối lượng';
  const O = D.options, C = D.calc;
  const note = NOTE[lang]?.p ?? NOTE.vi.p;
  const p = params(S1, en ? 'PLUMBING CALCULATION - PARAMETERS' : 'BẢNG TÍNH CẤP THOÁT NƯỚC - THÔNG SỐ', note, en);
  p.add('N', en ? 'People' : 'Số người sử dụng', inp(O.people), en ? 'people' : 'người');
  p.add('q', en ? 'Daily norm q' : 'Tiêu chuẩn dùng nước q', inp(O.q_day), en ? 'l/person/day' : 'l/ng.ngđ', 'TCVN 4513:1988');
  p.add('a', 'a', inp(C.a), '', en ? 'TCVN 4513 table 9, by the daily norm (100: 2.2; 150: 2.15; 200: 2.14; 250: 2.05; 300: 2)' : 'TCVN 4513 bảng 9, theo tiêu chuẩn dùng nước (100: 2,2; 150: 2,15; 200: 2,14; 250: 2,05; 300: 2)');
  p.add('K', 'K', inp(C.K), '', en ? 'TCVN 4513 table 10, by N (to 300: 0.002; to 500: 0.003)' : 'TCVN 4513 bảng 10, theo N (đến 300: 0,002; đến 500: 0,003)');
  p.add('v', en ? 'Design velocity limit v (sizing)' : 'Vận tốc thiết kế chọn ống v', inp(O.v_max), 'm/s', 'TCVN 4513:1988');
  p.add('vMain', en ? 'Max velocity in main/riser' : 'Vận tốc tối đa trục chính', inp(O.v_main_max ?? 2.5), 'm/s', 'TCVN 4513:1988 (≤ 2,5 m/s)');
  p.add('vBranch', en ? 'Max velocity in branch' : 'Vận tốc tối đa ống nhánh', inp(O.v_branch_max ?? 1.5), 'm/s', 'TCVN 4513:1988 (≤ 1,5 m/s)');
  p.add('tank', en ? 'Roof tank' : 'Bồn mái', inp(O.tank), 'l');
  p.add('tankLevel', en ? 'Tank bottom level' : 'Cao độ đáy bồn', inp(C.tankBottom), 'm');
  p.add('showerLevel', en ? 'Highest shower rose level' : 'Cao độ vòi sen cao nhất', inp(C.showerLevel ?? 0), 'm');
  p.add('minHead', en ? 'Least free head at a shower' : 'Áp lực tự do tối thiểu tại vòi sen', inp(O.head_min), 'm', 'TCVN 4513:1988');
  p.add('goodHead', en ? 'Head a shower and a water heater work well with' : 'Cột áp để sen, bình nóng lạnh hoạt động tốt', inp(O.head_comfort), 'm');
  p.add('rk', en ? 'Rain factor K' : 'Hệ số K (thoát mưa)', inp(O.rain_k), '', 'TCVN 4474:1987');
  p.add('q5', en ? 'Rain intensity q5 (5 minutes)' : 'Cường độ mưa q5 (5 phút)', inp(O.rain_q5), 'l/s.ha', en ? 'by the site' : 'lấy theo địa phương');
  p.add('rainPipe', en ? `Capacity of a D${O.pipes.rain} roof drain` : `Khả năng thoát của phễu D${O.pipes.rain}`, inp(O.rain_pipe), 'l/s');
  p.add('extArea', en ? 'External catchment area F_ext' : 'Diện tích lưu vực thoát mưa ngoài nhà F', inp(C.external?.site_area_m2 ?? C.roofArea), 'm²', 'TCVN 7957:2023');
  p.add('extPsi', en ? 'Surface runoff coefficient ψ' : 'Hệ số dòng chảy mặt ψ', inp(C.external?.psi ?? O.ext_runoff_psi ?? 0.85), '', 'TCVN 7957:2023 (0,2–0,95)');
  p.add('extDn', en ? 'External storm pipe DN' : 'Đường kính cống thoát mưa ngoài nhà DN', inp(C.external?.storm?.dn ?? O.ext_storm_dn ?? 200), 'mm', 'TCVN 7957:2023');
  p.add('extN', en ? 'Manning roughness n' : 'Hệ số nhám Manning n', inp(O.ext_manning_n ?? 0.013), '', 'TCVN 7957:2023');
  p.add('extVmin', en ? 'Min self-cleansing velocity v_min' : 'Vận tốc tự làm sạch tối thiểu v_min', inp(O.ext_v_min ?? 0.7), 'm/s', 'TCVN 7957:2023');
  p.add('extVmax', en ? 'Max non-scour velocity v_max' : 'Vận tốc tối đa không xói lở v_max', inp(O.ext_v_max ?? 4.0), 'm/s', 'TCVN 7957:2023');
  p.add('t', en ? 'Septic tank: days of wastewater t' : 'Bể tự hoại: số ngày lưu nước t', inp(1), en ? 'day' : 'ngày');
  p.add('as', en ? 'Sludge a' : 'Lượng cặn a', inp(0.5), en ? 'l/person/day' : 'l/ng.ngđ');
  p.add('T', en ? 'Desludging period T' : 'Thời gian hút cặn T', inp(365), en ? 'days' : 'ngày');
  p.add('W1', en ? 'Moisture of fresh sludge W1' : 'Độ ẩm cặn tươi W1', inp(95), '%');
  p.add('W2', en ? 'Moisture of digested sludge W2' : 'Độ ẩm cặn đã lên men W2', inp(90), '%');
  p.add('Vmin', en ? 'Minimum useful volume' : 'Dung tích hữu ích tối thiểu', inp(O.septic_min), 'm³');
  p.add('H', en ? 'Water depth' : 'Chiều sâu nước', inp(1.2), 'm');
  p.add('B', en ? 'Inside width' : 'Chiều rộng lòng bể', inp(1.2), 'm');
  p.add('allow', en ? 'Pipe allowance' : 'Hệ số hao hụt ống', inp(0.1));
  p.rows.push([], [tx(en ? 'PPR PN10 OUTSIDE D (mm)' : 'ỐNG PPR PN10 D NGOÀI (mm)', 'head'), tx(en ? 'INSIDE (mm)' : 'ĐƯỜNG KÍNH TRONG (mm)', 'head')]);
  const ppr = {};
  for (const [d, di] of PPR) {
    p.rows.push([inp(d), inp(di)]);
    ppr[d] = p.rows.length;
  }
  const P_ = p.ref;
  const sheets = [{ name: S1, rows: p.rows, widths: [46, 14, 12, 38] }];

  // ---- supply
  const rows = [[tx(en ? 'WATER SUPPLY (TCVN 4513:1988)' : 'TÍNH TOÁN CẤP NƯỚC (TCVN 4513:1988)', 'title')], [tx(note, 'note')], [],
    [tx(en ? 'FIXTURE' : 'THIẾT BỊ', 'head'), tx(en ? 'COUNT' : 'SỐ LƯỢNG', 'head'), tx(en ? 'EQUIV. N' : 'ĐƯƠNG LƯỢNG N', 'head'), tx('q0 (l/s)', 'head'), tx('ΣN', 'head'), tx('Σq0 (l/s)', 'head')]];
  const fx = D.floors.flatMap((F) => F.fixtures);
  const first = rows.length + 1;
  const countRow = {};
  for (const kind of Object.keys(FIXTURES)) {
    const r = rows.length + 1;
    rows.push([tx(en ? FIXTURES[kind].en : FIXTURES[kind].vi), inp(fx.filter((x) => x.kind === kind).length), inp(FIXTURES[kind].N), inp(FIXTURES[kind].q), f(`B${r}*C${r}`), f(`B${r}*D${r}`, 'num3')]);
    countRow[kind] = r;
  }
  const last = rows.length;
  const rN = rows.length + 1;
  rows.push([tx(en ? 'Total' : 'Tổng', 'bold'), '', '', '', f(`SUM(E${first}:E${last})`, 'boldNum'), f(`SUM(F${first}:F${last})`, 'boldNum')]);
  rows.push([]);
  const res = (label, formula, unit = '', s = 'num2') => {
    rows.push([tx(label), f(formula, s), tx(unit)]);
    return rows.length;
  };
  const rq = res('q = MIN(0,2 · N^(1/a) + K · N; Σq0)', `MIN(0.2*E${rN}^(1/${P_('a')})+${P_('K')}*E${rN},F${rN})`, 'l/s', 'num3');
  const rd = res(en ? 'Inside diameter needed d = √(4 q / π v)' : 'Đường kính trong cần d = √(4 q / π v)', `SQRT(4*B${rq}/1000/(PI()*${P_('v')}))*1000`, 'mm');
  const pprSel = PPR.reduceRight((acc, [d]) => `IF(${sref(S1, 1, ppr[d])}>=B${rd},${sref(S1, 0, ppr[d])},${acc})`, '"> D63"');
  const pprDiSel = PPR.reduceRight((acc, [d]) => `IF(${sref(S1, 1, ppr[d])}>=B${rd},${sref(S1, 1, ppr[d])},${acc})`, `${sref(S1, 1, ppr[63])}`);
  res(en ? 'Riser PPR chosen (outside D)' : 'Ống đứng cấp nước chọn PPR D', pprSel, 'mm', 'int');
  const rdi = res(en ? 'Chosen riser inside diameter di' : 'Đường kính trong ống đứng chọn di', pprDiSel, 'mm');
  const rv = res(en ? 'Actual riser velocity v = 4 q / (π di²)' : 'Vận tốc thực tế trong trục đứng v', `4*B${rq}/1000/(PI()*(B${rdi}/1000)^2)`, 'm/s');
  rows.push([tx(en ? 'Velocity check (TCVN 4513:1988)' : 'Kiểm tra vận tốc trục chính (TCVN 4513:1988)'), f(`IF(B${rv}<=${P_('vMain')},"${en ? 'OK' : 'ĐẠT'}","${en ? 'FAILS' : 'KHÔNG ĐẠT'}")`, 'text')]);
  const rQd = res(en ? 'Daily demand Q = N q / 1000' : 'Lưu lượng ngày Q = N q / 1000', `${P_('N')}*${P_('q')}/1000`, en ? 'm³/day' : 'm³/ngđ');
  rows.push([tx(en ? 'Tank holds a day' : 'Bồn đủ 1 ngày dùng'), f(`IF(${P_('tank')}/1000>=B${rQd},"${en ? 'OK' : 'ĐẠT'}","${en ? 'FAILS' : 'KHÔNG ĐẠT'}")`, 'text')]);
  const rh = res(en ? 'Head at the highest shower' : 'Cột áp tại vòi sen cao nhất', `${P_('tankLevel')}-${P_('showerLevel')}`, 'm');
  rows.push([tx(en ? 'Head check' : 'Kiểm tra cột áp'), f(`IF(B${rh}<${P_('minHead')},"${en ? 'FAILS: BOOSTER PUMP NEEDED' : 'KHÔNG ĐẠT: PHẢI CÓ BƠM TĂNG ÁP'}",IF(B${rh}<${P_('goodHead')},"${en ? 'OVER THE MINIMUM; BOOSTER PUMP ADVISED' : 'ĐẠT TỐI THIỂU; NÊN LẮP BƠM TĂNG ÁP'}","${en ? 'OK' : 'ĐẠT'}"))`, 'text')]);
  sheets.push({ name: S2, rows, widths: [48, 14, 14, 12, 12, 12] });

  // ---- drainage and rainwater (internal TCVN 4474:1987 + external TCVN 7957:2023 & QCVN 07-2:2023/BXD)
  const r3 = [[tx(en ? 'DRAINAGE AND RAINWATER (TCVN 4474:1987, TCVN 7957:2023, QCVN 07-2:2023/BXD)' : 'TÍNH TOÁN THOÁT NƯỚC (TCVN 4474:1987, TCVN 7957:2023, QCVN 07-2:2023/BXD)', 'title')], [tx(note, 'note')], []];
  const row3 = (label, cell, unit = '') => {
    r3.push([tx(label), cell, tx(unit)]);
    return r3.length;
  };
  const qc = row3(en ? 'Supply flow qc (from the supply sheet)' : 'Lưu lượng cấp qc (bảng cấp nước)', f(`'${S2}'!B${rq}`, 'num3'), 'l/s');
  const q0 = row3(en ? 'Largest fixture discharge q0 max (WC)' : 'Lưu lượng xả lớn nhất q0 max (bồn cầu)', inp(1.6), 'l/s');
  row3(en ? 'Design flow q = qc + q0 max' : 'Lưu lượng tính toán q = qc + q0 max', f(`B${qc}+B${q0}`, 'num3'), 'l/s');
  row3(en ? `Soil stack D${O.pipes.soil}, waste stack D${O.pipes.waste_stack}` : `Ống đứng thoát xí D${O.pipes.soil}, thoát rửa D${O.pipes.waste_stack}`, inp(`D${O.pipes.soil} / D${O.pipes.waste_stack}`));
  r3.push([]);
  const F = row3(en ? 'Roof area F' : 'Diện tích mái thu nước F', inp(C.roofArea), 'm²');
  const nP = row3(en ? 'Downpipes' : 'Số ống đứng thoát mưa', inp(C.nDown || 1));
  const qr = row3(en ? 'q a downpipe = K x F / n x q5 / 10000' : 'q mỗi ống = K x F / n x q5 / 10000', f(`${P_('rk')}*B${F}/B${nP}*${P_('q5')}/10000`, 'num3'), 'l/s');
  r3.push([tx(en ? 'Check' : 'Kiểm tra'), f(`IF(B${qr}<=${P_('rainPipe')},"${en ? 'OK' : 'ĐẠT'}","${en ? 'MORE DOWNPIPES' : 'THÊM ỐNG ĐỨNG'}")`, 'text')]);
  r3.push([], [tx(en ? 'EXTERNAL NETWORK (TCVN 7957:2023 & QCVN 07-2:2023/BXD)' : 'MẠNG LƯỚI THOÁT NƯỚC NGOÀI NHÀ (TCVN 7957:2023 & QCVN 07-2:2023/BXD)', 'head'), tx('', 'head'), tx('', 'head')]);
  const rQext = row3(en ? 'External storm flow Q = ψ · F_ext · q5 / 10000' : 'Lưu lượng nước mưa ngoài nhà Q = ψ · F · q5 / 10000', f(`${P_('extPsi')}*${P_('extArea')}*${P_('q5')}/10000`, 'num3'), 'l/s');
  const rImin = row3(en ? 'Minimum slope i_min = 1 / DN' : 'Độ dốc tối thiểu cống i_min = 1 / DN', f(`1/${P_('extDn')}`, 'num3'), 'm/m');
  const rVext = row3(en ? 'Full-pipe Manning velocity v = (1/n)·(D/4)^(2/3)·√i' : 'Vận tốc chảy đầy Manning v = (1/n)·(D/4)^(2/3)·√i', f(`(1/${P_('extN')})*((${P_('extDn')}/1000)/4)^(2/3)*SQRT(B${rImin})`, 'num2'), 'm/s');
  const rQcap = row3(en ? 'Full-pipe capacity Q_cap = A · v · 1000' : 'Khả năng thoát đầy cống Q_cap = A · v · 1000', f(`PI()*(${P_('extDn')}/1000)^2/4*B${rVext}*1000`, 'num2'), 'l/s');
  r3.push([tx(en ? 'Velocity check (0.7 ≤ v ≤ 4.0 m/s)' : 'Kiểm tra vận tốc cống (0,7 ≤ v ≤ 4,0 m/s)'), f(`IF(AND(B${rVext}>=${P_('extVmin')},B${rVext}<=${P_('extVmax')}),"${en ? 'OK' : 'ĐẠT'}","${en ? 'FAILS' : 'KHÔNG ĐẠT'}")`, 'text')]);
  r3.push([tx(en ? 'Capacity check (Q ≤ Q_cap)' : 'Kiểm tra khả năng thoát (Q ≤ Q_cap)'), f(`IF(B${rQext}<=B${rQcap},"${en ? 'OK' : 'ĐẠT'}","${en ? 'INCREASE DN' : 'TĂNG ĐƯỜNG KÍNH CỐNG'}")`, 'text')]);
  row3(en ? 'Max manhole spacing (QCVN 07-2:2023/BXD)' : 'Khoảng cách giếng thăm tối đa (QCVN 07-2:2023/BXD)', f(`IF(${P_('extDn')}<=150,35,IF(${P_('extDn')}<=400,50,IF(${P_('extDn')}<=600,75,100)))`, 'int'), 'm');
  sheets.push({ name: S3, rows: r3, widths: [56, 16, 10] });

  // ---- septic tank
  const r4 = [[tx(en ? 'SEPTIC TANK' : 'TÍNH TOÁN BỂ TỰ HOẠI', 'title')], [tx(note, 'note')], []];
  const row4 = (label, cell, unit = '') => {
    r4.push([tx(label), cell, tx(unit)]);
    return r4.length;
  };
  const wn = row4(en ? 'Wn = N q t / 1000' : 'Wn = N q t / 1000', f(`${P_('N')}*${P_('q')}*${P_('t')}/1000`, 'num3'), 'm³');
  const wc = row4(en ? 'Wc = a T (100 - W1) 0,7 1,2 N / ((100 - W2) 1000)' : 'Wc = a T (100 - W1) 0,7 1,2 N / ((100 - W2) 1000)', f(`${P_('as')}*${P_('T')}*(100-${P_('W1')})*0.7*1.2*${P_('N')}/((100-${P_('W2')})*1000)`, 'num3'), 'm³');
  const w = row4('W = Wn + Wc', f(`B${wn}+B${wc}`, 'num3'), 'm³');
  const v = row4(en ? 'V chosen = max(W rounded up to 0,5; V min)' : 'V chọn = max(W làm tròn lên 0,5; V tối thiểu)', f(`MAX(CEILING(B${w},0.5),${P_('Vmin')})`), 'm³');
  row4(en ? 'Inside length L = V / (B H)' : 'Chiều dài lòng bể L = V / (B H)', f(`CEILING(B${v}/(${P_('B')}*${P_('H')}),0.1)`), 'm');
  sheets.push({ name: S4, rows: r4, widths: [56, 14, 10] });

  // ---- quantities: pipes from the drawing (yellow) with the allowance, fixtures from the supply sheet
  const q = [[tx(en ? 'BILL OF QUANTITIES - PLUMBING' : 'BẢNG KHỐI LƯỢNG VẬT TƯ CẤP THOÁT NƯỚC', 'title')], [tx(note, 'note')], [],
    [tx(en ? 'No.' : 'STT', 'head'), tx(en ? 'ITEM' : 'HẠNG MỤC', 'head'), tx(en ? 'UNIT' : 'ĐƠN VỊ', 'head'), tx(en ? 'MEASURED' : 'ĐO TRÊN BẢN VẼ', 'head'), tx(en ? 'QUANTITY' : 'KHỐI LƯỢNG', 'head')]];
  let n = 0;
  for (const r of Q.rows) {
    if (r.head) {
      q.push([tx('', 'section'), tx(r.item, 'section'), tx('', 'section'), tx('', 'section'), tx('', 'section')]);
      continue;
    }
    const rr = q.length + 1;
    // the length measured on the drawing (before the allowance)
    const measured = r.m ?? null;
    if (measured !== null) {
      q.push([++n, tx(r.item), tx(r.unit), inp(measured), f(`D${rr}*(1+${P_('allow')})`)]);
      continue;
    }
    const kind = Object.keys(FIXTURES).find((k) => r.item === FIXTURES[k].vi || r.item === FIXTURES[k].en);
    q.push([++n, tx(r.item), tx(r.unit), tx(''), kind ? f(`'${S2}'!B${countRow[kind]}`, 'int') : inp(r.q)]);
  }
  sheets.push({ name: S5, rows: q, widths: [6, 60, 10, 16, 14], freeze: 5 });
  return xlsx(sheets);
}
