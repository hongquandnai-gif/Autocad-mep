// 3D and Isometric MEP Pipe Network engine (mm): projects 3D pipe runs [x, y, z] into 2D Isometric (30° projection,
// NE/NW/SE/SW view directions) or true 3D AutoCAD Line entities, detects 3D junctions automatically (90°/45° elbows,
// tees, crosses, reducers), places isometric valve/fitting symbols, elevation tags, flow arrows, North arrow, and
// generates a true-length Bill of Materials (AutoCAD table, CSV, and live Excel workbook).
import { ROLE, TEXT_STYLE, viewTitle } from './standards.mjs';
import { xlsx } from './xlsx.mjs';

const COS30 = Math.sqrt(3) / 2;
const SIN30 = 0.5;
const r2 = (v) => Math.round(v * 100) / 100;
const r3 = (v) => Math.round(v * 1000) / 1000;

/** Supported MEP piping systems mapped to AIA/ISO layers in standards.mjs. */
export const PIPE_ISO_SYSTEMS = {
  WATER_SUPPLY: { role: 'cold_water', code: { vi: 'CL', en: 'CW' }, vi: 'Cấp nước lạnh', en: 'Cold water supply', material: 'PPR' },
  HOT_WATER: { role: 'hot_water', code: { vi: 'CN', en: 'HW' }, vi: 'Cấp nước nóng', en: 'Hot water supply', material: 'PPR' },
  DRAINAGE: { role: 'waste', code: { vi: 'TN', en: 'DR' }, vi: 'Thoát nước rửa', en: 'Waste drainage', material: 'uPVC' },
  SOIL: { role: 'soil', code: { vi: 'TX', en: 'SP' }, vi: 'Thoát nước phân', en: 'Soil drainage', material: 'uPVC' },
  FIRE: { role: 'sprinkler_pipe', code: { vi: 'CC', en: 'FP' }, vi: 'Chữa cháy', en: 'Fire protection', material: 'Thép đen/mạ kẽm' },
  CHILLER: { role: 'chiller_supply', code: { vi: 'CHWS', en: 'CHWS' }, vi: 'Nước lạnh Chiller (cấp)', en: 'Chilled water supply', material: 'Thép đen Sch40' },
  CHILLER_RETURN: { role: 'chiller_return', code: { vi: 'CHWR', en: 'CHWR' }, vi: 'Nước lạnh Chiller (hồi)', en: 'Chilled water return', material: 'Thép đen Sch40' },
  CONDENSATE: { role: 'condensate', code: { vi: 'NN', en: 'CD' }, vi: 'Thoát nước ngưng', en: 'Condensate drain', material: 'uPVC' },
};

/** Explicit valves, equipment, and fittings placeable on the network. */
export const PIPE_ISO_FITTINGS = {
  GATE_VALVE: { vi: 'Van cổng', en: 'Gate valve', tag: 'GV' },
  CHECK_VALVE: { vi: 'Van một chiều', en: 'Check valve', tag: 'CV' },
  BUTTERFLY_VALVE: { vi: 'Van bướm', en: 'Butterfly valve', tag: 'BFV' },
  BALL_VALVE: { vi: 'Van bi', en: 'Ball valve', tag: 'BV' },
  PRV: { vi: 'Van giảm áp', en: 'Pressure reducing valve', tag: 'PRV' },
  STRAINER: { vi: 'Y lọc', en: 'Y-strainer', tag: 'STR' },
  REDUCER: { vi: 'Côn thu', en: 'Reducer', tag: 'RED' },
  SPRINKLER: { vi: 'Đầu phun Sprinkler', en: 'Sprinkler head', tag: 'SPK' },
  HYDRANT: { vi: 'Họng nước chữa cháy', en: 'Fire hydrant', tag: 'FH' },
  FLOOR_DRAIN: { vi: 'Phễu thu sàn', en: 'Floor drain', tag: 'FD' },
  PUMP: { vi: 'Máy bơm', en: 'Pump', tag: 'P' },
  AIR_VENT: { vi: 'Van xả khí tự động', en: 'Automatic air vent', tag: 'AAV' },
  ALARM_VALVE: { vi: 'Van báo động', en: 'Alarm check valve', tag: 'AV' },
};

export const ISO_VIEWS = ['NE', 'NW', 'SE', 'SW'];

const AUTO_FIT_NAMES = {
  elbow90: { vi: 'Co 90°', en: '90° Elbow' },
  elbow45: { vi: 'Chếch 45°', en: '45° Elbow' },
  tee: { vi: 'Tê chia nhánh', en: 'Tee' },
  cross: { vi: 'Tứ thông (Thập)', en: 'Cross' },
  reducer: { vi: 'Côn thu đồng tâm', en: 'Reducer' },
};

const normSys = (s) => {
  const k = String(s || 'WATER_SUPPLY').toUpperCase().replace(/[\s-]+/g, '_');
  if (PIPE_ISO_SYSTEMS[k]) return k;
  const aliases = {
    CW: 'WATER_SUPPLY', COLD: 'WATER_SUPPLY', COLD_WATER: 'WATER_SUPPLY', SUPPLY: 'WATER_SUPPLY',
    HW: 'HOT_WATER', HOT: 'HOT_WATER',
    DR: 'DRAINAGE', WASTE: 'DRAINAGE', DRAIN: 'DRAINAGE',
    SP: 'SOIL', SEWER: 'SOIL',
    FP: 'FIRE', SPRINKLER: 'FIRE', PCCC: 'FIRE', FIRE_PROTECTION: 'FIRE',
    CHWS: 'CHILLER', CHW: 'CHILLER', CHILLED_WATER: 'CHILLER',
    CHWR: 'CHILLER_RETURN',
    CD: 'CONDENSATE', COND: 'CONDENSATE',
  };
  return aliases[k] ?? 'WATER_SUPPLY';
};

const normFit = (t) => {
  const k = String(t || 'GATE_VALVE').toUpperCase().replace(/[\s-]+/g, '_');
  return PIPE_ISO_FITTINGS[k] ? k : 'GATE_VALVE';
};

const p3 = (pt) => {
  if (!Array.isArray(pt) || pt.length < 2) throw new Error(`draw_pipe_isometric: invalid 3D point ${JSON.stringify(pt)}`);
  return [Number(pt[0]) || 0, Number(pt[1]) || 0, Number(pt[2] ?? 0) || 0];
};
const dist3 = (a, b) => Math.hypot(b[0] - a[0], b[1] - a[1], b[2] - a[2]);
const sub3 = (a, b) => [a[0] - b[0], a[1] - b[1], a[2] - b[2]];
const dot3 = (a, b) => a[0] * b[0] + a[1] * b[1] + a[2] * b[2];
const unit3 = (v) => {
  const L = Math.hypot(v[0], v[1], v[2]);
  return L > 1e-9 ? [v[0] / L, v[1] / L, v[2] / L] : [0, 0, 0];
};
const mid3 = (a, b) => [(a[0] + b[0]) / 2, (a[1] + b[1]) / 2, (a[2] + b[2]) / 2];

/**
 * Isometric 30° projection from 3D world coordinates [x, y, z] (mm) to 2D drawing coordinates [X, Y].
 * viewDirection rotates the horizontal XY plane in 90° steps before applying the standard 30° isometric projection:
 *   NE: +X goes up-right (+30°), +Y goes up-left (+150°), +Z goes straight up (+90°).
 *   NW, SE, SW: rotated 90° / 270° / 180° around the vertical Z axis.
 */
export function projectIso(pt3, viewDirection = 'NE', origin = [0, 0], scale = 1) {
  const [x, y, z] = p3(pt3);
  const v = String(viewDirection || 'NE').toUpperCase();
  let rx = x, ry = y;
  if (v === 'NW') { rx = y; ry = -x; }
  else if (v === 'SW') { rx = -x; ry = -y; }
  else if (v === 'SE') { rx = -y; ry = x; }
  const X = (rx - ry) * COS30 * scale + (origin[0] || 0);
  const Y = ((rx + ry) * SIN30 + z) * scale + (origin[1] || 0);
  return [r2(X), r2(Y)];
}

const fmtEl = (zMm, en) => {
  const m = (zMm / 1000).toFixed(2);
  const s = zMm > 0 ? `+${m}` : zMm === 0 ? '±0.00' : m;
  return `EL ${en ? s : s.replace('.', ',')}m`;
};

const readableAngle = (dx, dy) => {
  let a = (Math.atan2(dy, dx) * 180) / Math.PI;
  if (a > 90.5) a -= 180;
  if (a <= -89.5) a += 180;
  return r2(a);
};

const line2 = (a, b, layer, extra = {}) => ({ type: 'line', from: [r2(a[0]), r2(a[1])], to: [r2(b[0]), r2(b[1])], layer, ...extra });
const line3 = (a, b, layer, extra = {}) => ({ type: 'line', from: a.map(r2), to: b.map(r2), layer, ...extra });
const text2 = (text, at, height, layer, align = 'middle_center', rotation = 0) => ({
  type: 'text', text, at: [r2(at[0]), r2(at[1])], height: r2(height), layer, style: TEXT_STYLE, align, ...(rotation ? { rotation: r2(rotation) } : {}),
});
const text3 = (text, at, height, layer, align = 'middle_left') => ({
  type: 'text', text, at: at.map(r2), height: r2(height), layer, style: TEXT_STYLE, align,
});

/** Draw an isometric 2D symbol for a fitting/valve aligned along 2D unit direction u at point p. */
function drawIsoFitting2D(type, p, u, sz, layer, textLayer, label, hText) {
  const out = [];
  const n = [-u[1], u[0]];
  const pt = (along, perp) => [r2(p[0] + u[0] * along + n[0] * perp), r2(p[1] + u[1] * along + n[1] * perp)];
  const poly = (pts, closed = true) => ({ type: 'polyline', points: pts, closed, layer });

  if (type === 'GATE_VALVE' || type === 'BALL_VALVE' || type === 'BUTTERFLY_VALVE' || type === 'CHECK_VALVE' || type === 'PRV' || type === 'ALARM_VALVE') {
    // Bowtie valve body aligned along the pipe
    out.push(poly([pt(-sz, -sz * 0.55), pt(sz, sz * 0.55), pt(sz, -sz * 0.55), pt(-sz, sz * 0.55)], true));
    if (type === 'GATE_VALVE' || type === 'PRV') {
      // T-stem perpendicular to pipe (vertical in iso)
      const stem = [0, 1];
      const top = [r2(p[0] + stem[0] * sz * 1.25), r2(p[1] + stem[1] * sz * 1.25)];
      out.push(line2(p, top, layer));
      out.push(line2([top[0] - sz * 0.65, top[1]], [top[0] + sz * 0.65, top[1]], layer));
    } else if (type === 'BUTTERFLY_VALVE' || type === 'BALL_VALVE') {
      out.push({ type: 'circle', center: p.map(r2), radius: r2(sz * 0.35), layer });
    } else if (type === 'CHECK_VALVE' || type === 'ALARM_VALVE') {
      // Check valve flow bar on outlet side
      out.push(line2(pt(sz * 0.7, -sz * 0.7), pt(sz * 0.7, sz * 0.7), layer));
      out.push({ type: 'circle', center: pt(sz * 0.7, sz * 0.7), radius: r2(sz * 0.18), layer });
    }
  } else if (type === 'REDUCER') {
    out.push(poly([pt(-sz * 0.9, -sz * 0.6), pt(sz * 0.9, -sz * 0.3), pt(sz * 0.9, sz * 0.3), pt(-sz * 0.9, sz * 0.6)], true));
  } else if (type === 'STRAINER') {
    out.push(line2(pt(-sz, 0), pt(sz, 0), layer));
    out.push(line2(p, pt(sz * 0.6, -sz * 0.95), layer));
    out.push(line2(pt(sz * 0.35, -sz * 1.1), pt(sz * 0.85, -sz * 0.8), layer));
  } else if (type === 'SPRINKLER') {
    out.push({ type: 'circle', center: p.map(r2), radius: r2(sz * 0.45), layer });
    out.push(line2([p[0] - sz * 0.6, p[1] + sz * 0.6], [p[0] + sz * 0.6, p[1] + sz * 0.6], layer));
    out.push(line2(p, [p[0], p[1] + sz * 0.6], layer));
  } else if (type === 'HYDRANT') {
    const s = sz * 0.75;
    out.push(poly([[p[0] - s, p[1] - s], [p[0] + s, p[1] - s], [p[0] + s, p[1] + s], [p[0] - s, p[1] + s]], true));
    out.push(text2('FH', p, hText * 0.8, textLayer));
  } else if (type === 'PUMP') {
    out.push({ type: 'circle', center: p.map(r2), radius: r2(sz * 0.9), layer });
    out.push(poly([pt(-sz * 0.65, -sz * 0.5), pt(sz * 0.8, 0), pt(-sz * 0.65, sz * 0.5)], true));
  } else if (type === 'FLOOR_DRAIN') {
    const s = sz * 0.65;
    out.push(poly([[p[0] - s, p[1] - s], [p[0] + s, p[1] - s], [p[0] + s, p[1] + s], [p[0] - s, p[1] + s]], true));
    out.push({ type: 'circle', center: p.map(r2), radius: r2(s * 0.55), layer });
  } else {
    // AIR_VENT or generic
    out.push({ type: 'circle', center: p.map(r2), radius: r2(sz * 0.5), layer });
    out.push(line2(p, [p[0], p[1] + sz * 1.1], layer));
  }
  if (label) {
    out.push(text2(label, [p[0], p[1] + sz * 1.65], hText * 0.85, textLayer, 'bottom_center'));
  }
  return out;
}

/**
 * Build a complete 2D Isometric or 3D Line MEP pipe network drawing + automatic junction detection + BOM.
 */
export function pipeIsoDesign({
  pipes = [],
  fittings = [],
  mode = '2d_iso',
  view_direction = 'NE',
  origin = [0, 0],
  scale = 1,
  text_scale = 50,
  export_bom = true,
  draw_bom = true,
  title = null,
  lang = 'vi',
} = {}) {
  if (!Array.isArray(pipes) || !pipes.length) {
    throw new Error('draw_pipe_isometric: pipes must be a non-empty array of {system, dn, points: [[x,y,z], ...]}');
  }
  const en = lang === 'en';
  const view = ISO_VIEWS.includes(String(view_direction || 'NE').toUpperCase()) ? String(view_direction).toUpperCase() : 'NE';
  const is3D = mode === '3d_line';
  const sc = Number(text_scale) > 0 ? Number(text_scale) : 50;
  const hText = 2.2 * sc;
  const symSz = 2.6 * sc;
  const textLayer = ROLE.plumb_text;
  const warnings = [];

  // 1. Normalize pipe runs into straight 3D segments and compute true 3D lengths
  const segments = [];
  const pipeSummaries = [];
  pipes.forEach((raw, idx) => {
    const sys = normSys(raw.system);
    const dn = Number(raw.dn);
    if (!(dn > 0)) throw new Error(`draw_pipe_isometric: pipes[${idx}].dn must be a positive number`);
    if (!Array.isArray(raw.points) || raw.points.length < 2) {
      throw new Error(`draw_pipe_isometric: pipes[${idx}].points needs at least 2 3D points`);
    }
    const pts = raw.points.map(p3);
    const id = raw.id ?? `${PIPE_ISO_SYSTEMS[sys].code[en ? 'en' : 'vi']}-${idx + 1}`;
    const material = raw.material ?? PIPE_ISO_SYSTEMS[sys].material;
    let runLen = 0;
    for (let i = 1; i < pts.length; i++) {
      const a = pts[i - 1], b = pts[i];
      const L = dist3(a, b);
      if (L < 1e-3) continue;
      runLen += L;
      const dz = b[2] - a[2];
      const dxy = Math.hypot(b[0] - a[0], b[1] - a[1]);
      const actualSlope = dxy > 1 ? r2((Math.abs(dz) / dxy) * 100) : null;
      segments.push({
        pipeId: id, system: sys, dn, material, a, b, L,
        u: unit3(sub3(b, a)),
        slope: raw.slope ?? (actualSlope && actualSlope > 0 && actualSlope <= 15 ? actualSlope : null),
        vertical: dxy < 1 && Math.abs(dz) >= 1,
      });
    }
    pipeSummaries.push({ id, system: sys, dn, material, length_m: r3(runLen / 1000) });
  });

  if (!segments.length) throw new Error('draw_pipe_isometric: no non-zero pipe segments found');

  // 2. Spatial clustering of 3D nodes (5 mm tolerance) per system to detect junctions automatically
  const nodes = [];
  const findOrAddNode = (sys, pt) => {
    let nd = nodes.find((n) => n.system === sys && dist3(n.pt, pt) <= 5);
    if (!nd) {
      nd = { system: sys, pt: [...pt], links: [] };
      nodes.push(nd);
    }
    return nd;
  };
  segments.forEach((seg, si) => {
    const na = findOrAddNode(seg.system, seg.a);
    const nb = findOrAddNode(seg.system, seg.b);
    na.links.push({ segIdx: si, dir: seg.u, dn: seg.dn });
    nb.links.push({ segIdx: si, dir: seg.u.map((v) => -v), dn: seg.dn });
  });

  const autoFittings = [];
  for (const nd of nodes) {
    const deg = nd.links.length;
    if (deg < 2) continue;
    const dns = [...new Set(nd.links.map((l) => l.dn))].sort((a, b) => b - a);
    if (deg === 2) {
      const cosA = Math.max(-1, Math.min(1, dot3(nd.links[0].dir, nd.links[1].dir)));
      const angle = (Math.acos(cosA) * 180) / Math.PI;
      if (angle >= 165) {
        if (dns.length > 1) {
          autoFittings.push({ kind: 'reducer', system: nd.system, size: `DN${dns[0]}/DN${dns[1]}`, dn: dns[0], at: nd.pt, angle: r2(angle) });
        }
      } else if (angle >= 115) {
        autoFittings.push({ kind: 'elbow45', system: nd.system, size: dns.length > 1 ? `DN${dns[0]}/DN${dns[1]}` : `DN${dns[0]}`, dn: dns[0], at: nd.pt, angle: r2(180 - angle) });
      } else {
        autoFittings.push({ kind: 'elbow90', system: nd.system, size: dns.length > 1 ? `DN${dns[0]}/DN${dns[1]}` : `DN${dns[0]}`, dn: dns[0], at: nd.pt, angle: r2(180 - angle) });
      }
    } else if (deg === 3) {
      const size = dns.length > 1 ? `DN${dns[0]}xDN${dns[dns.length - 1]}` : `DN${dns[0]}`;
      autoFittings.push({ kind: 'tee', system: nd.system, size, dn: dns[0], at: nd.pt });
    } else {
      const size = dns.length > 1 ? `DN${dns[0]}xDN${dns[dns.length - 1]}` : `DN${dns[0]}`;
      autoFittings.push({ kind: 'cross', system: nd.system, size, dn: dns[0], at: nd.pt });
    }
  }

  // 3. Normalize explicit fittings/valves and snap their orientation to nearest segment
  const explicitFittings = (fittings || []).map((f, i) => {
    const type = normFit(f.type);
    const at = p3(f.at);
    // Find nearest segment to inherit system, dn, and axis direction if omitted
    let best = null, bestD = Infinity;
    for (const seg of segments) {
      const v = sub3(seg.b, seg.a);
      const len2 = dot3(v, v) || 1;
      const t = Math.max(0, Math.min(1, dot3(sub3(at, seg.a), v) / len2));
      const proj = [seg.a[0] + v[0] * t, seg.a[1] + v[1] * t, seg.a[2] + v[2] * t];
      const d = dist3(at, proj);
      if (d < bestD) { bestD = d; best = seg; }
    }
    const system = f.system ? normSys(f.system) : (best?.system ?? 'WATER_SUPPLY');
    const dn = Number(f.dn) || best?.dn || 50;
    const label = f.label ?? `${PIPE_ISO_FITTINGS[type].tag} DN${dn}`;
    if (bestD > 500) warnings.push(`fitting[${i}] (${type}) is ${Math.round(bestD)} mm from the nearest pipe segment`);
    return { type, system, dn, at, dir3: best?.u ?? [1, 0, 0], label };
  });

  // 4. Generate AutoCAD entities (either 2d_iso or 3d_line)
  const entities = [];
  const proj = (pt) => projectIso(pt, view, origin, scale);
  let minX = Infinity, maxX = -Infinity, minY = Infinity, maxY = -Infinity;
  const track2 = (p) => {
    if (p[0] < minX) minX = p[0];
    if (p[0] > maxX) maxX = p[0];
    if (p[1] < minY) minY = p[1];
    if (p[1] > maxY) maxY = p[1];
  };

  const usedSystems = [...new Set(segments.map((s) => s.system))];

  if (is3D) {
    // True 3D Line entities supported natively by .NET Bridge Draw.cs (U.Pt -> new Line(Point3d, Point3d))
    for (const seg of segments) {
      const layer = ROLE[PIPE_ISO_SYSTEMS[seg.system].role] ?? ROLE.cold_water;
      entities.push(line3(seg.a, seg.b, layer));
      track2(seg.a);
      track2(seg.b);
      if (seg.L >= 400) {
        const m = mid3(seg.a, seg.b);
        const lenM = (seg.L / 1000).toFixed(2);
        const slopeTxt = seg.slope ? ` i=${seg.slope}%` : '';
        entities.push(text3(`DN${seg.dn} L=${en ? lenM : lenM.replace('.', ',')}m${slopeTxt}`, [m[0], m[1], m[2] + 80], hText * 0.9, textLayer));
      }
    }
    for (const jf of autoFittings) {
      const layer = ROLE[PIPE_ISO_SYSTEMS[jf.system].role] ?? ROLE.cold_water;
      entities.push({ type: 'circle', center: jf.at.map(r2), radius: r2(Math.max(jf.dn * 0.6, 35)), layer });
    }
    for (const ef of explicitFittings) {
      const layer = ROLE[PIPE_ISO_SYSTEMS[ef.system].role] ?? ROLE.cold_water;
      entities.push({ type: 'circle', center: ef.at.map(r2), radius: r2(Math.max(ef.dn * 0.9, 60)), layer });
      entities.push(text3(ef.label, [ef.at[0], ef.at[1], ef.at[2] + 150], hText * 0.9, textLayer));
    }
  } else {
    // 2D Isometric projection (30° true iso)
    for (const seg of segments) {
      const layer = ROLE[PIPE_ISO_SYSTEMS[seg.system].role] ?? ROLE.cold_water;
      const pa = proj(seg.a), pb = proj(seg.b);
      track2(pa);
      track2(pb);
      entities.push(line2(pa, pb, layer));
      const dx = pb[0] - pa[0], dy = pb[1] - pa[1], pLen = Math.hypot(dx, dy);
      if (pLen > 1) {
        const u2 = [dx / pLen, dy / pLen];
        const n2 = [-u2[1], u2[0]];
        const pm = [(pa[0] + pb[0]) / 2, (pa[1] + pb[1]) / 2];
        // Flow direction arrow on segments long enough to read cleanly
        if (pLen >= 5 * sc) {
          const aLen = 1.8 * sc, aW = 0.7 * sc;
          const tip = [pm[0] + u2[0] * (aLen * 0.6), pm[1] + u2[1] * (aLen * 0.6)];
          const tail = [pm[0] - u2[0] * (aLen * 0.4), pm[1] - u2[1] * (aLen * 0.4)];
          entities.push(
            line2(tip, [tail[0] + n2[0] * aW, tail[1] + n2[1] * aW], layer),
            line2(tip, [tail[0] - n2[0] * aW, tail[1] - n2[1] * aW], layer),
          );
        }
        // Pipe size & true 3D length label aligned with isometric axis
        if (pLen >= 6 * sc || seg.L >= 500) {
          const lenM = (seg.L / 1000).toFixed(2);
          const slopeTxt = seg.slope ? ` i=${seg.slope}%` : '';
          const txt = `${PIPE_ISO_SYSTEMS[seg.system].code[en ? 'en' : 'vi']} DN${seg.dn} L=${en ? lenM : lenM.replace('.', ',')}m${slopeTxt}`;
          const rot = readableAngle(dx, dy);
          const off = [pm[0] + n2[0] * (2.2 * sc), pm[1] + n2[1] * (2.2 * sc)];
          entities.push(text2(txt, off, hText * 0.85, textLayer, 'middle_center', rot));
        }
      }
    }

    // Junction markers for automatically detected fittings
    for (const jf of autoFittings) {
      const layer = ROLE[PIPE_ISO_SYSTEMS[jf.system].role] ?? ROLE.cold_water;
      const p2 = proj(jf.at);
      track2(p2);
      const rad = jf.kind === 'tee' || jf.kind === 'cross' ? 1.1 * sc : 0.75 * sc;
      entities.push({ type: 'circle', center: p2, radius: r2(rad), layer });
    }

    // Explicit valves & equipment symbols
    for (const ef of explicitFittings) {
      const layer = ROLE[PIPE_ISO_SYSTEMS[ef.system].role] ?? ROLE.cold_water;
      const p2 = proj(ef.at);
      track2(p2);
      const pEnd = proj([ef.at[0] + ef.dir3[0] * 1000, ef.at[1] + ef.dir3[1] * 1000, ef.at[2] + ef.dir3[2] * 1000]);
      const dx = pEnd[0] - p2[0], dy = pEnd[1] - p2[1], d = Math.hypot(dx, dy);
      const u2 = d > 1e-6 ? [dx / d, dy / d] : [COS30, SIN30];
      entities.push(...drawIsoFitting2D(ef.type, p2, u2, symSz, layer, textLayer, ef.label, hText));
    }

    // Elevation tags at ends & vertical transitions (deduplicated by projected location)
    const tagged = [];
    for (const nd of nodes) {
      const isEnd = nd.links.length === 1;
      const hasVert = nd.links.some((l) => Math.abs(l.dir[2]) > 0.7);
      if (!isEnd && !hasVert) continue;
      const p2 = proj(nd.pt);
      if (tagged.some((t) => Math.hypot(t[0] - p2[0], t[1] - p2[1]) < 4 * sc)) continue;
      tagged.push(p2);
      const el = fmtEl(nd.pt[2], en);
      const leaderEnd = [r2(p2[0] + 3.2 * sc), r2(p2[1] - 2.4 * sc)];
      entities.push(line2(p2, leaderEnd, textLayer));
      entities.push(text2(el, [leaderEnd[0] + 0.6 * sc, leaderEnd[1]], hText * 0.78, textLayer, 'middle_left'));
    }

    // Isometric North arrow (showing +Y direction in the selected view_direction)
    const nBase = [r2(minX - 10 * sc), r2(maxY - 4 * sc)];
    const nVecRaw = [
      projectIso([0, 1000, 0], view, [0, 0], 1)[0],
      projectIso([0, 1000, 0], view, [0, 0], 1)[1],
    ];
    const nMag = Math.hypot(nVecRaw[0], nVecRaw[1]) || 1;
    const nu = [nVecRaw[0] / nMag, nVecRaw[1] / nMag];
    const nn = [-nu[1], nu[0]];
    const nLen = 10 * sc;
    const nTip = [r2(nBase[0] + nu[0] * nLen), r2(nBase[1] + nu[1] * nLen)];
    entities.push(
      line2(nBase, nTip, textLayer),
      line2(nTip, [r2(nTip[0] - nu[0] * 2.5 * sc + nn[0] * 1.1 * sc), r2(nTip[1] - nu[1] * 2.5 * sc + nn[1] * 1.1 * sc)], textLayer),
      line2(nTip, [r2(nTip[0] - nu[0] * 2.5 * sc - nn[0] * 1.1 * sc), r2(nTip[1] - nu[1] * 2.5 * sc - nn[1] * 1.1 * sc)], textLayer),
      text2(`N (${view})`, [r2(nTip[0] + nu[0] * 2.2 * sc), r2(nTip[1] + nu[1] * 2.2 * sc)], hText * 1.05, textLayer),
    );

    // Legend under the view
    let ly = minY - 12 * sc;
    const lx = minX;
    entities.push(text2(en ? 'SYSTEM LEGEND' : 'CHÚ THÍCH HỆ THỐNG ỐNG', [lx, ly], hText * 1.05, textLayer, 'middle_left'));
    ly -= 4.2 * sc;
    for (const sys of usedSystems) {
      const info = PIPE_ISO_SYSTEMS[sys];
      const layer = ROLE[info.role] ?? ROLE.cold_water;
      entities.push(line2([lx, ly], [lx + 10 * sc, ly], layer));
      entities.push(text2(`${info.code[en ? 'en' : 'vi']} - ${en ? info.en : info.vi} (${layer})`, [lx + 12 * sc, ly], hText * 0.85, textLayer, 'middle_left'));
      ly -= 3.6 * sc;
    }

    // View title
    const vt = title ?? (en ? `MEP PIPE ISOMETRIC DIAGRAM (${view})` : `SƠ ĐỒ KHÔNG GIAN HỆ THỐNG ỐNG MEP (GÓC NHÌN ${view})`);
    entities.push(...viewTitle(vt, (minX + maxX) / 2, ly - 5 * sc, sc, textLayer, lang, 4.5, false));
  }

  // 5. Compute Bill of Materials (BOM): true 3D pipe lengths + auto-detected junctions + explicit valves/fittings
  const pipeMap = new Map();
  for (const seg of segments) {
    const k = `${seg.system}|${seg.dn}|${seg.material}`;
    const cur = pipeMap.get(k) ?? { system: seg.system, dn: seg.dn, material: seg.material, length_mm: 0, segments: 0 };
    cur.length_mm += seg.L;
    cur.segments += 1;
    pipeMap.set(k, cur);
  }
  const bomPipes = [...pipeMap.values()]
    .sort((a, b) => a.system.localeCompare(b.system) || b.dn - a.dn)
    .map((p) => ({
      system: p.system,
      system_name: en ? PIPE_ISO_SYSTEMS[p.system].en : PIPE_ISO_SYSTEMS[p.system].vi,
      dn: p.dn,
      material: p.material,
      length_m: r2(p.length_mm / 1000),
      length_with_allowance_m: r2((p.length_mm / 1000) * 1.1),
      segments: p.segments,
    }));

  const autoMap = new Map();
  for (const jf of autoFittings) {
    const k = `${jf.system}|${jf.kind}|${jf.size}`;
    const cur = autoMap.get(k) ?? { system: jf.system, kind: jf.kind, size: jf.size, count: 0 };
    cur.count += 1;
    autoMap.set(k, cur);
  }
  const bomAutoFittings = [...autoMap.values()]
    .sort((a, b) => a.system.localeCompare(b.system) || a.kind.localeCompare(b.kind) || a.size.localeCompare(b.size))
    .map((f) => ({
      system: f.system,
      system_name: en ? PIPE_ISO_SYSTEMS[f.system].en : PIPE_ISO_SYSTEMS[f.system].vi,
      kind: f.kind,
      name: AUTO_FIT_NAMES[f.kind]?.[en ? 'en' : 'vi'] ?? f.kind,
      size: f.size,
      count: f.count,
    }));

  const expMap = new Map();
  for (const ef of explicitFittings) {
    const k = `${ef.system}|${ef.type}|${ef.dn}`;
    const cur = expMap.get(k) ?? { system: ef.system, type: ef.type, dn: ef.dn, count: 0 };
    cur.count += 1;
    expMap.set(k, cur);
  }
  const bomExplicitFittings = [...expMap.values()]
    .sort((a, b) => a.system.localeCompare(b.system) || a.type.localeCompare(b.type) || b.dn - a.dn)
    .map((f) => ({
      system: f.system,
      system_name: en ? PIPE_ISO_SYSTEMS[f.system].en : PIPE_ISO_SYSTEMS[f.system].vi,
      type: f.type,
      name: PIPE_ISO_FITTINGS[f.type]?.[en ? 'en' : 'vi'] ?? f.type,
      dn: f.dn,
      count: f.count,
    }));

  const totalLengthM = r2(bomPipes.reduce((s, p) => s + p.length_m, 0));
  const bom = {
    pipes: bomPipes,
    auto_fittings: bomAutoFittings,
    valves_and_fittings: bomExplicitFittings,
    total_pipe_length_m: totalLengthM,
    total_auto_fittings: autoFittings.length,
    total_valves_and_fittings: explicitFittings.length,
  };

  const result = {
    mode: is3D ? '3d_line' : '2d_iso',
    view_direction: view,
    lang,
    systems: usedSystems,
    pipes: pipeSummaries,
    segments,
    auto_fittings: autoFittings,
    explicit_fittings: explicitFittings,
    bom,
    warnings,
    entities,
    bounds: { minX: r2(minX), maxX: r2(maxX), minY: r2(minY), maxY: r2(maxY) },
  };

  // Optional AutoCAD BOM table placed beside the isometric/3D drawing
  if (export_bom && draw_bom) {
    const tbl = pipeIsoTables(result, lang)[0];
    const tx = r2(maxX + 18 * sc);
    const ty = r2(maxY);
    entities.push({
      type: 'table',
      at: [tx, ty],
      rows: tbl.rows,
      header: true,
      height: r2(2.0 * sc),
      row_height: r2(6.0 * sc),
      col_widths: tbl.widths.map((w) => r2(w * sc)),
      layer: textLayer,
      style: TEXT_STYLE,
      decimal_separator: en ? undefined : ',',
    });
  }

  return result;
}

/** BOM table for AutoCAD / CSV export. */
export function pipeIsoTables(res, lang = res.lang ?? 'vi') {
  const en = lang === 'en';
  const rows = [[en ? 'No.' : 'STT', en ? 'SYSTEM' : 'HỆ THỐNG', en ? 'ITEM' : 'VẬT TƯ / PHỤ KIỆN', en ? 'SIZE' : 'QUY CÁCH', en ? 'UNIT' : 'ĐVT', en ? 'QTY' : 'KHỐI LƯỢNG']];
  let n = 0;
  for (const p of res.bom.pipes) {
    rows.push([++n, p.system_name, `${en ? 'Pipe' : 'Ống'} ${p.material}`, `DN${p.dn}`, 'm', p.length_m]);
  }
  for (const f of res.bom.auto_fittings) {
    rows.push([++n, f.system_name, f.name, f.size, en ? 'pcs' : 'cái', f.count]);
  }
  for (const v of res.bom.valves_and_fittings) {
    rows.push([++n, v.system_name, v.name, `DN${v.dn}`, en ? 'pcs' : 'cái', v.count]);
  }
  return [{
    title: en ? 'PIPE ISOMETRIC BILL OF MATERIALS' : 'BẢNG THỐNG KÊ VẬT TƯ ỐNG & PHỤ KIỆN (ISOMETRIC)',
    widths: [10, 32, 46, 20, 12, 18],
    rows,
  }];
}

/** Live Excel (.xlsx) BOM workbook with yellow measured quantities and live allowance formulas. */
export function pipeIsoWorkbook(res, lang = res.lang ?? 'vi') {
  const en = lang === 'en';
  const tx = (v, s = 'text') => ({ v, s });
  const inp = (v) => ({ v, s: typeof v === 'number' ? 'input' : 'inputText' });
  const fm = (formula, s = 'num2') => ({ f: formula, s });

  const S1 = en ? 'Pipe BOM' : 'Thống kê vật tư';
  const rows = [
    [tx(en ? `MEP PIPE ISOMETRIC BILL OF MATERIALS (${res.mode}, ${res.view_direction})` : `BẢNG THỐNG KÊ VẬT TƯ ỐNG & PHỤ KIỆN MEP (${res.mode}, ${res.view_direction})`, 'title')],
    [tx(en ? 'Yellow cells: measured quantities & allowance factor (editable). Order quantities update automatically.' : 'Ô màu vàng: khối lượng đo thực tế 3D và hệ số hao hụt (sửa được). Khối lượng đặt hàng tự tính bằng công thức.', 'note')],
    [tx(en ? 'Pipe allowance factor' : 'Hệ số hao hụt ống', 'bold'), inp(0.1), tx('', 'text')],
    [],
    (en ? ['No.', 'SYSTEM', 'ITEM', 'SIZE', 'UNIT', 'MEASURED (3D)', 'ORDER QTY'] : ['STT', 'HỆ THỐNG', 'VẬT TƯ / PHỤ KIỆN', 'QUY CÁCH', 'ĐVT', 'ĐO THỰC TẾ 3D', 'KL DỰ TRÙ']).map((h) => tx(h, 'head')),
  ];
  let n = 0;
  const pipeStart = rows.length + 1;
  for (const p of res.bom.pipes) {
    const r = rows.length + 1;
    rows.push([++n, tx(p.system_name), tx(`${en ? 'Pipe' : 'Ống'} ${p.material}`), tx(`DN${p.dn}`), tx('m'), inp(p.length_m), fm(`F${r}*(1+$B$3)`, 'num2')]);
  }
  const pipeEnd = rows.length;
  if (pipeEnd >= pipeStart) {
    rows.push([tx('', 'bold'), tx('', 'bold'), tx(en ? 'Total pipe length' : 'Tổng chiều dài ống', 'bold'), tx(''), tx('m', 'bold'), fm(`SUM(F${pipeStart}:F${pipeEnd})`, 'boldNum'), fm(`SUM(G${pipeStart}:G${pipeEnd})`, 'boldNum')]);
  }
  const fitStart = rows.length + 1;
  for (const f of res.bom.auto_fittings) {
    const r = rows.length + 1;
    rows.push([++n, tx(f.system_name), tx(f.name), tx(f.size), tx(en ? 'pcs' : 'cái'), inp(f.count), fm(`F${r}`, 'int')]);
  }
  for (const v of res.bom.valves_and_fittings) {
    const r = rows.length + 1;
    rows.push([++n, tx(v.system_name), tx(v.name), tx(`DN${v.dn}`), tx(en ? 'pcs' : 'cái'), inp(v.count), fm(`F${r}`, 'int')]);
  }
  const fitEnd = rows.length;
  if (fitEnd >= fitStart) {
    rows.push([tx('', 'bold'), tx('', 'bold'), tx(en ? 'Total fittings & valves' : 'Tổng số phụ kiện & van', 'bold'), tx(''), tx(en ? 'pcs' : 'cái', 'bold'), fm(`SUM(F${fitStart}:F${fitEnd})`, 'boldNum'), fm(`SUM(G${fitStart}:G${fitEnd})`, 'boldNum')]);
  }
  return xlsx([{ name: S1, rows, widths: [7, 28, 36, 18, 8, 16, 16], freeze: 5 }]);
}
