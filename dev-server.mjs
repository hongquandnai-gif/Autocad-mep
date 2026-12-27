import http from 'node:http';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { fireCalc, fireCalcWorkbook } from './mcpb/src/fire.mjs';
import { externalDrainageCalc } from './mcpb/src/plumbing.mjs';
import { pipeIsoDesign, pipeIsoWorkbook } from './mcpb/src/pipeiso.mjs';
import { CATEGORIES, COMMAND_DOCS } from './web-command-docs.mjs';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const PORT = Number(process.env.PORT || 3000);
const MANIFEST_PATH = path.join(__dirname, 'mcpb', 'manifest.json');

const SAMPLE_ISO_PIPES = [
  { id: 'TRUC-CC', points: [[0, 0, 0], [0, 0, 3200]], dn: 100, system: 'FIRE' },
  { id: 'ONG-CHINH', points: [[0, 0, 3200], [6000, 0, 3200]], dn: 80, system: 'FIRE' },
  { id: 'NHANH-1', points: [[3000, 0, 3200], [3000, 4000, 3200]], dn: 50, system: 'FIRE' },
  { id: 'NHANH-2', points: [[6000, 0, 3200], [6000, 4000, 3200], [6000, 4000, 2700]], dn: 50, system: 'FIRE' },
];
const SAMPLE_ISO_FITTINGS = [
  { at: [0, 0, 1400], type: 'GATE_VALVE', dn: 100, system: 'FIRE' },
  { at: [3000, 2000, 3200], type: 'BUTTERFLY_VALVE', dn: 50, system: 'FIRE' },
  { at: [6000, 4000, 2700], type: 'SPRINKLER', dn: 25, system: 'FIRE' },
];

function getCommandsPayload() {
  const manifest = JSON.parse(fs.readFileSync(MANIFEST_PATH, 'utf8'));
  const catOrder = new Map(CATEGORIES.map((c, i) => [c.id, i]));
  const catMap = new Map(CATEGORIES.map((c) => [c.id, c]));
  const commands = (manifest.tools || []).map((t) => {
    const doc = COMMAND_DOCS[t.name] || {};
    const cat = doc.cat || 'core';
    const catInfo = catMap.get(cat) || { vi: 'Khác', en: 'Other' };
    return {
      name: t.name,
      cat,
      cat_vi: catInfo.vi,
      cat_en: catInfo.en,
      upgraded: Boolean(doc.upgraded),
      std: doc.std || '',
      vi: doc.vi || t.description || '',
      en: doc.en || t.description || '',
      sample_vi: doc.sampleVi || '',
      sample_en: doc.sampleEn || '',
    };
  }).sort((a, b) => (catOrder.get(a.cat) ?? 99) - (catOrder.get(b.cat) ?? 99));

  return {
    name: manifest.display_name || 'AutoCAD MCP',
    version: manifest.version || '1.10.0',
    total: commands.length,
    categories: CATEGORIES.map((c) => ({
      ...c,
      count: c.id === 'all' ? commands.length : commands.filter((x) => x.cat === c.id).length,
    })),
    commands,
  };
}

function readJsonBody(req) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let size = 0;
    req.on('data', (c) => {
      size += c.length;
      if (size > 1_000_000) {
        reject(new Error('Request body too large'));
        req.destroy();
        return;
      }
      chunks.push(c);
    });
    req.on('end', () => {
      try {
        const raw = Buffer.concat(chunks).toString('utf8').trim();
        resolve(raw ? JSON.parse(raw) : {});
      } catch (err) {
        reject(err);
      }
    });
    req.on('error', reject);
  });
}

function sendJson(res, status, data) {
  const body = JSON.stringify(data);
  res.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' });
  res.end(body);
}

function sendXlsx(res, filename, buf) {
  res.writeHead(200, {
    'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    'Content-Disposition': `attachment; filename="${filename}"`,
    'Content-Length': buf.length,
    'Cache-Control': 'no-store',
  });
  res.end(buf);
}

function renderHtml() {
  return `<!doctype html>
<html lang="vi">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>AutoCAD MCP — Thuyết minh 97 lệnh song ngữ Việt – Anh / Bilingual Command Reference</title>
  <link rel="preconnect" href="https://fonts.googleapis.com" />
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin />
  <link href="https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@400;500;600&family=Plus+Jakarta+Sans:wght@400;500;600;700&display=swap" rel="stylesheet" />
  <style>
    :root {
      --bg: #f6f6f4;
      --surface: #ffffff;
      --surface-alt: #fafaf8;
      --ink: #14181f;
      --muted: #4b5563;
      --subtle: #6b7280;
      --line: #e2e5eb;
      --accent: #0f4c81;
      --accent-hover: #0b3a63;
      --accent-tint: #eef5fb;
      --ok: #15803d;
      --warn: #b45309;
      --sans: 'Plus Jakarta Sans', system-ui, -apple-system, 'Segoe UI', sans-serif;
      --mono: 'IBM Plex Mono', ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: var(--sans);
      background: var(--bg);
      color: var(--ink);
      line-height: 1.55;
      -webkit-font-smoothing: antialiased;
    }
    header {
      background: var(--surface);
      border-bottom: 1px solid var(--line);
      position: sticky;
      top: 0;
      z-index: 20;
    }
    .header-inner {
      max-width: 1320px;
      margin: 0 auto;
      padding: 16px 28px;
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 16px;
    }
    .brand h1 {
      margin: 0;
      font-size: 18px;
      font-weight: 700;
      letter-spacing: -0.02em;
      color: var(--ink);
    }
    .brand p {
      margin: 2px 0 0;
      font-size: 12.5px;
      color: var(--muted);
    }
    .header-controls {
      display: flex;
      align-items: center;
      gap: 18px;
      flex-wrap: wrap;
    }
    nav {
      display: flex;
      gap: 20px;
      align-items: center;
    }
    nav button {
      border: 0;
      background: transparent;
      color: var(--muted);
      padding: 8px 2px;
      font-family: inherit;
      font-size: 13.5px;
      font-weight: 600;
      cursor: pointer;
      border-bottom: 2px solid transparent;
      transition: color 120ms ease, border-color 120ms ease;
    }
    nav button:hover { color: var(--ink); }
    nav button.active {
      color: var(--accent);
      border-bottom-color: var(--accent);
    }
    .seg {
      display: inline-flex;
      background: var(--bg);
      border: 1px solid var(--line);
      border-radius: 6px;
      padding: 2px;
    }
    .seg button {
      border: 0;
      background: transparent;
      color: var(--muted);
      padding: 5px 11px;
      font-family: inherit;
      font-size: 12px;
      font-weight: 600;
      border-radius: 4px;
      cursor: pointer;
      white-space: nowrap;
    }
    .seg button.active {
      background: var(--surface);
      color: var(--accent);
      box-shadow: 0 1px 2px rgba(15, 23, 42, 0.08);
    }
    main {
      max-width: 1320px;
      margin: 0 auto;
      padding: 28px 28px 64px;
    }
    .panel { display: none; }
    .panel.active { display: block; }

    /* Bilingual Intro Band */
    .intro {
      padding-bottom: 22px;
      margin-bottom: 24px;
      border-bottom: 1px solid var(--line);
      display: grid;
      grid-template-columns: 1.4fr 1fr;
      gap: 28px;
      align-items: end;
    }
    @media (max-width: 960px) { .intro { grid-template-columns: 1fr; } }
    .intro h2 {
      margin: 0 0 8px;
      font-size: 24px;
      font-weight: 700;
      letter-spacing: -0.025em;
      line-height: 1.25;
    }
    .intro p {
      margin: 0;
      font-size: 14px;
      color: var(--muted);
    }
    .standards-meta {
      font-size: 12.5px;
      color: var(--muted);
      line-height: 1.7;
    }
    .standards-meta strong {
      color: var(--ink);
      font-weight: 600;
    }

    /* Filter toolbar */
    .toolbar {
      display: flex;
      flex-wrap: wrap;
      gap: 12px;
      align-items: center;
      margin-bottom: 16px;
    }
    .search-box {
      flex: 1;
      min-width: 260px;
      padding: 10px 14px;
      border: 1px solid var(--line);
      border-radius: 6px;
      font-family: inherit;
      font-size: 13.5px;
      background: var(--surface);
      color: var(--ink);
    }
    .search-box:focus {
      outline: 2px solid var(--accent);
      outline-offset: -1px;
    }
    .cat-bar {
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
      margin-bottom: 20px;
    }
    .cat-btn {
      border: 1px solid var(--line);
      background: var(--surface);
      color: var(--muted);
      padding: 7px 12px;
      border-radius: 6px;
      font-family: inherit;
      font-size: 12.5px;
      font-weight: 600;
      cursor: pointer;
    }
    .cat-btn:hover { color: var(--ink); border-color: #cbd5e1; }
    .cat-btn.active {
      background: var(--accent);
      border-color: var(--accent);
      color: #ffffff;
    }
    .result-meta {
      font-size: 12.5px;
      color: var(--subtle);
      margin-bottom: 14px;
      display: flex;
      justify-content: space-between;
      flex-wrap: wrap;
      gap: 8px;
    }

    /* Command Documentation Cards */
    .cmd-group { margin-bottom: 30px; }
    .cmd-group-head {
      display: flex;
      align-items: baseline;
      justify-content: space-between;
      gap: 12px;
      padding-bottom: 8px;
      margin-bottom: 12px;
      border-bottom: 1px solid var(--line);
    }
    .cmd-group-head h3 {
      margin: 0;
      font-size: 16px;
      font-weight: 700;
      letter-spacing: -0.01em;
    }
    .cmd-group-head span {
      font-size: 12.5px;
      color: var(--subtle);
      font-family: var(--mono);
    }
    .cmd-list {
      display: flex;
      flex-direction: column;
      gap: 10px;
    }
    .cmd-row {
      background: var(--surface);
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 16px 20px;
    }
    .cmd-row.upgraded {
      background: #fbfdff;
      border-color: #c8dced;
    }
    .cmd-top {
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
      margin-bottom: 10px;
    }
    .cmd-id-wrap {
      display: flex;
      flex-wrap: wrap;
      align-items: baseline;
      gap: 10px;
    }
    .cmd-name {
      font-family: var(--mono);
      font-size: 14.5px;
      font-weight: 600;
      color: var(--accent);
    }
    .cmd-meta {
      font-size: 12px;
      color: var(--subtle);
    }
    .cmd-meta .mep-mark {
      color: var(--accent);
      font-weight: 600;
    }
    .copy-btn {
      border: 1px solid var(--line);
      background: var(--surface);
      color: var(--muted);
      padding: 5px 10px;
      border-radius: 5px;
      font-family: inherit;
      font-size: 12px;
      font-weight: 600;
      cursor: pointer;
    }
    .copy-btn:hover { color: var(--ink); border-color: #94a3b8; }
    .cmd-bilingual {
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 20px;
    }
    .cmd-bilingual.single {
      grid-template-columns: 1fr;
    }
    @media (max-width: 820px) { .cmd-bilingual { grid-template-columns: 1fr; gap: 10px; } }
    .lang-col .lang-label {
      font-size: 11px;
      font-weight: 700;
      letter-spacing: 0.05em;
      text-transform: uppercase;
      color: var(--subtle);
      margin-bottom: 4px;
    }
    .lang-col p {
      margin: 0;
      font-size: 13.5px;
      color: var(--ink);
    }
    .cmd-std {
      margin-top: 10px;
      padding-top: 9px;
      border-top: 1px solid #f0f2f5;
      font-size: 12px;
      color: var(--muted);
    }
    .cmd-sample {
      margin-top: 8px;
      font-size: 12.5px;
      color: var(--muted);
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
    }
    .cmd-sample code {
      font-family: var(--mono);
      font-size: 12px;
      color: var(--ink);
      background: var(--bg);
      padding: 3px 6px;
      border-radius: 4px;
    }

    /* Interactive Tabs (Iso & Calc) */
    .grid-2 { display: grid; grid-template-columns: 340px 1fr; gap: 20px; align-items: start; }
    .grid-calc { display: grid; grid-template-columns: 1fr 1fr; gap: 20px; align-items: start; }
    @media (max-width: 920px) { .grid-2, .grid-calc { grid-template-columns: 1fr; } }
    .card { background: var(--surface); border: 1px solid var(--line); border-radius: 8px; padding: 22px; }
    .card h2 { margin: 0 0 14px; font-size: 16px; font-weight: 700; }
    .card h3 { margin: 18px 0 8px; font-size: 12px; font-weight: 700; text-transform: uppercase; letter-spacing: 0.05em; color: var(--subtle); }
    .field { margin-bottom: 12px; }
    .field label { display: block; font-size: 12.5px; font-weight: 600; color: var(--muted); margin-bottom: 4px; }
    .field input, .field select {
      width: 100%;
      padding: 8px 10px;
      border: 1px solid var(--line);
      border-radius: 6px;
      font-size: 13.5px;
      font-family: inherit;
      background: var(--surface);
      color: var(--ink);
    }
    .row-2 { display: grid; grid-template-columns: 1fr 1fr; gap: 10px; }
    .btn {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      border: 1px solid var(--accent);
      background: var(--accent);
      color: #ffffff;
      padding: 9px 16px;
      border-radius: 6px;
      font-family: inherit;
      font-size: 13px;
      font-weight: 600;
      cursor: pointer;
    }
    .btn:hover { background: var(--accent-hover); }
    .btn.secondary { background: var(--surface); color: var(--accent); }
    .btn.secondary:hover { background: var(--accent-tint); }
    .btn-row { display: flex; gap: 8px; flex-wrap: wrap; margin-top: 14px; }
    .svg-box {
      background: #0f172a;
      border-radius: 6px;
      overflow: hidden;
      border: 1px solid #1e293b;
      min-height: 400px;
      display: flex;
      align-items: center;
      justify-content: center;
    }
    .svg-box svg { width: 100%; height: 420px; display: block; }
    table { width: 100%; border-collapse: collapse; font-size: 13px; margin-top: 8px; }
    th, td { text-align: left; padding: 9px 10px; border-bottom: 1px solid var(--line); }
    th { font-size: 12px; color: var(--muted); font-weight: 600; background: var(--surface-alt); }
    td.num, th.num { text-align: right; font-family: var(--mono); }
    .kpi-grid { display: grid; grid-template-columns: repeat(4, 1fr); gap: 10px; margin-bottom: 14px; }
    @media (max-width: 720px) { .kpi-grid { grid-template-columns: repeat(2, 1fr); } }
    .kpi { border: 1px solid var(--line); border-radius: 6px; padding: 10px 12px; background: var(--surface-alt); }
    .kpi .k { font-size: 11px; color: var(--subtle); font-weight: 600; text-transform: uppercase; }
    .kpi .v { font-size: 17px; font-weight: 700; font-family: var(--mono); margin-top: 2px; }
    .note { font-size: 13px; color: var(--muted); margin-top: 10px; }
    .ok { color: var(--ok); font-weight: 600; }
    .warn { color: var(--warn); font-weight: 600; }
  </style>
</head>
<body>
  <header>
    <div class="header-inner">
      <div class="brand">
        <h1 data-vi="AutoCAD MCP — Thuyết minh lệnh &amp; Tính toán MEPF" data-en="AutoCAD MCP — Command Reference &amp; MEPF Workbench" data-bi="AutoCAD MCP — Thuyết minh lệnh &amp; MEPF Workbench">AutoCAD MCP — Thuyết minh lệnh &amp; MEPF Workbench</h1>
        <p data-vi="97 lệnh MCP điều khiển AutoCAD · Chuẩn hóa QCVN/TCVN mới nhất cho PCCC, CTN, Điện &amp; HVAC" data-en="97 AutoCAD MCP Commands · Updated Vietnamese QCVN/TCVN MEPF Standards" data-bi="97 lệnh MCP điều khiển AutoCAD · 97 AutoCAD MCP Commands (QCVN/TCVN MEPF)">97 lệnh MCP điều khiển AutoCAD · 97 AutoCAD MCP Commands (QCVN/TCVN MEPF)</p>
      </div>
      <div class="header-controls">
        <nav>
          <button class="active" data-tab="docs" data-vi="Thuyết minh 97 lệnh" data-en="97 Commands Guide" data-bi="Thuyết minh lệnh / Commands">Thuyết minh lệnh / Commands</button>
          <button data-tab="iso" data-vi="Ống 2D/3D Isometric" data-en="2D/3D Pipe Isometric" data-bi="Ống Isometric / Pipe Iso">Ống Isometric / Pipe Iso</button>
          <button data-tab="calc" data-vi="Tính PCCC &amp; Thoát nước" data-en="Fire &amp; Drainage Calc" data-bi="Tính PCCC &amp; CTN / MEPF Calc">Tính PCCC &amp; CTN / MEPF Calc</button>
        </nav>
        <div class="seg" id="lang-mode" aria-label="Language display mode">
          <button type="button" class="active" data-lang="bi">VI / EN</button>
          <button type="button" data-lang="vi">Tiếng Việt</button>
          <button type="button" data-lang="en">English</button>
        </div>
      </div>
    </div>
  </header>

  <main>
    <!-- TAB 1: BILINGUAL COMMAND REFERENCE -->
    <section id="tab-docs" class="panel active">
      <div class="intro">
        <div>
          <h2 data-vi="Thuyết minh toàn bộ 97 lệnh AutoCAD MCP" data-en="Complete Guide to All 97 AutoCAD MCP Commands" data-bi="Thuyết minh 97 lệnh AutoCAD MCP · Bilingual Command Reference">Thuyết minh 97 lệnh AutoCAD MCP · Bilingual Command Reference</h2>
          <p data-vi="Tra cứu chức năng, tiêu chuẩn QCVN/TCVN áp dụng và câu lệnh mẫu cho từng công cụ MCP khi làm việc trong AutoCAD và Google Antigravity IDE." data-en="Browse functions, applicable QCVN/TCVN codes, and sample prompts for every MCP tool driving AutoCAD drafting, QA, BOQ, and MEPF engineering." data-bi="Tra cứu đầy đủ chức năng song ngữ Việt – Anh, tiêu chuẩn QCVN/TCVN áp dụng và prompt mẫu cho toàn bộ 97 công cụ MCP. / Full Vietnamese–English documentation, applicable standards, and sample prompts for all 97 MCP tools.">Tra cứu đầy đủ chức năng song ngữ Việt – Anh, tiêu chuẩn QCVN/TCVN áp dụng và prompt mẫu cho toàn bộ 97 công cụ MCP. / Full Vietnamese–English documentation, applicable standards, and sample prompts for all 97 MCP tools.</p>
        </div>
        <div class="standards-meta">
          <strong data-vi="Tiêu chuẩn MEPF tích hợp:" data-en="Integrated MEPF Standards:" data-bi="Tiêu chuẩn MEPF / MEPF Standards:">Tiêu chuẩn MEPF / MEPF Standards:</strong><br />
          PCCC: QCVN 06:2022/BXD (SĐ 1:2023) · TCVN 7336:2021 · TCVN 5738:2021 · TCVN 7568-14:2025 · TCVN 3890:2023 · TCVN 13456:2022 · QCVN 10:2025/BCA<br />
          CTN: TCVN 4513:1988 · TCVN 4474:1987 · TCVN 7957:2023 · QCVN 07-2:2023/BXD<br />
          Điện &amp; HVAC: TCVN 9206/9207/9385:2012 · QCVN 12:2014/BXD · TCVN 5687:2024 · QCVN 09:2017/BXD
        </div>
      </div>

      <div class="toolbar">
        <input id="cmd-search" class="search-box" type="search" placeholder="Tìm tên lệnh, mô tả Việt/Anh hoặc mã tiêu chuẩn (vd: fire_calc, draw_pipe_isometric, TCVN 7957, sprinkler...)" />
        <div class="seg" id="scope-filter">
          <button type="button" class="active" data-scope="all" data-vi="Tất cả lệnh" data-en="All Commands" data-bi="Tất cả / All">Tất cả / All</button>
          <button type="button" data-scope="upgraded" data-vi="MEPF mới &amp; nâng cấp" data-en="Upgraded MEPF" data-bi="MEPF nâng cấp / Upgraded">MEPF nâng cấp / Upgraded</button>
        </div>
      </div>

      <div class="cat-bar" id="cat-bar"></div>
      <div class="result-meta" id="result-meta"></div>
      <div id="cmd-container"></div>
    </section>

    <!-- TAB 2: LIVE 2D/3D PIPE ISOMETRIC -->
    <section id="tab-iso" class="panel">
      <div class="grid-2">
        <div class="card">
          <h2 data-vi="Tham số draw_pipe_isometric" data-en="draw_pipe_isometric Parameters" data-bi="Tham số draw_pipe_isometric / Parameters">Tham số draw_pipe_isometric / Parameters</h2>
          <div class="field">
            <label data-vi="Hệ thống đường ống" data-en="Piping System" data-bi="Hệ thống đường ống / Piping System">Hệ thống đường ống / Piping System</label>
            <select id="iso-sys">
              <option value="FIRE">Chữa cháy / Fire Protection (FIRE · F-SPK-PIPE)</option>
              <option value="WATER_SUPPLY">Cấp nước lạnh / Cold Water (WATER_SUPPLY · P-CW)</option>
              <option value="CHILLER">Chiller cấp / Chilled Water Supply (CHILLER · M-CHWS)</option>
              <option value="CHILLER_RETURN">Chiller hồi / Chilled Water Return (CHILLER_RETURN · M-CHWR)</option>
              <option value="DRAINAGE">Thoát nước / Waste Drainage (DRAINAGE · P-WASTE)</option>
            </select>
          </div>
          <div class="field">
            <label data-vi="Góc nhìn trục đo 30°" data-en="30° Isometric View Direction" data-bi="Góc nhìn trục đo 30° / Iso View">Góc nhìn trục đo 30° / Iso View</label>
            <div class="seg" id="iso-views">
              <button type="button" class="active" data-v="NE">NE</button>
              <button type="button" data-v="NW">NW</button>
              <button type="button" data-v="SE">SE</button>
              <button type="button" data-v="SW">SW</button>
            </div>
          </div>
          <div class="btn-row">
            <button type="button" class="btn" id="iso-run" data-vi="Cập nhật hình chiếu" data-en="Update Projection" data-bi="Cập nhật / Update">Cập nhật / Update</button>
            <button type="button" class="btn secondary" id="iso-xlsx" data-vi="Tải Excel BOM (.xlsx)" data-en="Download Excel BOM" data-bi="Tải Excel BOM (.xlsx)">Tải Excel BOM (.xlsx)</button>
          </div>
          <h3 data-vi="Nhận diện nút giao 3D tự động" data-en="Auto 3D Junction Summary" data-bi="Nút giao 3D tự động / 3D Junction Summary">Nút giao 3D tự động / 3D Junction Summary</h3>
          <div id="iso-summary" class="note">Đang tải / Loading...</div>
        </div>
        <div class="card">
          <h2 data-vi="Bản vẽ 2D Isometric trực tiếp từ pipeiso.mjs" data-en="Live 2D Isometric Preview (pipeiso.mjs)" data-bi="Bản vẽ 2D Isometric trực tiếp / Live 2D Iso Preview">Bản vẽ 2D Isometric trực tiếp / Live 2D Iso Preview</h2>
          <div class="svg-box" id="iso-svg"></div>
          <h3 data-vi="Bảng thống kê vật tư (BOM — chiều dài thật 3D)" data-en="Bill of Materials (True 3D Length)" data-bi="Thống kê vật tư BOM / True-Length BOM">Thống kê vật tư BOM / True-Length BOM</h3>
          <table id="iso-bom">
            <thead>
              <tr>
                <th data-vi="Hạng mục" data-en="Item" data-bi="Hạng mục / Item">Hạng mục / Item</th>
                <th data-vi="Hệ thống" data-en="System" data-bi="Hệ / System">Hệ / System</th>
                <th class="num">DN</th>
                <th class="num" data-vi="Số lượng" data-en="Qty" data-bi="SL / Qty">SL / Qty</th>
                <th data-vi="Đơn vị" data-en="Unit" data-bi="ĐV / Unit">ĐV / Unit</th>
              </tr>
            </thead>
            <tbody></tbody>
          </table>
        </div>
      </div>
    </section>

    <!-- TAB 3: LIVE MEPF CALCULATORS -->
    <section id="tab-calc" class="panel">
      <div class="grid-calc">
        <div class="card">
          <h2 data-vi="Tính sơ bộ PCCC (fire_calc)" data-en="Preliminary Fire Protection Calc (fire_calc)" data-bi="Tính sơ bộ PCCC / Fire Calc (fire_calc)">Tính sơ bộ PCCC / Fire Calc (fire_calc)</h2>
          <div class="row-2">
            <div class="field">
              <label data-vi="Công năng (QCVN 06:2022/BXD)" data-en="Occupancy (QCVN 06:2022/BXD)" data-bi="Công năng / Occupancy">Công năng / Occupancy</label>
              <select id="fc-occ">
                <option value="office" selected>Văn phòng / Office (F4.3)</option>
                <option value="apartment">Chung cư / Apartment (F1.3)</option>
                <option value="hotel">Khách sạn / Hotel (F1.2)</option>
                <option value="shop">Thương mại / Retail (F3.1)</option>
                <option value="factory">Nhà xưởng / Factory (F5.1)</option>
                <option value="warehouse">Nhà kho / Warehouse (F5.2)</option>
                <option value="garage">Gara - Tầng hầm / Garage (F5.2)</option>
              </select>
            </div>
            <div class="field">
              <label data-vi="Nhóm nguy cơ Sprinkler (TCVN 7336)" data-en="Sprinkler Hazard Group (TCVN 7336)" data-bi="Nhóm Sprinkler / Hazard Group">Nhóm Sprinkler / Hazard Group</label>
              <select id="fc-haz">
                <option value="1">Nhóm 1 / Group 1 (0.08 l/s.m²)</option>
                <option value="2" selected>Nhóm 2 / Group 2 (0.12 l/s.m²)</option>
                <option value="3">Nhóm 3 / Group 3 (0.24 l/s.m²)</option>
                <option value="4.1">Nhóm 4.1 / Group 4.1 (0.30 l/s.m²)</option>
                <option value="4.2">Nhóm 4.2 / Group 4.2 (0.40 l/s.m²)</option>
                <option value="5">Nhóm 5 / Group 5 (0.16 l/s.m²)</option>
                <option value="6">Nhóm 6 / Group 6 (0.24 l/s.m²)</option>
                <option value="7">Nhóm 7 / Group 7 (0.30 l/s.m²)</option>
              </select>
            </div>
          </div>
          <div class="row-2">
            <div class="field"><label data-vi="Số tầng" data-en="Storeys" data-bi="Số tầng / Storeys">Số tầng / Storeys</label><input id="fc-storeys" type="number" value="8" min="1" /></div>
            <div class="field"><label data-vi="Tổng diện tích sàn (m²)" data-en="Total Floor Area (m²)" data-bi="Tổng diện tích / Total Area (m²)">Tổng diện tích / Total Area (m²)</label><input id="fc-area" type="number" value="4000" min="50" /></div>
          </div>
          <div class="row-2">
            <div class="field"><label data-vi="Chiều cao trần (m — TCVN 5738)" data-en="Ceiling Height (m — TCVN 5738)" data-bi="Cao trần / Ceiling Height (m)">Cao trần / Ceiling Height (m)</label><input id="fc-ceil" type="number" step="0.1" value="3.2" min="2" /></div>
            <div class="field">
              <label data-vi="Mức bình chữa cháy (TCVN 3890)" data-en="Extinguisher Hazard (TCVN 3890)" data-bi="Mức bình CC / Extinguisher Level">Mức bình CC / Extinguisher Level</label>
              <select id="fc-ext">
                <option value="low">Thấp / Low (150 m²/bình)</option>
                <option value="medium" selected>Trung bình / Medium (75 m²/bình)</option>
                <option value="high">Cao / High (50 m²/bình)</option>
              </select>
            </div>
          </div>
          <div class="btn-row">
            <button type="button" class="btn" id="fc-run" data-vi="Tính toán PCCC" data-en="Calculate Fire Protection" data-bi="Tính toán / Calculate">Tính toán / Calculate</button>
            <button type="button" class="btn secondary" id="fc-xlsx" data-vi="Tải Excel PCCC (.xlsx)" data-en="Download Fire Excel" data-bi="Tải Excel (.xlsx)">Tải Excel (.xlsx)</button>
          </div>
          <div id="fc-out" style="margin-top:16px"></div>
        </div>

        <div class="card">
          <h2 data-vi="Thoát nước ngoài nhà (TCVN 7957:2023 &amp; QCVN 07-2)" data-en="External Drainage Calc (TCVN 7957:2023 &amp; QCVN 07-2)" data-bi="Thoát nước ngoài nhà / External Drainage">Thoát nước ngoài nhà / External Drainage</h2>
          <div class="row-2">
            <div class="field"><label data-vi="Diện tích khu đất F (m²)" data-en="Site Area F (m²)" data-bi="Diện tích F / Site Area (m²)">Diện tích F / Site Area (m²)</label><input id="dr-area" type="number" value="1200" min="50" /></div>
            <div class="field"><label data-vi="Hệ số dòng chảy ψ" data-en="Runoff Coefficient ψ" data-bi="Hệ số ψ / Runoff Coeff.">Hệ số ψ / Runoff Coeff.</label><input id="dr-psi" type="number" step="0.05" value="0.85" min="0.1" max="1" /></div>
          </div>
          <div class="row-2">
            <div class="field"><label data-vi="Cường độ mưa q (l/s.ha)" data-en="Rain Intensity q (l/s.ha)" data-bi="Cường độ mưa q (l/s.ha)">Cường độ mưa q (l/s.ha)</label><input id="dr-q" type="number" value="300" min="50" /></div>
            <div class="field"><label data-vi="Đường kính cống mưa D (mm)" data-en="Storm Sewer DN (mm)" data-bi="Cống mưa / Storm DN (mm)">Cống mưa / Storm DN (mm)</label><input id="dr-storm" type="number" value="300" min="150" step="50" /></div>
          </div>
          <div class="field"><label data-vi="Đường kính cống nước thải D (mm)" data-en="Sanitary Sewer DN (mm)" data-bi="Cống thải / Sewer DN (mm)">Cống thải / Sewer DN (mm)</label><input id="dr-sewer" type="number" value="200" min="150" step="50" /></div>
          <div class="btn-row">
            <button type="button" class="btn" id="dr-run" data-vi="Kiểm tra thủy lực cống" data-en="Check Sewer Hydraulics" data-bi="Kiểm tra / Check Hydraulics">Kiểm tra / Check Hydraulics</button>
          </div>
          <div id="dr-out" style="margin-top:16px"></div>
        </div>
      </div>
    </section>
  </main>

  <script>
    let langMode = 'bi'; // 'bi' | 'vi' | 'en'
    let activeCat = 'all';
    let activeScope = 'all';
    let cmdData = { categories: [], commands: [], total: 0 };

    function esc(s) {
      return String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
    }

    function applyStaticI18n() {
      document.querySelectorAll('[data-bi]').forEach((el) => {
        const txt = el.getAttribute('data-' + langMode) || el.getAttribute('data-bi');
        if (txt !== null) el.textContent = txt;
      });
      const search = document.getElementById('cmd-search');
      if (langMode === 'vi') search.placeholder = 'Tìm theo tên lệnh, mô tả tiếng Việt hoặc mã tiêu chuẩn (vd: fire_calc, TCVN 7957...)';
      else if (langMode === 'en') search.placeholder = 'Search by command name, English description, or standard code (e.g., fire_calc, TCVN 7957...)';
      else search.placeholder = 'Tìm tên lệnh, mô tả Việt/Anh hoặc mã tiêu chuẩn / Search command, VI/EN description, QCVN/TCVN...';
    }

    document.querySelectorAll('#lang-mode button').forEach((btn) => {
      btn.addEventListener('click', () => {
        document.querySelectorAll('#lang-mode button').forEach((b) => b.classList.remove('active'));
        btn.classList.add('active');
        langMode = btn.dataset.lang;
        applyStaticI18n();
        renderCategories();
        renderCommands();
        loadFire();
        loadDrainage();
      });
    });

    document.querySelectorAll('nav button').forEach((btn) => {
      btn.addEventListener('click', () => {
        document.querySelectorAll('nav button').forEach((b) => b.classList.remove('active'));
        document.querySelectorAll('.panel').forEach((p) => p.classList.remove('active'));
        btn.classList.add('active');
        document.getElementById('tab-' + btn.dataset.tab).classList.add('active');
      });
    });

    document.querySelectorAll('#scope-filter button').forEach((btn) => {
      btn.addEventListener('click', () => {
        document.querySelectorAll('#scope-filter button').forEach((b) => b.classList.remove('active'));
        btn.classList.add('active');
        activeScope = btn.dataset.scope;
        renderCommands();
      });
    });

    function catLabel(c) {
      if (langMode === 'vi') return c.vi;
      if (langMode === 'en') return c.en;
      return c.id === 'all' ? 'Tất cả / All' : (c.vi + ' · ' + c.en);
    }

    function renderCategories() {
      const bar = document.getElementById('cat-bar');
      bar.innerHTML = (cmdData.categories || []).map((c) =>
        '<button type="button" class="cat-btn' + (activeCat === c.id ? ' active' : '') + '" data-cat="' + c.id + '">' +
          esc(catLabel(c)) + ' (' + c.count + ')' +
        '</button>'
      ).join('');
      bar.querySelectorAll('button').forEach((btn) => {
        btn.addEventListener('click', () => {
          activeCat = btn.dataset.cat;
          renderCategories();
          renderCommands();
        });
      });
    }

    function copyText(text, btn) {
      navigator.clipboard?.writeText(text).then(() => {
        const old = btn.textContent;
        btn.textContent = langMode === 'en' ? 'Copied' : (langMode === 'vi' ? 'Đã chép' : 'Đã chép / Copied');
        setTimeout(() => { btn.textContent = old; }, 1200);
      });
    }

    function renderCommands() {
      const q = document.getElementById('cmd-search').value.trim().toLowerCase();
      const filtered = (cmdData.commands || []).filter((c) => {
        if (activeCat !== 'all' && c.cat !== activeCat) return false;
        if (activeScope === 'upgraded' && !c.upgraded) return false;
        if (!q) return true;
        return (
          c.name.toLowerCase().includes(q) ||
          c.vi.toLowerCase().includes(q) ||
          c.en.toLowerCase().includes(q) ||
          c.std.toLowerCase().includes(q) ||
          c.cat_vi.toLowerCase().includes(q) ||
          c.cat_en.toLowerCase().includes(q)
        );
      });

      const meta = document.getElementById('result-meta');
      if (langMode === 'vi') meta.innerHTML = '<span>Đang hiển thị <strong>' + filtered.length + '</strong> / ' + cmdData.total + ' lệnh</span><span>Nhấn "Sao chép tên lệnh" để dán vào prompt</span>';
      else if (langMode === 'en') meta.innerHTML = '<span>Showing <strong>' + filtered.length + '</strong> / ' + cmdData.total + ' commands</span><span>Click "Copy" to paste the exact tool name into a prompt</span>';
      else meta.innerHTML = '<span>Hiển thị / Showing <strong>' + filtered.length + '</strong> / ' + cmdData.total + ' lệnh · commands</span><span>Chế độ song ngữ Việt – Anh / Side-by-side Bilingual View</span>';

      // Group filtered commands by discipline order
      const groups = [];
      for (const cat of cmdData.categories) {
        if (cat.id === 'all') continue;
        const items = filtered.filter((c) => c.cat === cat.id);
        if (items.length) groups.push({ cat, items });
      }

      const container = document.getElementById('cmd-container');
      if (!groups.length) {
        container.innerHTML = '<div class="card"><p class="note">' + (langMode === 'en' ? 'No matching commands found.' : 'Không tìm thấy lệnh phù hợp.') + '</p></div>';
        return;
      }

      container.innerHTML = groups.map((g, gi) => {
        const num = String(gi + 1).padStart(2, '0');
        const heading = langMode === 'vi' ? (num + '. ' + g.cat.vi) : langMode === 'en' ? (num + '. ' + g.cat.en) : (num + '. ' + g.cat.vi + ' / ' + g.cat.en);
        const rows = g.items.map((c) => {
          const catText = langMode === 'vi' ? c.cat_vi : langMode === 'en' ? c.cat_en : (c.cat_vi + ' / ' + c.cat_en);
          const upMark = c.upgraded
            ? (' · <span class="mep-mark">' + (langMode === 'vi' ? 'Nâng cấp QCVN/TCVN' : langMode === 'en' ? 'QCVN/TCVN Upgraded' : 'Nâng cấp QCVN/TCVN · Upgraded') + '</span>')
            : '';
          const copyLabel = langMode === 'vi' ? 'Sao chép tên lệnh' : langMode === 'en' ? 'Copy name' : 'Sao chép / Copy';

          let descHtml = '';
          if (langMode === 'bi') {
            descHtml =
              '<div class="cmd-bilingual">' +
                '<div class="lang-col"><div class="lang-label">Tiếng Việt</div><p>' + esc(c.vi) + '</p></div>' +
                '<div class="lang-col"><div class="lang-label">English</div><p>' + esc(c.en) + '</p></div>' +
              '</div>';
          } else if (langMode === 'vi') {
            descHtml = '<div class="cmd-bilingual single"><div class="lang-col"><p>' + esc(c.vi) + '</p></div></div>';
          } else {
            descHtml = '<div class="cmd-bilingual single"><div class="lang-col"><p>' + esc(c.en) + '</p></div></div>';
          }

          const stdHtml = c.std
            ? '<div class="cmd-std"><strong>' + (langMode === 'en' ? 'Standards:' : langMode === 'vi' ? 'Tiêu chuẩn:' : 'Tiêu chuẩn / Standards:') + '</strong> ' + esc(c.std) + '</div>'
            : '';

          let sampleText = '';
          if (c.sample_vi || c.sample_en) {
            sampleText = langMode === 'en' ? (c.sample_en || c.sample_vi) : (c.sample_vi || c.sample_en);
          }
          const sampleHtml = sampleText
            ? '<div class="cmd-sample"><span><strong>' + (langMode === 'en' ? 'Sample prompt:' : langMode === 'vi' ? 'Prompt mẫu:' : 'Prompt mẫu / Example:') + '</strong> <code>' + esc(sampleText) + '</code></span><button type="button" class="copy-btn" data-copy="' + esc(sampleText) + '">' + (langMode === 'en' ? 'Copy prompt' : 'Chép prompt') + '</button></div>'
            : '';

          return (
            '<article class="cmd-row' + (c.upgraded ? ' upgraded' : '') + '">' +
              '<div class="cmd-top">' +
                '<div class="cmd-id-wrap">' +
                  '<span class="cmd-name">' + esc(c.name) + '</span>' +
                  '<span class="cmd-meta">' + esc(catText) + upMark + '</span>' +
                '</div>' +
                '<button type="button" class="copy-btn" data-copy="' + esc(c.name) + '">' + copyLabel + '</button>' +
              '</div>' +
              descHtml +
              stdHtml +
              sampleHtml +
            '</article>'
          );
        }).join('');

        return (
          '<div class="cmd-group">' +
            '<div class="cmd-group-head"><h3>' + esc(heading) + '</h3><span>' + g.items.length + ' ' + (langMode === 'en' ? 'tools' : 'lệnh') + '</span></div>' +
            '<div class="cmd-list">' + rows + '</div>' +
          '</div>'
        );
      }).join('');

      container.querySelectorAll('[data-copy]').forEach((btn) => {
        btn.addEventListener('click', () => copyText(btn.getAttribute('data-copy'), btn));
      });
    }

    document.getElementById('cmd-search').addEventListener('input', renderCommands);

    // ---- ISO VIEWER ----
    let currentView = 'NE';
    document.querySelectorAll('#iso-views button').forEach((btn) => {
      btn.addEventListener('click', () => {
        document.querySelectorAll('#iso-views button').forEach((b) => b.classList.remove('active'));
        btn.classList.add('active');
        currentView = btn.dataset.v;
        loadIso();
      });
    });

    function colorForLayer(layer = '') {
      if (layer.startsWith('F-')) return '#f87171';
      if (layer.includes('CHWS')) return '#22d3ee';
      if (layer.includes('CHWR')) return '#60a5fa';
      if (layer.startsWith('P-CW')) return '#38bdf8';
      if (layer.startsWith('P-WASTE') || layer.startsWith('P-SOIL')) return '#a78bfa';
      if (layer.includes('TEXT') || layer.includes('ANNO')) return '#e2e8f0';
      return '#cbd5e1';
    }

    function renderIsoSvg(entities) {
      const pts = [];
      for (const e of entities) {
        if (e.type === 'line') { pts.push(e.from, e.to); }
        else if (e.type === 'polyline' && e.points) { pts.push(...e.points); }
        else if (e.type === 'circle' && e.center) { pts.push(e.center); }
      }
      if (!pts.length) return '<div class="note" style="color:#94a3b8">No geometry</div>';
      let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
      for (const [x, y] of pts) {
        if (x < minX) minX = x; if (y < minY) minY = y;
        if (x > maxX) maxX = x; if (y > maxY) maxY = y;
      }
      const pad = Math.max(maxX - minX, maxY - minY, 1000) * 0.14;
      const w = (maxX - minX) + pad * 2;
      const h = (maxY - minY) + pad * 2;
      const sy = (y) => (maxY + pad) - (y - (minY - pad));
      const parts = [];
      for (const e of entities) {
        const stroke = colorForLayer(e.layer);
        if (e.type === 'line') {
          const sw = e.layer?.includes('TEXT') ? w * 0.0018 : w * 0.0045;
          parts.push('<line x1="' + e.from[0] + '" y1="' + sy(e.from[1]) + '" x2="' + e.to[0] + '" y2="' + sy(e.to[1]) + '" stroke="' + stroke + '" stroke-width="' + sw.toFixed(1) + '" stroke-linecap="round"/>');
        } else if (e.type === 'polyline' && e.points?.length > 1) {
          const d = e.points.map((p) => p[0] + ',' + sy(p[1])).join(' ');
          parts.push('<polyline points="' + d + '" fill="none" stroke="' + stroke + '" stroke-width="' + (w * 0.003).toFixed(1) + '"/>');
        } else if (e.type === 'circle') {
          parts.push('<circle cx="' + e.center[0] + '" cy="' + sy(e.center[1]) + '" r="' + e.radius + '" fill="none" stroke="' + stroke + '" stroke-width="' + (w * 0.003).toFixed(1) + '"/>');
        } else if (e.type === 'text' && e.text && !e.text.includes('BANG THONG KE')) {
          const fs = Math.max(e.height || 140, w * 0.016);
          const tx = e.at[0], ty = sy(e.at[1]);
          const rot = e.rotation ? ' transform="rotate(' + (-e.rotation) + ' ' + tx + ' ' + ty + ')"' : '';
          parts.push('<text x="' + tx + '" y="' + ty + '" fill="#e2e8f0" font-size="' + fs.toFixed(1) + '" font-family="monospace" text-anchor="middle"' + rot + '>' + esc(e.text) + '</text>');
        }
      }
      return '<svg viewBox="' + (minX - pad) + ' 0 ' + w + ' ' + h + '" xmlns="http://www.w3.org/2000/svg">' + parts.join('') + '</svg>';
    }

    async function loadIso() {
      const system = document.getElementById('iso-sys').value;
      const res = await fetch('/api/pipe-iso', {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ system, view: currentView })
      });
      const data = await res.json();
      document.getElementById('iso-svg').innerHTML = renderIsoSvg(data.entities || []);
      const s = data.summary || {};
      document.getElementById('iso-summary').innerHTML =
        'Tổng chiều dài 3D / Total 3D length: <b>' + s.total_pipe_length_m + ' m</b> · Đoạn / Segments: <b>' + s.segment_count +
        '</b> · Phụ kiện tự động / Auto fittings: <b>' + s.auto_fittings + '</b> · Van-TB / Valves: <b>' + s.explicit_fittings + '</b>';
      const tbody = document.querySelector('#iso-bom tbody');
      tbody.innerHTML = (data.bom || []).map((r) =>
        '<tr><td>' + esc(r.item) + '</td><td>' + esc(r.system) + '</td><td class="num">DN' + r.dn + '</td><td class="num">' + r.qty + '</td><td>' + esc(r.unit) + '</td></tr>'
      ).join('');
    }
    document.getElementById('iso-run').addEventListener('click', loadIso);
    document.getElementById('iso-sys').addEventListener('change', loadIso);
    document.getElementById('iso-xlsx').addEventListener('click', () => {
      const system = document.getElementById('iso-sys').value;
      window.location.href = '/api/pipe-iso.xlsx?system=' + encodeURIComponent(system) + '&view=' + encodeURIComponent(currentView);
    });

    // ---- CALCULATORS ----
    function firePayload() {
      const hz = document.getElementById('fc-haz').value;
      return {
        occupancy: document.getElementById('fc-occ').value,
        storeys: Number(document.getElementById('fc-storeys').value),
        area: Number(document.getElementById('fc-area').value),
        ceiling_height: Number(document.getElementById('fc-ceil').value),
        hazard: hz.includes('.') ? hz : Number(hz),
        extinguisher_hazard: document.getElementById('fc-ext').value,
      };
    }

    async function loadFire() {
      const res = await fetch('/api/fire-calc', {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(firePayload())
      });
      const C = await res.json();
      const L = (vi, en) => (langMode === 'en' ? en : langMode === 'vi' ? vi : vi + ' / ' + en);
      document.getElementById('fc-out').innerHTML =
        '<div class="kpi-grid">' +
          '<div class="kpi"><div class="k">' + L('Nhóm', 'Group') + '</div><div class="v">' + C.f_group + '</div></div>' +
          '<div class="kpi"><div class="k">' + L('Bể PCCC', 'Fire Tank') + '</div><div class="v">' + C.tank.v_design_m3 + ' m³</div></div>' +
          '<div class="kpi"><div class="k">' + L('Lưu lượng bơm', 'Pump Flow') + '</div><div class="v">' + C.pump.flow_m3h + ' m³/h</div></div>' +
          '<div class="kpi"><div class="k">' + L('Cột áp · Động cơ', 'Head · Motor') + '</div><div class="v">' + C.pump.head_m + 'm · ' + C.pump.motor_kw + 'kW</div></div>' +
        '</div>' +
        '<table><tbody>' +
          '<tr><td>' + L('Sprinkler (TCVN 7336:2021)', 'Sprinkler (TCVN 7336:2021)') + '</td><td class="num">' + C.sprinkler.flow_lps + ' l/s · ' + C.tank.v_sprinkler_m3 + ' m³</td></tr>' +
          '<tr><td>' + L('Họng nước trong nhà (QCVN 06)', 'Indoor Hydrants (QCVN 06)') + '</td><td class="num">' + C.hydrant.indoor_flow_lps + ' l/s · ' + C.tank.v_indoor_m3 + ' m³</td></tr>' +
          '<tr><td>' + L('Chữa cháy ngoài nhà (QCVN 06)', 'Outdoor Hydrants (QCVN 06)') + '</td><td class="num">' + C.hydrant.outdoor_flow_lps + ' l/s · ' + C.tank.v_outdoor_m3 + ' m³</td></tr>' +
          '<tr><td>' + L('Đầu báo khói sơ bộ (TCVN 5738)', 'Est. Smoke Detectors (TCVN 5738)') + '</td><td class="num">' + C.alarm.est_smoke + ' (' + C.alarm.smoke_area_m2 + ' m²)</td></tr>' +
          '<tr><td>' + L('Bình chữa cháy sơ bộ (TCVN 3890)', 'Est. Extinguishers (TCVN 3890)') + '</td><td class="num">' + C.extinguishers.est_count + ' (' + C.extinguishers.area_per_unit_m2 + ' m²)</td></tr>' +
        '</tbody></table>';
    }
    document.getElementById('fc-run').addEventListener('click', loadFire);
    document.getElementById('fc-xlsx').addEventListener('click', () => {
      const q = new URLSearchParams(firePayload()).toString();
      window.location.href = '/api/fire-calc.xlsx?' + q;
    });

    async function loadDrainage() {
      const res = await fetch('/api/drainage-calc', {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          site_area_m2: Number(document.getElementById('dr-area').value),
          psi: Number(document.getElementById('dr-psi').value),
          q_rain: Number(document.getElementById('dr-q').value),
          storm_dn: Number(document.getElementById('dr-storm').value),
          sewer_dn: Number(document.getElementById('dr-sewer').value),
        })
      });
      const E = await res.json();
      const L = (vi, en) => (langMode === 'en' ? en : langMode === 'vi' ? vi : vi + ' / ' + en);
      const pass = E.storm_ok && E.storm.v_ok;
      document.getElementById('dr-out').innerHTML =
        '<div class="kpi-grid">' +
          '<div class="kpi"><div class="k">' + L('Lưu lượng mưa Q', 'Storm Flow Q') + '</div><div class="v">' + E.q_storm_lps + ' l/s</div></div>' +
          '<div class="kpi"><div class="k">' + L('Vận tốc mưa', 'Storm Velocity') + '</div><div class="v">' + E.storm.v_ms + ' m/s</div></div>' +
          '<div class="kpi"><div class="k">' + L('Hố ga tối đa', 'Max Manhole') + '</div><div class="v">' + E.storm.manhole_max_m + ' m</div></div>' +
          '<div class="kpi"><div class="k">' + L('Đánh giá', 'Status') + '</div><div class="v ' + (pass ? 'ok' : 'warn') + '">' + (pass ? L('ĐẠT', 'PASS') : L('KIỂM TRA', 'CHECK')) + '</div></div>' +
        '</div>' +
        '<table><tbody>' +
          '<tr><td>' + L('Cống thoát mưa', 'Storm Sewer') + ' D' + E.storm.dn + ' (i_min = ' + E.storm.i_min + ')</td><td class="num">Q_cap = ' + E.storm.q_cap_lps + ' l/s</td></tr>' +
          '<tr><td>' + L('Cống nước thải', 'Sanitary Sewer') + ' D' + E.sewer.dn + ' (i_min = ' + E.sewer.i_min + ')</td><td class="num">v = ' + E.sewer.v_ms + ' m/s · MH ≤ ' + E.sewer.manhole_max_m + ' m</td></tr>' +
        '</tbody></table>';
    }
    document.getElementById('dr-run').addEventListener('click', loadDrainage);

    // ---- INIT ----
    applyStaticI18n();
    fetch('/api/commands').then((r) => r.json()).then((d) => {
      cmdData = d;
      renderCategories();
      renderCommands();
    });
    loadIso();
    loadFire();
    loadDrainage();
  </script>
</body>
</html>`;
}

const server = http.createServer(async (req, res) => {
  try {
    const u = new URL(req.url || '/', `http://localhost:${PORT}`);
    if (req.method === 'GET' && (u.pathname === '/' || u.pathname === '/index.html')) {
      res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8', 'Cache-Control': 'no-store' });
      res.end(renderHtml());
      return;
    }
    if (req.method === 'GET' && u.pathname === '/api/health') {
      sendJson(res, 200, { ok: true, service: 'autocad-mcp-workbench' });
      return;
    }
    if (req.method === 'GET' && u.pathname === '/api/manifest') {
      const manifest = JSON.parse(fs.readFileSync(MANIFEST_PATH, 'utf8'));
      sendJson(res, 200, manifest);
      return;
    }
    if (req.method === 'GET' && u.pathname === '/api/commands') {
      sendJson(res, 200, getCommandsPayload());
      return;
    }
    if (req.method === 'POST' && u.pathname === '/api/pipe-iso') {
      const body = await readJsonBody(req);
      const sys = body.system || 'FIRE';
      const pipes = (body.pipes || SAMPLE_ISO_PIPES).map((p) => ({ ...p, system: sys }));
      const fittings = (body.fittings || SAMPLE_ISO_FITTINGS).map((f) => ({ ...f, system: sys }));
      const D = pipeIsoDesign({ pipes, fittings, mode: '2d_iso', view_direction: body.view || 'NE', lang: 'vi', draw_bom: false });
      const bomRows = [
        ...D.bom.pipes.map((p) => ({ item: `Ống ${p.material}`, system: p.system_name, dn: p.dn, qty: p.length_m, unit: 'm' })),
        ...D.bom.auto_fittings.map((f) => ({ item: `${f.name} (${f.size})`, system: f.system_name, dn: f.dn, qty: f.count, unit: 'cái' })),
        ...D.bom.valves_and_fittings.map((f) => ({ item: f.name, system: f.system_name, dn: f.dn, qty: f.count, unit: 'cái' })),
      ];
      sendJson(res, 200, {
        entities: D.entities,
        bom: bomRows,
        summary: {
          total_pipe_length_m: D.bom.total_pipe_length_m,
          segment_count: D.segments.length,
          auto_fittings: D.bom.total_auto_fittings,
          explicit_fittings: D.bom.total_valves_and_fittings,
        },
      });
      return;
    }
    if (req.method === 'GET' && u.pathname === '/api/pipe-iso.xlsx') {
      const sys = u.searchParams.get('system') || 'FIRE';
      const view = u.searchParams.get('view') || 'NE';
      const pipes = SAMPLE_ISO_PIPES.map((p) => ({ ...p, system: sys }));
      const fittings = SAMPLE_ISO_FITTINGS.map((f) => ({ ...f, system: sys }));
      const D = pipeIsoDesign({ pipes, fittings, mode: '2d_iso', view_direction: view, lang: 'vi' });
      sendXlsx(res, `pipe-isometric-${sys.toLowerCase()}.xlsx`, pipeIsoWorkbook(D));
      return;
    }
    if (req.method === 'POST' && u.pathname === '/api/fire-calc') {
      const body = await readJsonBody(req);
      sendJson(res, 200, fireCalc({ ...body, lang: 'vi' }));
      return;
    }
    if (req.method === 'GET' && u.pathname === '/api/fire-calc.xlsx') {
      const hz = u.searchParams.get('hazard') || '2';
      const C = fireCalc({
        occupancy: u.searchParams.get('occupancy') || 'office',
        storeys: Number(u.searchParams.get('storeys') || 8),
        area: Number(u.searchParams.get('area') || 4000),
        ceiling_height: Number(u.searchParams.get('ceiling_height') || 3.2),
        hazard: hz.includes('.') ? hz : Number(hz),
        extinguisher_hazard: u.searchParams.get('extinguisher_hazard') || 'medium',
        lang: 'vi',
      });
      sendXlsx(res, 'fire-calc-qcvn06.xlsx', fireCalcWorkbook(C));
      return;
    }
    if (req.method === 'POST' && u.pathname === '/api/drainage-calc') {
      const body = await readJsonBody(req);
      sendJson(res, 200, externalDrainageCalc(body));
      return;
    }
    res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
    res.end('Not Found');
  } catch (err) {
    sendJson(res, 400, { error: err?.message || String(err) });
  }
});

server.listen(PORT, '0.0.0.0', () => {
  console.log(`[autocad-mcp-workbench] Listening on http://0.0.0.0:${PORT}`);
});
