const HTML = `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Cloudflare Firewall Rules Generator</title>
  <meta name="description" content="Upload XLSX or CSV files and instantly generate Cloudflare WAF firewall rule expressions." />
  <link rel="preconnect" href="https://fonts.googleapis.com" />
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700;800&family=JetBrains+Mono:wght@400;500&display=swap" rel="stylesheet" />
  <!-- SheetJS for Excel parsing -->
  <script src="https://cdn.sheetjs.com/xlsx-0.20.1/package/dist/xlsx.full.min.js"></script>
  <!-- Papa Parse for CSV -->
  <script src="https://cdnjs.cloudflare.com/ajax/libs/PapaParse/5.4.1/papaparse.min.js"></script>
  <style>
    :root {
      --bg-primary: #0a0c14;
      --bg-secondary: #0f1220;
      --bg-card: #141828;
      --bg-card-hover: #1a2035;
      --bg-input: #0d1020;
      --border: #1e2540;
      --border-bright: #2a3560;
      --accent-orange: #f6821f;
      --accent-orange-dim: rgba(246,130,31,0.12);
      --accent-orange-glow: rgba(246,130,31,0.3);
      --accent-blue: #4d9fff;
      --accent-blue-dim: rgba(77,159,255,0.1);
      --accent-green: #23d18b;
      --accent-green-dim: rgba(35,209,139,0.1);
      --accent-red: #f87171;
      --accent-red-dim: rgba(248,113,113,0.1);
      --accent-purple: #a78bfa;
      --accent-purple-dim: rgba(167,139,250,0.1);
      --text-primary: #e8eaf6;
      --text-secondary: #8892b3;
      --text-muted: #4a5580;
      --radius-sm: 8px;
      --radius-md: 12px;
      --radius-lg: 16px;
      --radius-xl: 24px;
    }

    * { box-sizing: border-box; margin: 0; padding: 0; }

    body {
      font-family: 'Inter', sans-serif;
      background: var(--bg-primary);
      color: var(--text-primary);
      min-height: 100vh;
      overflow-x: hidden;
    }

    /* Animated background grid */
    body::before {
      content: '';
      position: fixed;
      inset: 0;
      background-image:
        linear-gradient(rgba(246,130,31,0.03) 1px, transparent 1px),
        linear-gradient(90deg, rgba(246,130,31,0.03) 1px, transparent 1px);
      background-size: 40px 40px;
      pointer-events: none;
      z-index: 0;
    }

    body::after {
      content: '';
      position: fixed;
      top: -200px; left: -200px;
      width: 600px; height: 600px;
      background: radial-gradient(circle, rgba(246,130,31,0.06) 0%, transparent 70%);
      pointer-events: none;
      z-index: 0;
      animation: drift 15s ease-in-out infinite alternate;
    }

    @keyframes drift {
      from { transform: translate(0, 0); }
      to { transform: translate(100px, 80px); }
    }

    .container {
      max-width: 1100px;
      margin: 0 auto;
      padding: 0 24px 80px;
      position: relative;
      z-index: 1;
    }

    /* ── HEADER ── */
    header {
      display: flex;
      align-items: center;
      gap: 16px;
      padding: 32px 0 40px;
      border-bottom: 1px solid var(--border);
      margin-bottom: 40px;
    }

    .logo {
      display: flex;
      align-items: center;
      justify-content: center;
      width: 52px; height: 52px;
      background: linear-gradient(135deg, #f6821f, #ff5400);
      border-radius: var(--radius-md);
      box-shadow: 0 0 30px rgba(246,130,31,0.4);
      font-size: 24px;
      flex-shrink: 0;
    }

    .header-text h1 {
      font-size: 22px;
      font-weight: 700;
      letter-spacing: -0.3px;
      background: linear-gradient(135deg, #ffffff 30%, #f6821f);
      -webkit-background-clip: text;
      -webkit-text-fill-color: transparent;
      background-clip: text;
    }

    .header-text p {
      font-size: 13px;
      color: var(--text-secondary);
      margin-top: 2px;
    }

    .badge {
      margin-left: auto;
      padding: 6px 14px;
      background: var(--accent-orange-dim);
      border: 1px solid var(--accent-orange-glow);
      border-radius: 100px;
      font-size: 12px;
      font-weight: 600;
      color: var(--accent-orange);
      letter-spacing: 0.5px;
    }

    /* ── GRID LAYOUT ── */
    .main-grid {
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 24px;
      margin-bottom: 24px;
    }

    @media (max-width: 768px) {
      .main-grid { grid-template-columns: 1fr; }
    }

    /* ── CARDS ── */
    .card {
      background: var(--bg-card);
      border: 1px solid var(--border);
      border-radius: var(--radius-lg);
      padding: 24px;
      transition: border-color 0.2s, box-shadow 0.2s;
    }

    .card:hover {
      border-color: var(--border-bright);
    }

    .card-header {
      display: flex;
      align-items: center;
      gap: 10px;
      margin-bottom: 20px;
    }

    .card-icon {
      width: 36px; height: 36px;
      border-radius: var(--radius-sm);
      display: flex; align-items: center; justify-content: center;
      font-size: 16px;
      flex-shrink: 0;
    }

    .card-icon.orange { background: var(--accent-orange-dim); }
    .card-icon.blue { background: var(--accent-blue-dim); }
    .card-icon.green { background: var(--accent-green-dim); }
    .card-icon.purple { background: var(--accent-purple-dim); }

    .card-title {
      font-size: 14px;
      font-weight: 600;
      color: var(--text-primary);
    }

    .card-subtitle {
      font-size: 12px;
      color: var(--text-secondary);
      margin-top: 2px;
    }

    /* ── UPLOAD ZONE ── */
    .upload-zone {
      border: 2px dashed var(--border-bright);
      border-radius: var(--radius-md);
      padding: 48px 24px;
      text-align: center;
      cursor: pointer;
      transition: all 0.2s;
      position: relative;
      background: var(--bg-input);
    }

    .upload-zone:hover,
    .upload-zone.drag-over {
      border-color: var(--accent-orange);
      background: var(--accent-orange-dim);
      box-shadow: 0 0 30px rgba(246,130,31,0.1);
    }

    .upload-zone input[type=file] {
      position: absolute;
      inset: 0;
      opacity: 0;
      cursor: pointer;
      width: 100%;
      height: 100%;
    }

    .upload-icon {
      font-size: 40px;
      line-height: 1;
      margin-bottom: 12px;
      display: block;
    }

    .upload-zone h3 {
      font-size: 15px;
      font-weight: 600;
      margin-bottom: 6px;
      color: var(--text-primary);
    }

    .upload-zone p {
      font-size: 12px;
      color: var(--text-secondary);
    }

    .file-types {
      display: flex;
      justify-content: center;
      gap: 8px;
      margin-top: 16px;
    }

    .file-type-pill {
      padding: 4px 10px;
      border-radius: 100px;
      font-size: 11px;
      font-weight: 600;
      border: 1px solid;
    }

    .file-type-pill.xlsx {
      color: #23d18b;
      border-color: rgba(35,209,139,0.3);
      background: rgba(35,209,139,0.08);
    }

    .file-type-pill.csv {
      color: #4d9fff;
      border-color: rgba(77,159,255,0.3);
      background: rgba(77,159,255,0.08);
    }

    /* ── OPTIONS ── */
    .options-grid {
      display: grid;
      gap: 14px;
    }

    .option-row {
      display: flex;
      flex-direction: column;
      gap: 6px;
    }

    .option-label {
      font-size: 12px;
      font-weight: 500;
      color: var(--text-secondary);
      letter-spacing: 0.3px;
    }

    select, input[type=text] {
      width: 100%;
      padding: 10px 14px;
      background: var(--bg-input);
      border: 1px solid var(--border);
      border-radius: var(--radius-sm);
      color: var(--text-primary);
      font-size: 13px;
      font-family: 'Inter', sans-serif;
      outline: none;
      transition: border-color 0.2s, box-shadow 0.2s;
      appearance: none;
    }

    select:focus, input[type=text]:focus {
      border-color: var(--accent-orange);
      box-shadow: 0 0 0 3px rgba(246,130,31,0.1);
    }

    select {
      cursor: pointer;
      background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='12' height='8' viewBox='0 0 12 8'%3E%3Cpath d='M1 1l5 5 5-5' stroke='%238892b3' stroke-width='1.5' fill='none' stroke-linecap='round'/%3E%3C/svg%3E");
      background-repeat: no-repeat;
      background-position: right 12px center;
      padding-right: 36px;
    }

    /* Toggle switch */
    .toggle-row {
      display: flex;
      align-items: center;
      justify-content: space-between;
      padding: 10px 14px;
      background: var(--bg-input);
      border: 1px solid var(--border);
      border-radius: var(--radius-sm);
    }

    .toggle-label-text {
      font-size: 13px;
      color: var(--text-secondary);
    }

    .toggle {
      position: relative;
      width: 40px; height: 22px;
      flex-shrink: 0;
    }

    .toggle input { opacity: 0; width: 0; height: 0; }

    .toggle-slider {
      position: absolute;
      inset: 0;
      background: var(--border-bright);
      border-radius: 11px;
      cursor: pointer;
      transition: 0.2s;
    }

    .toggle-slider::before {
      content: '';
      position: absolute;
      width: 16px; height: 16px;
      left: 3px; top: 3px;
      background: #fff;
      border-radius: 50%;
      transition: 0.2s;
    }

    .toggle input:checked + .toggle-slider {
      background: var(--accent-orange);
    }

    .toggle input:checked + .toggle-slider::before {
      transform: translateX(18px);
    }

    /* ── STATS BAR ── */
    .stats-bar {
      display: none;
      grid-template-columns: repeat(4, 1fr);
      gap: 12px;
      margin-bottom: 24px;
    }

    .stats-bar.visible { display: grid; }

    .stat-card {
      background: var(--bg-card);
      border: 1px solid var(--border);
      border-radius: var(--radius-md);
      padding: 16px 20px;
      display: flex;
      align-items: center;
      gap: 12px;
    }

    .stat-icon {
      font-size: 20px;
    }

    .stat-value {
      font-size: 22px;
      font-weight: 700;
      color: var(--text-primary);
      line-height: 1;
    }

    .stat-desc {
      font-size: 11px;
      color: var(--text-secondary);
      margin-top: 2px;
    }

    /* ── DATA PREVIEW TABLE ── */
    .full-card {
      background: var(--bg-card);
      border: 1px solid var(--border);
      border-radius: var(--radius-lg);
      margin-bottom: 24px;
      overflow: hidden;
    }

    .full-card-header {
      display: flex;
      align-items: center;
      justify-content: space-between;
      padding: 18px 24px;
      border-bottom: 1px solid var(--border);
    }

    .full-card-header h2 {
      font-size: 14px;
      font-weight: 600;
      color: var(--text-primary);
      display: flex;
      align-items: center;
      gap: 8px;
    }

    .table-wrapper {
      overflow-x: auto;
      max-height: 320px;
      overflow-y: auto;
    }

    table {
      width: 100%;
      border-collapse: collapse;
      font-size: 13px;
    }

    thead th {
      padding: 12px 16px;
      text-align: left;
      font-size: 11px;
      font-weight: 600;
      text-transform: uppercase;
      letter-spacing: 0.5px;
      color: var(--text-muted);
      background: var(--bg-secondary);
      border-bottom: 1px solid var(--border);
      position: sticky;
      top: 0;
      white-space: nowrap;
    }

    tbody tr {
      border-bottom: 1px solid var(--border);
      transition: background 0.15s;
    }

    tbody tr:last-child { border-bottom: none; }
    tbody tr:hover { background: var(--bg-card-hover); }

    tbody td {
      padding: 10px 16px;
      color: var(--text-secondary);
      white-space: nowrap;
    }

    tbody td:first-child {
      color: var(--text-primary);
      font-family: 'JetBrains Mono', monospace;
      font-size: 12px;
    }

    .method-badge {
      display: inline-block;
      padding: 2px 8px;
      border-radius: 4px;
      font-size: 11px;
      font-weight: 600;
      font-family: 'JetBrains Mono', monospace;
    }

    .method-GET    { background: rgba(35,209,139,0.1);  color: #23d18b; }
    .method-POST   { background: rgba(77,159,255,0.1);  color: #4d9fff; }
    .method-PUT    { background: rgba(251,191,36,0.1);  color: #fbbf24; }
    .method-DELETE { background: rgba(248,113,113,0.1); color: #f87171; }
    .method-HEAD   { background: rgba(167,139,250,0.1); color: #a78bfa; }
    .method-OPTIONS{ background: rgba(52,211,153,0.1);  color: #34d399; }
    .method-PATCH  { background: rgba(251,146,60,0.1);  color: #fb923c; }

    .bool-true  { color: var(--accent-green); font-weight: 600; font-size: 11px; }
    .bool-false { color: var(--text-muted);   font-weight: 600; font-size: 11px; }

    /* ── EXPRESSION OUTPUT ── */
    .expression-section {
      display: none;
    }

    .expression-section.visible {
      display: block;
    }

    .expression-block {
      position: relative;
      margin-bottom: 16px;
    }

    .expression-toolbar {
      display: flex;
      align-items: center;
      justify-content: space-between;
      padding: 10px 16px;
      background: var(--bg-secondary);
      border: 1px solid var(--border);
      border-bottom: none;
      border-radius: var(--radius-md) var(--radius-md) 0 0;
    }

    .expression-toolbar-left {
      display: flex;
      align-items: center;
      gap: 10px;
    }

    .expr-name {
      font-size: 13px;
      font-weight: 600;
      color: var(--text-primary);
    }

    .action-badge {
      padding: 3px 10px;
      border-radius: 100px;
      font-size: 11px;
      font-weight: 600;
    }

    .action-block    { background: rgba(248,113,113,0.15); color: #f87171; }
    .action-allow    { background: rgba(35,209,139,0.15);  color: #23d18b; }
    .action-challenge{ background: rgba(251,191,36,0.15);  color: #fbbf24; }
    .action-jschallenge { background: rgba(167,139,250,0.15); color: #a78bfa; }
    .action-skip     { background: rgba(77,159,255,0.15);  color: #4d9fff; }

    .expression-code {
      background: #080b14;
      border: 1px solid var(--border);
      border-radius: 0 0 var(--radius-md) var(--radius-md);
      padding: 16px 20px;
      font-family: 'JetBrains Mono', monospace;
      font-size: 12px;
      color: #c9d1e0;
      line-height: 1.7;
      white-space: pre-wrap;
      word-break: break-all;
      position: relative;
    }

    .expression-code .kw { color: #f6821f; }
    .expression-code .op { color: #4d9fff; }
    .expression-code .val { color: #23d18b; }
    .expression-code .fn { color: #a78bfa; }

    .copy-btn {
      padding: 6px 14px;
      background: var(--bg-card);
      border: 1px solid var(--border);
      border-radius: var(--radius-sm);
      color: var(--text-secondary);
      font-size: 12px;
      font-weight: 500;
      cursor: pointer;
      transition: all 0.2s;
      display: flex;
      align-items: center;
      gap: 6px;
      font-family: 'Inter', sans-serif;
    }

    .copy-btn:hover {
      background: var(--accent-orange-dim);
      border-color: var(--accent-orange);
      color: var(--accent-orange);
    }

    .copy-btn.copied {
      background: var(--accent-green-dim);
      border-color: var(--accent-green);
      color: var(--accent-green);
    }

    /* ── GENERATE BUTTON ── */
    .generate-btn {
      width: 100%;
      padding: 14px 24px;
      background: linear-gradient(135deg, #f6821f, #ff5400);
      border: none;
      border-radius: var(--radius-md);
      color: #fff;
      font-size: 15px;
      font-weight: 700;
      font-family: 'Inter', sans-serif;
      cursor: pointer;
      transition: all 0.2s;
      display: flex;
      align-items: center;
      justify-content: center;
      gap: 10px;
      box-shadow: 0 4px 24px rgba(246,130,31,0.35);
      letter-spacing: 0.3px;
    }

    .generate-btn:hover {
      transform: translateY(-2px);
      box-shadow: 0 8px 32px rgba(246,130,31,0.5);
    }

    .generate-btn:active { transform: translateY(0); }
    .generate-btn:disabled {
      opacity: 0.4;
      cursor: not-allowed;
      transform: none;
      box-shadow: none;
    }

    /* ── EXPORT BUTTONS ── */
    .export-row {
      display: flex;
      gap: 10px;
      flex-wrap: wrap;
    }

    .export-btn {
      padding: 8px 18px;
      border-radius: var(--radius-sm);
      font-size: 13px;
      font-weight: 600;
      font-family: 'Inter', sans-serif;
      cursor: pointer;
      transition: all 0.2s;
      border: 1px solid;
      display: flex;
      align-items: center;
      gap: 6px;
    }

    .export-btn.json {
      background: var(--accent-blue-dim);
      border-color: rgba(77,159,255,0.3);
      color: var(--accent-blue);
    }
    .export-btn.json:hover { background: rgba(77,159,255,0.2); }

    .export-btn.text {
      background: var(--accent-green-dim);
      border-color: rgba(35,209,139,0.3);
      color: var(--accent-green);
    }
    .export-btn.text:hover { background: rgba(35,209,139,0.2); }

    .export-btn.copyall {
      background: var(--accent-orange-dim);
      border-color: var(--accent-orange-glow);
      color: var(--accent-orange);
    }
    .export-btn.copyall:hover { background: rgba(246,130,31,0.2); }

    /* ── EMPTY STATE ── */
    .empty-state {
      text-align: center;
      padding: 60px 24px;
      color: var(--text-muted);
    }

    .empty-state .icon { font-size: 48px; margin-bottom: 16px; opacity: 0.5; }
    .empty-state p { font-size: 14px; }

    /* ── PROGRESS BAR ── */
    .progress-bar-wrap {
      display: none;
      height: 3px;
      background: var(--border);
      border-radius: 2px;
      overflow: hidden;
      margin-top: 12px;
    }

    .progress-bar-wrap.visible { display: block; }

    .progress-bar-inner {
      height: 100%;
      background: linear-gradient(90deg, #f6821f, #ff5400);
      border-radius: 2px;
      animation: progress 0.8s ease-in-out;
    }

    @keyframes progress {
      from { width: 0; }
      to { width: 100%; }
    }

    /* ── FILE INFO ── */
    .file-info {
      display: none;
      align-items: center;
      gap: 10px;
      padding: 10px 14px;
      background: var(--bg-input);
      border: 1px solid var(--accent-green);
      border-radius: var(--radius-sm);
      margin-top: 12px;
    }

    .file-info.visible { display: flex; }
    .file-info-icon { font-size: 18px; }
    .file-info-name { font-size: 13px; font-weight: 500; color: var(--accent-green); }
    .file-info-size { font-size: 11px; color: var(--text-muted); margin-left: auto; }

    /* ── SCROLLBAR ── */
    ::-webkit-scrollbar { width: 6px; height: 6px; }
    ::-webkit-scrollbar-track { background: transparent; }
    ::-webkit-scrollbar-thumb { background: var(--border-bright); border-radius: 3px; }
    ::-webkit-scrollbar-thumb:hover { background: var(--text-muted); }

    /* ── TOAST ── */
    .toast {
      position: fixed;
      bottom: 32px; right: 32px;
      padding: 12px 20px;
      background: var(--bg-card-hover);
      border: 1px solid var(--accent-green);
      border-radius: var(--radius-md);
      font-size: 13px;
      font-weight: 500;
      color: var(--accent-green);
      box-shadow: 0 8px 32px rgba(0,0,0,0.4);
      z-index: 9999;
      transform: translateY(20px);
      opacity: 0;
      transition: all 0.3s cubic-bezier(0.34,1.56,0.64,1);
      display: flex;
      align-items: center;
      gap: 8px;
    }

    .toast.show {
      transform: translateY(0);
      opacity: 1;
    }

    /* Group Rule mode */
    .rule-group-label {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      padding: 3px 10px;
      border-radius: 4px;
      font-size: 11px;
      font-weight: 600;
      background: rgba(167,139,250,0.1);
      color: #a78bfa;
      margin-left: 8px;
    }

    .row-count {
      font-size: 12px;
      color: var(--text-muted);
    }

    /* ── VALIDATOR & DEPLOY PANELS ── */
    .panel-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 24px; margin-bottom: 24px; }
    @media (max-width: 860px) { .panel-grid { grid-template-columns: 1fr; } }
    .panel-section { display: none; }
    .panel-section.visible { display: block; }
    .api-input-group { display: flex; flex-direction: column; gap: 10px; margin-bottom: 14px; }

    textarea {
      width: 100%; padding: 10px 14px;
      background: var(--bg-input); border: 1px solid var(--border);
      border-radius: var(--radius-sm); color: var(--text-primary);
      font-size: 12px; font-family: 'JetBrains Mono', monospace;
      resize: vertical; min-height: 80px; outline: none;
      transition: border-color 0.2s;
    }
    textarea:focus { border-color: var(--accent-orange); }

    input[type=password] {
      width: 100%; padding: 10px 14px;
      background: var(--bg-input); border: 1px solid var(--border);
      border-radius: var(--radius-sm); color: var(--text-primary);
      font-size: 13px; font-family: 'Inter', sans-serif;
      outline: none; transition: border-color 0.2s;
    }
    input[type=password]:focus { border-color: var(--accent-orange); box-shadow: 0 0 0 3px rgba(246,130,31,0.1); }

    .action-btn {
      padding: 10px 20px; border-radius: var(--radius-sm);
      font-size: 13px; font-weight: 600; font-family: 'Inter', sans-serif;
      cursor: pointer; transition: all 0.2s; border: none;
      display: inline-flex; align-items: center; gap: 8px;
    }
    .action-btn.blue {
      background: linear-gradient(135deg, #3b82f6, #1d4ed8);
      color: #fff; box-shadow: 0 3px 16px rgba(59,130,246,0.35);
    }
    .action-btn.blue:hover { transform: translateY(-1px); box-shadow: 0 6px 24px rgba(59,130,246,0.5); }
    .action-btn.green {
      background: linear-gradient(135deg, #10b981, #059669);
      color: #fff; box-shadow: 0 3px 16px rgba(16,185,129,0.35);
    }
    .action-btn.green:hover { transform: translateY(-1px); box-shadow: 0 6px 24px rgba(16,185,129,0.5); }
    .action-btn:disabled { opacity: 0.4; cursor: not-allowed; transform: none !important; box-shadow: none !important; }

    .val-result-list { display: flex; flex-direction: column; gap: 8px; margin-top: 14px; }
    .val-item {
      padding: 10px 14px; border-radius: var(--radius-sm);
      border: 1px solid var(--border); background: var(--bg-input);
      font-size: 12px; display: flex; align-items: flex-start; gap: 10px;
    }
    .val-item.ok  { border-color: rgba(35,209,139,0.4); background: rgba(35,209,139,0.05); }
    .val-item.err { border-color: rgba(248,113,113,0.4); background: rgba(248,113,113,0.05); }
    .val-item.pending { opacity: 0.6; }
    .val-icon { font-size: 14px; flex-shrink: 0; margin-top: 1px; }
    .val-text { flex: 1; }
    .val-name { font-weight: 600; color: var(--text-primary); margin-bottom: 2px; font-family: 'Inter', sans-serif; font-size: 12px; }
    .val-msg { color: var(--text-secondary); word-break: break-word; font-family: 'JetBrains Mono', monospace; }
    .val-msg.ok-msg  { color: var(--accent-green); }
    .val-msg.err-msg { color: var(--accent-red); }

    .deploy-log {
      background: #080b14; border: 1px solid var(--border); border-radius: var(--radius-sm);
      padding: 14px 16px; margin-top: 14px; max-height: 200px; overflow-y: auto;
      font-family: 'JetBrains Mono', monospace; font-size: 12px; line-height: 1.7;
    }
    .log-line.info  { color: var(--accent-blue); }
    .log-line.ok    { color: var(--accent-green); }
    .log-line.error { color: var(--accent-red); }
    .log-line.warn  { color: #fbbf24; }
    .log-line.muted { color: var(--text-muted); }

    .spin { display: inline-block; animation: spin 0.8s linear infinite; }
    @keyframes spin { to { transform: rotate(360deg); } }

    .info-tip {
      font-size: 11px; color: var(--text-muted); padding: 8px 12px;
      background: var(--bg-input); border-radius: var(--radius-sm);
      border-left: 3px solid var(--accent-orange); margin-bottom: 12px; line-height: 1.6;
    }
  </style>
</head>
<body>

<div id="toast" class="toast">✅ Copied to clipboard!</div>

<div class="container">

  <!-- HEADER -->
  <header>
    <div class="logo">🔥</div>
    <div class="header-text">
      <h1>Cloudflare Firewall Rules Generator</h1>
      <p>Upload XLSX / CSV → Generate WAF expression strings instantly</p>
    </div>
    <div class="badge">CF WAF</div>
  </header>

  <!-- TOP GRID: Upload + Options -->
  <div class="main-grid">

    <!-- Upload Card -->
    <div class="card">
      <div class="card-header">
        <div class="card-icon orange">📂</div>
        <div>
          <div class="card-title">Upload File</div>
          <div class="card-subtitle">XLSX or CSV with URI, Method, regex columns</div>
        </div>
      </div>

      <div class="upload-zone" id="uploadZone">
        <input type="file" id="fileInput" accept=".xlsx,.xls,.csv" />
        <span class="upload-icon">⬆️</span>
        <h3>Drop your file here</h3>
        <p>or click to browse</p>
        <div class="file-types">
          <span class="file-type-pill xlsx">XLSX</span>
          <span class="file-type-pill csv">CSV</span>
        </div>
      </div>

      <div class="file-info" id="fileInfo">
        <span class="file-info-icon">📄</span>
        <span class="file-info-name" id="fileName">file.xlsx</span>
        <span class="file-info-size" id="fileSize">0 KB</span>
      </div>

      <div class="progress-bar-wrap" id="progressBar">
        <div class="progress-bar-inner"></div>
      </div>
    </div>

    <!-- Options Card -->
    <div class="card">
      <div class="card-header">
        <div class="card-icon blue">⚙️</div>
        <div>
          <div class="card-title">Rule Options</div>
          <div class="card-subtitle">Configure how expressions are generated</div>
        </div>
      </div>

      <div class="options-grid">

        <div class="option-row">
          <label class="option-label">Rule Name Prefix</label>
          <input type="text" id="rulePrefix" placeholder="e.g. Allow-URI-Method" value="Allow-URI-Method" />
        </div>

        <div class="option-row">
          <label class="option-label">Default Action</label>
          <select id="actionSelect">
            <option value="allow">✅ Allow</option>
            <option value="block">🚫 Block</option>
            <option value="challenge">🔒 Managed Challenge</option>
            <option value="js_challenge">⚡ JS Challenge</option>
            <option value="skip">⏭️ Skip</option>
          </select>
        </div>

        <div class="option-row">
          <label class="option-label">Row Combining Mode</label>
          <select id="combineMode">
            <option value="single">Single rule (OR all rows)</option>
            <option value="bymethod">Group by HTTP Method</option>
            <option value="each">One rule per row</option>
          </select>
        </div>

        <div class="toggle-row">
          <span class="toggle-label-text">Include comment header</span>
          <label class="toggle">
            <input type="checkbox" id="includeComment" checked />
            <span class="toggle-slider"></span>
          </label>
        </div>

        <div class="toggle-row">
          <span class="toggle-label-text">Wrap in parentheses</span>
          <label class="toggle">
            <input type="checkbox" id="wrapParens" checked />
            <span class="toggle-slider"></span>
          </label>
        </div>

      </div>
    </div>
  </div>

  <!-- GENERATE BUTTON -->
  <button class="generate-btn" id="generateBtn" disabled>
    <span>⚡</span> Generate Firewall Rules
  </button>

  <!-- STATS BAR -->
  <div class="stats-bar" id="statsBar">
    <div class="stat-card">
      <span class="stat-icon">📋</span>
      <div>
        <div class="stat-value" id="statRows">0</div>
        <div class="stat-desc">Total Rows</div>
      </div>
    </div>
    <div class="stat-card">
      <span class="stat-icon">🔗</span>
      <div>
        <div class="stat-value" id="statURIs">0</div>
        <div class="stat-desc">Unique URIs</div>
      </div>
    </div>
    <div class="stat-card">
      <span class="stat-icon">🛠️</span>
      <div>
        <div class="stat-value" id="statMethods">0</div>
        <div class="stat-desc">Unique Methods</div>
      </div>
    </div>
    <div class="stat-card">
      <span class="stat-icon">📝</span>
      <div>
        <div class="stat-value" id="statRules">0</div>
        <div class="stat-desc">Rules Generated</div>
      </div>
    </div>
  </div>

  <!-- DATA PREVIEW -->
  <div class="full-card" id="previewCard" style="display:none">
    <div class="full-card-header">
      <h2>📊 Data Preview <span class="row-count" id="previewRowCount"></span></h2>
      <button class="copy-btn" onclick="document.getElementById('previewCard').style.display='none'; document.getElementById('showPreviewBtn').style.display='inline-flex'">✕ Hide</button>
    </div>
    <div class="table-wrapper">
      <table id="previewTable">
        <thead id="previewHead"></thead>
        <tbody id="previewBody"></tbody>
      </table>
    </div>
  </div>

  <!-- EXPRESSION OUTPUT -->
  <div class="expression-section" id="expressionSection">

    <div class="full-card">
      <div class="full-card-header">
        <h2>🔥 Generated Expressions</h2>
        <div class="export-row">
          <button class="copy-btn" id="showPreviewBtn" onclick="document.getElementById('previewCard').style.display='block'; this.style.display='none'">👁️ Preview Data</button>
          <button class="export-btn copyall" onclick="copyAllExpressions()">📋 Copy All</button>
          <button class="export-btn json" onclick="exportJSON()">⬇️ Export JSON</button>
          <button class="export-btn text" onclick="exportText()">⬇️ Export TXT</button>
        </div>
      </div>

      <div id="expressionOutput" style="padding: 20px;"></div>

    </div>
  </div>

  <!-- VALIDATOR + DEPLOY PANELS -->
  <div class="panel-section" id="panelSection">
    <div class="panel-grid">

      <!-- Expression Validator -->
      <div class="card">
        <div class="card-header">
          <div class="card-icon blue">✅</div>
          <div>
            <div class="card-title">Expression Validator</div>
            <div class="card-subtitle">Check expressions against Cloudflare API</div>
          </div>
        </div>
        <div class="info-tip">🔑 Requires API Token with <strong>Zone / Firewall Services / Read</strong> permission.</div>
        <div class="api-input-group">
          <div class="option-row">
            <label class="option-label">Zone ID</label>
            <input type="text" id="valZoneId" placeholder="e.g. 7c8eabc123…" autocomplete="off" />
          </div>
          <div class="option-row">
            <label class="option-label">API Token</label>
            <input type="password" id="valApiToken" placeholder="Cloudflare API Token…" autocomplete="off" />
          </div>
        </div>
        <button class="action-btn blue" id="validateBtn" onclick="validateAllExpressions()" disabled>🔍 Validate All Rules</button>
        <div class="val-result-list" id="valResultList"></div>
      </div>

      <!-- Direct Deploy -->
      <div class="card">
        <div class="card-header">
          <div class="card-icon green">🚀</div>
          <div>
            <div class="card-title">Direct Deploy</div>
            <div class="card-subtitle">Push rules to Cloudflare WAF via API</div>
          </div>
        </div>
        <div class="info-tip">🔑 Requires API Token with <strong>Zone / Firewall Services / Edit</strong> permission.<br>⚠️ <strong>Warning:</strong> This replaces the current custom WAF ruleset phase.</div>
        <div class="api-input-group">
          <div class="option-row">
            <label class="option-label">Zone ID</label>
            <input type="text" id="deployZoneId" placeholder="e.g. 7c8eabc123…" autocomplete="off" />
          </div>
          <div class="option-row">
            <label class="option-label">API Token</label>
            <input type="password" id="deployApiToken" placeholder="Cloudflare API Token…" autocomplete="off" />
          </div>
          <div class="option-row">
            <label class="option-label">Ruleset Description</label>
            <input type="text" id="deployDesc" value="Generated by CF Rules Generator" />
          </div>
        </div>
        <button class="action-btn green" id="deployBtn" onclick="deployRules()" disabled>🚀 Deploy to Cloudflare</button>
        <div class="deploy-log" id="deployLog" style="display:none"></div>
      </div>

    </div>
  </div>

</div>

<script>
let parsedRows = [];
let generatedRules = [];

// ── FILE HANDLING ──
const fileInput = document.getElementById('fileInput');
const uploadZone = document.getElementById('uploadZone');
const generateBtn = document.getElementById('generateBtn');

uploadZone.addEventListener('dragover', (e) => { e.preventDefault(); uploadZone.classList.add('drag-over'); });
uploadZone.addEventListener('dragleave', () => uploadZone.classList.remove('drag-over'));
uploadZone.addEventListener('drop', (e) => {
  e.preventDefault();
  uploadZone.classList.remove('drag-over');
  if (e.dataTransfer.files[0]) handleFile(e.dataTransfer.files[0]);
});

fileInput.addEventListener('change', () => {
  if (fileInput.files[0]) handleFile(fileInput.files[0]);
});

function handleFile(file) {
  const ext = file.name.split('.').pop().toLowerCase();

  const bar = document.getElementById('progressBar');
  bar.classList.add('visible');
  setTimeout(() => bar.classList.remove('visible'), 900);

  const info = document.getElementById('fileInfo');
  document.getElementById('fileName').textContent = file.name;
  document.getElementById('fileSize').textContent = formatBytes(file.size);
  info.classList.add('visible');

  if (ext === 'csv') {
    Papa.parse(file, {
      header: true,
      skipEmptyLines: true,
      complete: (result) => {
        parsedRows = normalizeRows(result.data);
        renderPreview();
        generateBtn.disabled = false;
      }
    });
  } else if (ext === 'xlsx' || ext === 'xls') {
    const reader = new FileReader();
    reader.onload = (e) => {
      const wb = XLSX.read(e.target.result, { type: 'binary' });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const data = XLSX.utils.sheet_to_json(ws, { defval: '' });
      parsedRows = normalizeRows(data);
      renderPreview();
      generateBtn.disabled = false;
    };
    reader.readAsBinaryString(file);
  } else {
    showToast('❌ Unsupported file type!', '#f87171');
  }
}

// ── NORMALIZE ──
function normalizeRows(data) {
  return data.map(row => {
    // Case-insensitive key lookup
    const keys = Object.keys(row);
    const get = (name) => {
      const k = keys.find(k => k.trim().toLowerCase() === name.toLowerCase());
      return k ? String(row[k]).trim() : '';
    };
    return {
      uri: get('uri') || get('path') || get('url'),
      method: (get('method') || get('http_method')).toUpperCase(),
      regex: ['true','yes','1'].includes(get('regex').toLowerCase()),
    };
  }).filter(r => r.uri || r.method);
}

// ── PREVIEW TABLE ──
function renderPreview() {
  const head = document.getElementById('previewHead');
  const body = document.getElementById('previewBody');
  const card = document.getElementById('previewCard');
  const count = document.getElementById('previewRowCount');

  head.innerHTML = '<tr><th>#</th><th>URI</th><th>Method</th><th>Regex</th></tr>';
  body.innerHTML = '';

  parsedRows.slice(0, 200).forEach((row, i) => {
    const methodClass = 'method-' + (row.method || 'OTHER');
    const tr = document.createElement('tr');
    tr.innerHTML = \`
      <td style="color:var(--text-muted)">\${i+1}</td>
      <td>\${escHtml(row.uri)}</td>
      <td><span class="method-badge \${methodClass}">\${escHtml(row.method)}</span></td>
      <td><span class="\${row.regex ? 'bool-true' : 'bool-false'}">\${row.regex ? 'TRUE' : 'FALSE'}</span></td>
    \`;
    body.appendChild(tr);
  });

  count.textContent = '(' + parsedRows.length + ' rows' + (parsedRows.length > 200 ? ', showing 200' : '') + ')';
  card.style.display = 'block';
}

// ── GENERATE ──
document.getElementById('generateBtn').addEventListener('click', generateRules);

function generateRules() {
  if (!parsedRows.length) return;

  const mode     = document.getElementById('combineMode').value;
  const action   = document.getElementById('actionSelect').value;
  const prefix   = document.getElementById('rulePrefix').value.trim() || 'Rule';
  const comment  = document.getElementById('includeComment').checked;
  const parens   = document.getElementById('wrapParens').checked;

  generatedRules = [];

  // Update stats
  const uniqueURIs    = new Set(parsedRows.map(r => r.uri)).size;
  const uniqueMethods = new Set(parsedRows.map(r => r.method)).size;
  document.getElementById('statRows').textContent    = parsedRows.length;
  document.getElementById('statURIs').textContent    = uniqueURIs;
  document.getElementById('statMethods').textContent = uniqueMethods;
  document.getElementById('statsBar').classList.add('visible');

  if (mode === 'single') {
    const expr = rowsToExpression(parsedRows, parens);
    generatedRules.push({ name: prefix, action, expression: expr, rows: parsedRows.length });
  } else if (mode === 'bymethod') {
    const groups = {};
    parsedRows.forEach(r => {
      const m = r.method || 'ANY';
      if (!groups[m]) groups[m] = [];
      groups[m].push(r);
    });
    Object.entries(groups).forEach(([method, rows]) => {
      const expr = rowsToExpression(rows, parens);
      generatedRules.push({ name: prefix + '-' + method, action, expression: expr, rows: rows.length });
    });
  } else {
    parsedRows.forEach((row, i) => {
      const expr = rowsToExpression([row], parens);
      generatedRules.push({ name: prefix + '-' + (i+1), action, expression: expr, rows: 1 });
    });
  }

  document.getElementById('statRules').textContent = generatedRules.length;

  // Render
  const out = document.getElementById('expressionOutput');
  out.innerHTML = '';

  generatedRules.forEach((rule, i) => {
    const actionClass = 'action-' + rule.action.replace('_','');
    const highlighted = syntaxHighlight(rule.expression);

    const block = document.createElement('div');
    block.className = 'expression-block';
    block.innerHTML = \`
      <div class="expression-toolbar">
        <div class="expression-toolbar-left">
          <span class="expr-name">\${escHtml(rule.name)}</span>
          <span class="action-badge \${actionClass}">\${rule.action.toUpperCase()}</span>
          <span class="rule-group-label">📋 \${rule.rows} row\${rule.rows!==1?'s':''}</span>
        </div>
        <button class="copy-btn" id="copybtn-\${i}" onclick="copyExpr(\${i})">📋 Copy</button>
      </div>
      <div class="expression-code" id="expr-\${i}">\${highlighted}</div>
    \`;
    out.appendChild(block);
  });

  document.getElementById('expressionSection').classList.add('visible');
  document.getElementById('expressionSection').scrollIntoView({ behavior: 'smooth', block: 'start' });
}

// ── EXPRESSION BUILDER ──
function rowsToExpression(rows, wrap) {
  const parts = rows.map(row => {
    const uriExpr   = uriToExpr(row.uri, row.regex);
    const methExpr  = row.method ? \`http.request.method eq "\${row.method}"\` : null;
    if (uriExpr && methExpr) return \`(\${uriExpr} and \${methExpr})\`;
    return uriExpr || methExpr || '';
  }).filter(Boolean);

  if (parts.length === 0) return '';
  if (parts.length === 1) return wrap ? parts[0] : parts[0].replace(/^\\(|\\)$/g,'');

  const joined = parts.join('\\n  or ');
  return wrap ? \`(\${joined})\` : joined;
}

function uriToExpr(uri, isRegex) {
  if (!uri) return null;
  if (isRegex) {
    // Treat as regex pattern
    return \`http.request.uri.path matches "\${uri}"\`;
  }
  // Wildcard pattern (Cloudflare supports wildcard operator)
  if (uri.includes('*')) {
    return \`http.request.uri.path wildcard "\${uri}"\`;
  }
  // Exact match
  return \`http.request.uri.path eq "\${uri}"\`;
}

// ── SYNTAX HIGHLIGHTING ──
function syntaxHighlight(expr) {
  return escHtml(expr)
    .replace(/\\b(and|or|not|in|matches|eq|ne|lt|gt|le|ge|contains|wildcard|starts_with|ends_with)\\b/g,
             '<span class="kw">$1</span>')
    .replace(/\\b(http\\.request\\.[a-z._]+|ip\\.geoip\\.[a-z_]+|cf\\.[a-z._]+)\\b/g,
             '<span class="fn">$1</span>')
    .replace(/"([^"]*)"/g,
             '"<span class="val">$1</span>"');
}

// ── COPY HELPERS ──
function copyExpr(i) {
  const raw = generatedRules[i].expression;
  navigator.clipboard.writeText(raw).then(() => {
    const btn = document.getElementById('copybtn-' + i);
    btn.textContent = '✅ Copied!';
    btn.classList.add('copied');
    setTimeout(() => { btn.textContent = '📋 Copy'; btn.classList.remove('copied'); }, 2000);
  });
}

function copyAllExpressions() {
  const text = generatedRules.map(r => '/* ' + r.name + ' — ' + r.action + ' */\\n' + r.expression).join('\\n\\n');
  navigator.clipboard.writeText(text).then(() => showToast('✅ All expressions copied!'));
}

// ── EXPORT ──
function exportJSON() {
  const data = {
    generated_at: new Date().toISOString(),
    tool: 'Cloudflare Firewall Rules Generator',
    rules: generatedRules.map((r, i) => ({
      id: 'rule-' + (i+1),
      description: r.name,
      action: r.action,
      expression: r.expression,
      enabled: true,
      paused: false,
      priority: i + 1
    }))
  };
  download('firewall-rules.json', JSON.stringify(data, null, 2), 'application/json');
  showToast('⬇️ JSON exported!', '#4d9fff');
}

function exportText() {
  const lines = generatedRules.map((r,i) =>
    '# Rule ' + (i+1) + ': ' + r.name + '\\n# Action: ' + r.action + '\\n' + r.expression
  );
  download('firewall-rules.txt', lines.join('\\n\\n'), 'text/plain');
  showToast('⬇️ TXT exported!', '#23d18b');
}

function download(filename, content, mime) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([content], { type: mime }));
  a.download = filename;
  a.click();
}

// ── UTILITIES ──
function formatBytes(n) {
  if (n < 1024) return n + ' B';
  if (n < 1024*1024) return (n/1024).toFixed(1) + ' KB';
  return (n/1024/1024).toFixed(1) + ' MB';
}

function escHtml(s) {
  return String(s)
    .replace(/&/g,'&amp;')
    .replace(/</g,'&lt;')
    .replace(/>/g,'&gt;')
    .replace(/"/g,'&quot;');
}

let toastTimer;
function showToast(msg, color) {
  const t = document.getElementById('toast');
  t.textContent = msg;
  t.style.borderColor = color || '#23d18b';
  t.style.color = color || '#23d18b';
  t.classList.add('show');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => t.classList.remove('show'), 2500);
}

// ── REVEAL PANELS AFTER GENERATE ──
const _origGenerate = generateRules;
generateRules = function() {
  _origGenerate();
  document.getElementById('panelSection').classList.add('visible');
  document.getElementById('validateBtn').disabled = false;
  document.getElementById('deployBtn').disabled = false;
  document.getElementById('valResultList').innerHTML = '';
  const log = document.getElementById('deployLog');
  log.style.display = 'none'; log.innerHTML = '';
};

// ── EXPRESSION VALIDATOR ──
async function validateAllExpressions() {
  const zoneId = document.getElementById('valZoneId').value.trim();
  const token  = document.getElementById('valApiToken').value.trim();
  const list   = document.getElementById('valResultList');
  const btn    = document.getElementById('validateBtn');
  if (!zoneId || !token) { showToast('Enter Zone ID and API Token', '#f87171'); return; }
  if (!generatedRules.length) { showToast('Generate rules first', '#fbbf24'); return; }

  btn.disabled = true;
  btn.innerHTML = '<span class="spin">⏳</span> Validating…';
  list.innerHTML = '';

  generatedRules.forEach((rule, i) => {
    const el = document.createElement('div');
    el.className = 'val-item pending';
    el.id = 'val-item-' + i;
    el.innerHTML = '<span class="val-icon">⏳</span><div class="val-text"><div class="val-name">' + escHtml(rule.name) + '</div><div class="val-msg">Waiting…</div></div>';
    list.appendChild(el);
  });

  let ok = 0, err = 0;
  for (let i = 0; i < generatedRules.length; i++) {
    const rule = generatedRules[i];
    const el   = document.getElementById('val-item-' + i);
    try {
      const res  = await fetch('/api/validate', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ zoneId, token, expression: rule.expression })
      });
      const data = await res.json();
      if (data.success) {
        el.className = 'val-item ok';
        el.innerHTML = '<span class="val-icon">✅</span><div class="val-text"><div class="val-name">' + escHtml(rule.name) + '</div><div class="val-msg ok-msg">Expression is valid</div></div>';
        ok++;
      } else {
        const msg = (data.errors && data.errors[0] && data.errors[0].message) || data.error || 'Invalid expression';
        el.className = 'val-item err';
        el.innerHTML = '<span class="val-icon">❌</span><div class="val-text"><div class="val-name">' + escHtml(rule.name) + '</div><div class="val-msg err-msg">' + escHtml(msg) + '</div></div>';
        err++;
      }
    } catch(e) {
      el.className = 'val-item err';
      el.innerHTML = '<span class="val-icon">❌</span><div class="val-text"><div class="val-name">' + escHtml(rule.name) + '</div><div class="val-msg err-msg">Network error: ' + escHtml(e.message) + '</div></div>';
      err++;
    }
  }

  btn.disabled = false;
  btn.innerHTML = '🔍 Validate All Rules';
  if (err === 0) showToast('✅ All ' + ok + ' rules valid!', '#23d18b');
  else showToast('⚠️ ' + err + ' rule(s) invalid', '#f87171');
}

// ── DIRECT DEPLOY ──
async function deployRules() {
  const zoneId = document.getElementById('deployZoneId').value.trim();
  const token  = document.getElementById('deployApiToken').value.trim();
  const desc   = document.getElementById('deployDesc').value.trim() || 'Generated by CF Rules Generator';
  const log    = document.getElementById('deployLog');
  const btn    = document.getElementById('deployBtn');
  if (!zoneId || !token) { showToast('Enter Zone ID and API Token', '#f87171'); return; }
  if (!generatedRules.length) { showToast('Generate rules first', '#fbbf24'); return; }

  log.style.display = 'block'; log.innerHTML = '';
  btn.disabled = true;
  btn.innerHTML = '<span class="spin">⏳</span> Deploying…';

  function addLog(msg, cls) {
    const d = document.createElement('div');
    d.className = 'log-line ' + (cls || 'info');
    d.textContent = '[' + new Date().toLocaleTimeString() + '] ' + msg;
    log.appendChild(d); log.scrollTop = log.scrollHeight;
  }

  addLog('Preparing ' + generatedRules.length + ' rule(s)…', 'muted');
  addLog('Sending to Cloudflare Rulesets API…', 'info');

  try {
    const res = await fetch('/api/deploy', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        zoneId, token, description: desc,
        rules: generatedRules.map(r => ({
          action: r.action, expression: r.expression, description: r.name, enabled: true
        }))
      })
    });
    const data = await res.json();
    if (data.success) {
      addLog('✅ Deploy successful! Ruleset ID: ' + ((data.result && data.result.id) || 'n/a'), 'ok');
      addLog('Total rules deployed: ' + generatedRules.length, 'ok');
      showToast('🚀 Deployed successfully!', '#23d18b');
    } else {
      const msg = (data.errors && data.errors[0] && data.errors[0].message) || data.error || 'Unknown error';
      addLog('❌ Failed: ' + msg, 'error');
      if (data.errors) data.errors.forEach(function(e) { addLog('   → ' + (e.message || JSON.stringify(e)), 'error'); });
      showToast('❌ Deploy failed', '#f87171');
    }
  } catch(e) {
    addLog('❌ Network error: ' + e.message, 'error');
    showToast('❌ Network error', '#f87171');
  }

  btn.disabled = false;
  btn.innerHTML = '🚀 Deploy to Cloudflare';
}
</script>
</body>
</html>`;

const CF_API = 'https://api.cloudflare.com/client/v4';

export default {
  async fetch(request, env, ctx) {
    const url = new URL(request.url);

    // ── PROXY: Validate expression ──
    if (url.pathname === '/api/validate' && request.method === 'POST') {
      try {
        const { zoneId, token, expression } = await request.json();
        if (!zoneId || !token || !expression) {
          return Response.json({ success: false, error: 'Missing zoneId, token or expression' }, { status: 400 });
        }
        const cfRes = await fetch(
          `${CF_API}/zones/${zoneId}/firewall/rules/validate`,
          {
            method: 'POST',
            headers: { 'Authorization': `Bearer ${token}`, 'Content-Type': 'application/json' },
            body: JSON.stringify({ filter: { expression } })
          }
        );
        const data = await cfRes.json();
        return Response.json(data);
      } catch (e) {
        return Response.json({ success: false, error: e.message }, { status: 500 });
      }
    }

    // ── PROXY: Deploy ruleset ──
    if (url.pathname === '/api/deploy' && request.method === 'POST') {
      try {
        const { zoneId, token, description, rules } = await request.json();
        if (!zoneId || !token || !rules || !rules.length) {
          return Response.json({ success: false, error: 'Missing zoneId, token or rules' }, { status: 400 });
        }
        const cfRes = await fetch(
          `${CF_API}/zones/${zoneId}/rulesets/phases/http_request_firewall_custom/entrypoint`,
          {
            method: 'PUT',
            headers: { 'Authorization': `Bearer ${token}`, 'Content-Type': 'application/json' },
            body: JSON.stringify({
              description,
              rules: rules.map(r => ({
                action: r.action === 'allow' ? 'skip' : r.action,
                ...(r.action === 'allow' ? { action_parameters: { ruleset: 'current' } } : {}),
                expression: r.expression,
                description: r.description,
                enabled: r.enabled
              }))
            })
          }
        );
        const data = await cfRes.json();
        return Response.json(data);
      } catch (e) {
        return Response.json({ success: false, error: e.message }, { status: 500 });
      }
    }

    // Health check
    if (url.pathname === '/health') {
      return Response.json({ status: 'ok', timestamp: new Date().toISOString() });
    }

    // Serve HTML
    return new Response(HTML, {
      headers: {
        'Content-Type': 'text/html; charset=utf-8',
        'Cache-Control': 'no-cache',
        'X-Content-Type-Options': 'nosniff',
      }
    });
  }
};
