[Digital_Smart-OTS_Form.html](https://github.com/user-attachments/files/27082591/Digital_Smart-OTS_Form.html)
<!DOCTYPE html>
<html lang="id">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0">
<title>Digital Smart-OTS | Verifikasi Lapangan</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<style>
  :root {
    --navy: #0A2342;
    --navy-mid: #1A3A5C;
    --blue: #1A5276;
    --teal: #028090;
    --teal-light: #02A8BC;
    --accent: #E67E22;
    --green: #1E8449;
    --red: #C0392B;
    --yellow: #F39C12;
    --white: #FFFFFF;
    --offwhite: #F4F6F8;
    --gray-light: #ECF0F1;
    --gray: #95A5A6;
    --gray-dark: #5D6D7E;
    --text: #1C2833;
    --shadow: 0 2px 12px rgba(10,35,66,0.10);
    --shadow-md: 0 4px 24px rgba(10,35,66,0.14);
    --radius: 12px;
    --radius-sm: 8px;
    --font: 'Segoe UI', 'Helvetica Neue', Arial, sans-serif;
  }

  * { box-sizing: border-box; margin: 0; padding: 0; }

  body {
    font-family: var(--font);
    background: var(--offwhite);
    color: var(--text);
    min-height: 100vh;
    padding-bottom: 40px;
  }

  /* ── HEADER ── */
  .app-header {
    background: linear-gradient(135deg, var(--navy) 0%, var(--blue) 100%);
    color: white;
    padding: 0;
    position: sticky;
    top: 0;
    z-index: 100;
    box-shadow: 0 2px 16px rgba(0,0,0,0.25);
  }
  .header-top {
    display: flex;
    align-items: center;
    gap: 14px;
    padding: 14px 20px 10px;
  }
  .header-logo {
    width: 40px; height: 40px;
    background: var(--teal);
    border-radius: 10px;
    display: flex; align-items: center; justify-content: center;
    font-size: 20px; font-weight: 900; color: white;
    flex-shrink: 0;
  }
  .header-title { font-size: 18px; font-weight: 700; letter-spacing: -0.3px; }
  .header-sub { font-size: 11px; opacity: 0.7; margin-top: 1px; }
  .header-time {
    margin-left: auto; text-align: right;
    font-size: 11px; opacity: 0.8;
  }
  .header-time span { font-size: 14px; font-weight: 600; display: block; }

  /* ── PROGRESS ── */
  .progress-bar-wrap {
    padding: 0 20px 14px;
    display: flex; align-items: center; gap: 10px;
  }
  .progress-label { font-size: 11px; opacity: 0.8; white-space: nowrap; }
  .progress-track {
    flex: 1; height: 6px; background: rgba(255,255,255,0.2);
    border-radius: 99px; overflow: hidden;
  }
  .progress-fill {
    height: 100%; background: var(--teal-light);
    border-radius: 99px; transition: width 0.4s ease;
    width: 0%;
  }
  .progress-pct { font-size: 11px; font-weight: 700; opacity: 0.9; min-width: 32px; text-align: right; }

  /* ── SECTION TABS ── */
  .section-tabs {
    display: flex; overflow-x: auto; gap: 0;
    background: var(--navy);
    border-bottom: 2px solid var(--teal);
    scrollbar-width: none;
  }
  .section-tabs::-webkit-scrollbar { display: none; }
  .tab-btn {
    flex-shrink: 0;
    padding: 10px 16px;
    font-size: 11px; font-weight: 600;
    color: rgba(255,255,255,0.5);
    background: none; border: none; cursor: pointer;
    border-bottom: 3px solid transparent;
    transition: all 0.2s;
    white-space: nowrap;
    margin-bottom: -2px;
  }
  .tab-btn.active { color: white; border-bottom-color: var(--teal-light); }
  .tab-btn.done { color: var(--teal-light); }

  /* ── CONTAINER ── */
  .container { max-width: 680px; margin: 0 auto; padding: 20px 16px; }

  /* ── SECTION CARD ── */
  .section-card {
    background: white;
    border-radius: var(--radius);
    box-shadow: var(--shadow);
    margin-bottom: 20px;
    overflow: hidden;
    display: none;
  }
  .section-card.active { display: block; animation: slideIn 0.3s ease; }
  @keyframes slideIn { from { opacity:0; transform:translateY(8px); } to { opacity:1; transform:translateY(0); } }

  .section-header {
    background: linear-gradient(135deg, var(--navy) 0%, var(--navy-mid) 100%);
    padding: 16px 20px;
    display: flex; align-items: center; gap: 14px;
  }
  .section-badge {
    width: 36px; height: 36px;
    background: var(--teal);
    border-radius: 8px;
    display: flex; align-items: center; justify-content: center;
    font-size: 15px; font-weight: 800; color: white;
    flex-shrink: 0;
  }
  .section-title { font-size: 15px; font-weight: 700; color: white; }
  .section-desc { font-size: 11px; color: rgba(255,255,255,0.65); margin-top: 2px; }

  .section-body { padding: 20px; }

  /* ── FIELD ── */
  .field { margin-bottom: 20px; }
  .field:last-child { margin-bottom: 0; }

  .field-label {
    display: block;
    font-size: 12px; font-weight: 700;
    color: var(--gray-dark);
    text-transform: uppercase;
    letter-spacing: 0.5px;
    margin-bottom: 8px;
  }
  .field-label .req { color: var(--red); margin-left: 2px; }
  .field-hint {
    font-size: 11px; color: var(--gray);
    margin-top: 5px; line-height: 1.4;
  }

  input[type=text], input[type=number], textarea, select {
    width: 100%;
    padding: 12px 14px;
    border: 1.5px solid var(--gray-light);
    border-radius: var(--radius-sm);
    font-size: 14px;
    font-family: var(--font);
    color: var(--text);
    background: var(--offwhite);
    transition: border-color 0.2s, box-shadow 0.2s;
    -webkit-appearance: none;
  }
  input:focus, textarea:focus, select:focus {
    outline: none;
    border-color: var(--teal);
    box-shadow: 0 0 0 3px rgba(2,128,144,0.12);
    background: white;
  }
  textarea { resize: vertical; min-height: 80px; line-height: 1.5; }
  select { background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='12' height='8' viewBox='0 0 12 8'%3E%3Cpath d='M1 1l5 5 5-5' stroke='%235D6D7E' stroke-width='1.5' fill='none' stroke-linecap='round'/%3E%3C/svg%3E"); background-repeat: no-repeat; background-position: right 14px center; padding-right: 36px; cursor: pointer; }

  /* ── RADIO / CHECKBOX GROUPS ── */
  .radio-group, .check-group {
    display: flex; flex-wrap: wrap; gap: 8px;
  }
  .radio-group.col { flex-direction: column; gap: 6px; }
  .radio-option, .check-option {
    display: flex; align-items: center; gap: 8px;
    padding: 10px 14px;
    border: 1.5px solid var(--gray-light);
    border-radius: var(--radius-sm);
    cursor: pointer;
    transition: all 0.15s;
    font-size: 13px;
    background: var(--offwhite);
    flex: 1; min-width: 120px;
    user-select: none;
  }
  .radio-option:has(input:checked),
  .check-option:has(input:checked) {
    border-color: var(--teal);
    background: rgba(2,128,144,0.06);
    color: var(--teal);
    font-weight: 600;
  }
  .radio-option input, .check-option input { display: none; }
  .radio-dot {
    width: 16px; height: 16px;
    border: 2px solid var(--gray);
    border-radius: 50%;
    flex-shrink: 0;
    transition: all 0.15s;
    position: relative;
  }
  .radio-option:has(input:checked) .radio-dot {
    border-color: var(--teal);
    background: var(--teal);
    box-shadow: inset 0 0 0 3px white;
  }
  .check-box {
    width: 16px; height: 16px;
    border: 2px solid var(--gray);
    border-radius: 4px;
    flex-shrink: 0; transition: all 0.15s;
  }
  .check-option:has(input:checked) .check-box {
    border-color: var(--teal); background: var(--teal);
  }

  /* ── STAR / SCALE RATING ── */
  .scale-wrap { display: flex; gap: 6px; align-items: center; }
  .scale-btn {
    width: 44px; height: 44px;
    border: 2px solid var(--gray-light);
    border-radius: var(--radius-sm);
    background: var(--offwhite);
    font-size: 16px; font-weight: 700;
    cursor: pointer; transition: all 0.15s;
    display: flex; align-items: center; justify-content: center;
    color: var(--gray);
  }
  .scale-btn.selected {
    background: var(--navy); border-color: var(--navy);
    color: white;
  }
  .scale-labels {
    display: flex; justify-content: space-between;
    font-size: 10px; color: var(--gray);
    margin-top: 4px;
  }

  /* ── GPS BUTTON ── */
  .gps-wrap { display: flex; gap: 10px; align-items: flex-start; }
  .gps-btn {
    padding: 12px 18px;
    background: var(--teal);
    color: white; border: none;
    border-radius: var(--radius-sm);
    font-size: 13px; font-weight: 700;
    cursor: pointer; transition: all 0.2s;
    display: flex; align-items: center; gap: 8px;
    white-space: nowrap; flex-shrink: 0;
  }
  .gps-btn:hover { background: var(--teal-light); }
  .gps-btn:disabled { opacity: 0.5; cursor: not-allowed; }
  .gps-status {
    flex: 1;
    padding: 12px 14px;
    background: var(--offwhite);
    border: 1.5px solid var(--gray-light);
    border-radius: var(--radius-sm);
    font-size: 12px; color: var(--gray-dark);
    line-height: 1.4;
  }
  .gps-status.success { border-color: var(--green); color: var(--green); background: #eafaf1; }
  .gps-status.error { border-color: var(--red); color: var(--red); background: #fdedec; }

  /* ── PHOTO UPLOAD ── */
  .photo-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(100px, 1fr)); gap: 10px; }
  .photo-slot {
    aspect-ratio: 1;
    border: 2px dashed var(--gray-light);
    border-radius: var(--radius-sm);
    display: flex; flex-direction: column;
    align-items: center; justify-content: center;
    cursor: pointer; transition: all 0.2s;
    background: var(--offwhite);
    overflow: hidden; position: relative;
    font-size: 10px; color: var(--gray);
    text-align: center; padding: 6px;
    gap: 4px;
  }
  .photo-slot:hover { border-color: var(--teal); background: rgba(2,128,144,0.04); }
  .photo-slot.required { border-color: var(--accent); }
  .photo-slot.uploaded { border: 2px solid var(--green); }
  .photo-slot img { position: absolute; inset: 0; width: 100%; height: 100%; object-fit: cover; }
  .photo-slot input { display: none; }
  .photo-label-badge {
    font-size: 9px; font-weight: 700; color: var(--accent);
    text-transform: uppercase;
  }
  .photo-slot.uploaded .photo-label-badge { display: none; }
  .photo-remove {
    position: absolute; top: 4px; right: 4px;
    background: rgba(0,0,0,0.6); color: white;
    border: none; border-radius: 50%;
    width: 22px; height: 22px;
    font-size: 12px; cursor: pointer;
    display: none; align-items: center; justify-content: center;
  }
  .photo-slot.uploaded .photo-remove { display: flex; }
  .photo-slot .photo-icon { font-size: 24px; }

  /* ── TWO COLUMN ── */
  .two-col { display: grid; grid-template-columns: 1fr 1fr; gap: 14px; }
  @media (max-width: 420px) { .two-col { grid-template-columns: 1fr; } }

  /* ── DIVIDER ── */
  .divider { height: 1px; background: var(--gray-light); margin: 20px 0; }

  /* ── RATIO DISPLAY ── */
  .ratio-card {
    background: linear-gradient(135deg, var(--navy) 0%, var(--navy-mid) 100%);
    border-radius: var(--radius);
    padding: 20px;
    color: white; margin-top: 16px;
  }
  .ratio-title { font-size: 11px; opacity: 0.7; text-transform: uppercase; letter-spacing: 0.5px; }
  .ratio-value { font-size: 42px; font-weight: 900; line-height: 1; margin: 8px 0 4px; }
  .ratio-label { font-size: 12px; opacity: 0.8; }
  .ratio-bar-wrap { margin-top: 14px; }
  .ratio-track { height: 10px; background: rgba(255,255,255,0.15); border-radius: 99px; overflow: hidden; }
  .ratio-fill { height: 100%; border-radius: 99px; transition: width 0.5s ease; }
  .ratio-legend {
    display: flex; justify-content: space-between;
    font-size: 9px; opacity: 0.6; margin-top: 4px;
  }
  .ratio-verdict {
    margin-top: 14px;
    padding: 10px 14px;
    border-radius: var(--radius-sm);
    font-size: 13px; font-weight: 700;
    text-align: center;
  }
  .verdict-good { background: rgba(30,132,73,0.3); color: #82E0AA; }
  .verdict-warn { background: rgba(243,156,18,0.3); color: #FAD7A0; }
  .verdict-bad { background: rgba(192,57,43,0.3); color: #F1948A; }

  .calc-row {
    display: flex; justify-content: space-between; align-items: center;
    padding: 10px 0;
    border-bottom: 1px solid var(--gray-light);
    font-size: 13px;
  }
  .calc-row:last-child { border: none; }
  .calc-row strong { font-size: 14px; color: var(--navy); }

  /* ── NAVIGATION BUTTONS ── */
  .nav-bar {
    display: flex; gap: 10px;
    justify-content: space-between;
    padding: 20px 0 0;
  }
  .btn {
    padding: 14px 24px;
    border-radius: var(--radius-sm);
    font-size: 14px; font-weight: 700;
    border: none; cursor: pointer;
    transition: all 0.2s;
    display: flex; align-items: center; gap: 8px;
    flex: 1; justify-content: center;
  }
  .btn-outline {
    background: white; color: var(--navy);
    border: 2px solid var(--navy);
  }
  .btn-outline:hover { background: var(--navy); color: white; }
  .btn-primary { background: var(--teal); color: white; }
  .btn-primary:hover { background: var(--teal-light); }
  .btn-success { background: var(--green); color: white; }
  .btn-success:hover { filter: brightness(1.1); }
  .btn-danger { background: var(--red); color: white; }

  /* ── ALERT BOXES ── */
  .alert {
    padding: 12px 16px;
    border-radius: var(--radius-sm);
    font-size: 12px; line-height: 1.5;
    display: flex; gap: 10px; align-items: flex-start;
    margin-bottom: 16px;
  }
  .alert-info { background: #EBF5FB; border: 1px solid #AED6F1; color: var(--blue); }
  .alert-warn { background: #FEF9E7; border: 1px solid #FAD7A0; color: #784212; }
  .alert-icon { font-size: 16px; flex-shrink: 0; margin-top: 1px; }

  /* ── VALIDATION BADGE ── */
  .field-error {
    font-size: 11px; color: var(--red);
    margin-top: 5px; display: none;
  }
  .field.invalid input, .field.invalid select, .field.invalid textarea {
    border-color: var(--red);
  }
  .field.invalid .field-error { display: block; }

  /* ── COMPLETION SCREEN ── */
  .completion-screen {
    display: none;
    text-align: center;
    padding: 40px 20px;
  }
  .completion-screen.show { display: block; animation: slideIn 0.4s ease; }
  .completion-icon { font-size: 64px; margin-bottom: 16px; }
  .completion-title { font-size: 24px; font-weight: 800; color: var(--navy); margin-bottom: 8px; }
  .completion-sub { font-size: 14px; color: var(--gray-dark); line-height: 1.6; margin-bottom: 32px; }
  .export-card {
    background: white;
    border-radius: var(--radius);
    box-shadow: var(--shadow-md);
    padding: 24px;
    margin-bottom: 16px;
    text-align: left;
  }
  .export-card h3 { font-size: 14px; font-weight: 700; color: var(--navy); margin-bottom: 12px; }

  /* ── SECTOR BADGE ── */
  .sector-badge {
    display: inline-flex; align-items: center; gap: 6px;
    padding: 4px 12px;
    border-radius: 99px;
    font-size: 11px; font-weight: 700;
    background: rgba(2,128,144,0.1); color: var(--teal);
    margin-bottom: 12px;
  }

  /* ── CONDITIONAL SECTIONS ── */
  .conditional { display: none; }
  .conditional.show { display: block; animation: slideIn 0.3s ease; }

  /* ── SCROLLBAR ── */
  ::-webkit-scrollbar { width: 6px; }
  ::-webkit-scrollbar-track { background: transparent; }
  ::-webkit-scrollbar-thumb { background: var(--gray-light); border-radius: 99px; }

  /* ── INPUT ROW ── */
  .input-row {
    display: flex; align-items: center; gap: 10px;
  }
  .input-prefix {
    font-size: 13px; color: var(--gray-dark);
    white-space: nowrap; font-weight: 600;
  }

  .text-right { text-align: right; }
  .color-green { color: var(--green); }
  .color-red { color: var(--red); }
  .color-yellow { color: var(--yellow); }

  /* mobile tap highlight */
  * { -webkit-tap-highlight-color: transparent; }
</style>
</head>
<body>

<!-- ══ HEADER ══════════════════════════════════════════════════ -->
<header class="app-header">
  <div class="header-top">
    <div class="header-logo">⚡</div>
    <div>
      <div class="header-title">Digital Smart-OTS</div>
      <div class="header-sub">Verifikasi Lapangan Kredit Produktif</div>
    </div>
    <div class="header-time">
      <span id="liveClock">--:--</span>
      <span id="liveDate" style="font-size:10px;opacity:0.7"></span>
    </div>
  </div>
  <div class="progress-bar-wrap">
    <span class="progress-label">Progres</span>
    <div class="progress-track"><div class="progress-fill" id="progressFill"></div></div>
    <span class="progress-pct" id="progressPct">0%</span>
  </div>
  <div class="section-tabs" id="sectionTabs">
    <button class="tab-btn active" onclick="goSection(0)">A. Identitas</button>
    <button class="tab-btn" onclick="goSection(1)">B. Kapasitas</button>
    <button class="tab-btn" onclick="goSection(2)">C. Cross-Check</button>
    <button class="tab-btn" onclick="goSection(3)">D. Jaminan</button>
    <button class="tab-btn" onclick="goSection(4)">E. Keuangan</button>
  </div>
</header>

<div class="container">

<!-- ══ SECTION A: IDENTITAS & GEOTAGGING ══════════════════════ -->
<div class="section-card active" id="sec0">
  <div class="section-header">
    <div class="section-badge">A</div>
    <div>
      <div class="section-title">Identitas & Geotagging</div>
      <div class="section-desc">Data debitur, lokasi usaha, dan verifikasi kehadiran analis</div>
    </div>
  </div>
  <div class="section-body">

    <div class="alert alert-info">
      <span class="alert-icon">ℹ️</span>
      <span>Pastikan Anda berada di lokasi usaha debitur sebelum mengisi form ini. GPS akan memverifikasi kehadiran Anda secara otomatis.</span>
    </div>

    <div class="two-col">
      <div class="field" id="f-nama">
        <label class="field-label">Nama Debitur <span class="req">*</span></label>
        <input type="text" id="nama" placeholder="Nama lengkap debitur" oninput="onFieldInput(this)">
        <span class="field-error">Wajib diisi</span>
      </div>
      <div class="field" id="f-cif">
        <label class="field-label">No. CIF / Rekening <span class="req">*</span></label>
        <input type="text" id="cif" placeholder="e.g. 01234567890" oninput="onFieldInput(this)">
        <span class="field-error">Wajib diisi</span>
      </div>
    </div>

    <div class="field" id="f-alamat">
      <label class="field-label">Alamat Usaha <span class="req">*</span></label>
      <textarea id="alamat" rows="2" placeholder="Jalan, No., Desa/Kelurahan, Kecamatan, Kota/Kabupaten" oninput="onFieldInput(this)"></textarea>
      <span class="field-error">Wajib diisi</span>
    </div>

    <div class="field" id="f-sektor">
      <label class="field-label">Sektor Usaha <span class="req">*</span></label>
      <select id="sektor" onchange="onSektorChange()" oninput="onFieldInput(this)">
        <option value="">-- Pilih sektor --</option>
        <option value="dagang">🛒 Perdagangan / Retail</option>
        <option value="jasa">🔧 Jasa / Layanan</option>
        <option value="manufaktur">🏭 Manufaktur / Produksi</option>
        <option value="pertanian">🌾 Pertanian / Perkebunan</option>
        <option value="lainnya">📦 Lainnya</option>
      </select>
      <div class="field-hint">Pilihan sektor akan menyesuaikan pertanyaan di bagian berikutnya secara otomatis.</div>
      <span class="field-error">Wajib dipilih</span>
    </div>

    <div class="field" id="f-tujuan">
      <label class="field-label">Tujuan Kredit <span class="req">*</span></label>
      <select id="tujuan" oninput="onFieldInput(this)">
        <option value="">-- Pilih tujuan --</option>
        <option>Modal Kerja</option>
        <option>Investasi Peralatan</option>
        <option>Renovasi Tempat Usaha</option>
        <option>Ekspansi Usaha</option>
        <option>Lainnya</option>
      </select>
      <span class="field-error">Wajib dipilih</span>
    </div>

    <div class="two-col">
      <div class="field">
        <label class="field-label">Nama Analis <span class="req">*</span></label>
        <input type="text" id="analis" placeholder="Nama Anda" oninput="onFieldInput(this)">
      </div>
      <div class="field">
        <label class="field-label">Tanggal OTS</label>
        <input type="text" id="tglOts" readonly style="background:#f0f2f4;cursor:not-allowed;">
      </div>
    </div>

    <div class="divider"></div>

    <div class="field">
      <label class="field-label">📍 Verifikasi Lokasi GPS <span class="req">*</span></label>
      <div class="gps-wrap">
        <button class="gps-btn" id="gpsBtn" onclick="captureGPS()">
          📡 Ambil GPS
        </button>
        <div class="gps-status" id="gpsStatus">Tekan tombol untuk mengambil koordinat lokasi usaha</div>
      </div>
      <input type="hidden" id="gpsLat">
      <input type="hidden" id="gpsLng">
      <input type="hidden" id="gpsAcc">
      <div class="field-hint">GPS membuktikan bahwa kunjungan dilakukan di lokasi yang benar (mitigasi fraud).</div>
    </div>

    <div class="nav-bar">
      <button class="btn btn-primary" onclick="nextSection(0)">Lanjut ke Kapasitas Usaha →</button>
    </div>
  </div>
</div>

<!-- ══ SECTION B: KAPASITAS USAHA ══════════════════════════════ -->
<div class="section-card" id="sec1">
  <div class="section-header">
    <div class="section-badge">B</div>
    <div>
      <div class="section-title">Verifikasi Kapasitas Usaha</div>
      <div class="section-desc">Observasi visual dan kualitatif kondisi usaha di lapangan</div>
    </div>
  </div>
  <div class="section-body">

    <div id="sektorBadge" class="sector-badge" style="display:none">⚡ <span id="sektorLabel">-</span></div>

    <div class="field">
      <label class="field-label">Skala Kesibukan Usaha (1–5) <span class="req">*</span></label>
      <div class="scale-wrap" id="skalaWrap">
        <button class="scale-btn" onclick="setScale(1)">1</button>
        <button class="scale-btn" onclick="setScale(2)">2</button>
        <button class="scale-btn" onclick="setScale(3)">3</button>
        <button class="scale-btn" onclick="setScale(4)">4</button>
        <button class="scale-btn" onclick="setScale(5)">5</button>
      </div>
      <div class="scale-labels"><span>Sepi / Tutup</span><span>Sangat Ramai</span></div>
      <input type="hidden" id="skala" value="">
      <div class="field-hint">Amati aktivitas usaha secara langsung saat kunjungan.</div>
    </div>

    <div class="two-col">
      <div class="field">
        <label class="field-label">Karyawan (Klaim Nasabah) <span class="req">*</span></label>
        <input type="number" id="karyawanKlaim" min="0" placeholder="e.g. 5" oninput="onFieldInput(this)">
      </div>
      <div class="field">
        <label class="field-label">Karyawan (Aktual di Lapangan) <span class="req">*</span></label>
        <input type="number" id="karyawanAktual" min="0" placeholder="e.g. 3" oninput="onFieldInput(this); hitungSelisih()">
      </div>
    </div>

    <div id="selisihKaryawan" style="display:none" class="alert alert-warn">
      <span class="alert-icon">⚠️</span>
      <span id="selisihKaryawanText"></span>
    </div>

    <!-- KONDISI STOK (Dagang & Manufaktur) -->
    <div class="conditional" id="cond-stok">
      <div class="field">
        <label class="field-label">Kondisi Stok / Persediaan <span class="req">*</span></label>
        <div class="radio-group">
          <label class="radio-option"><input type="radio" name="stok" value="Berlebih" onchange="onFieldInput(this)"><div class="radio-dot"></div>📦 Berlebih</label>
          <label class="radio-option"><input type="radio" name="stok" value="Cukup" onchange="onFieldInput(this)"><div class="radio-dot"></div>✅ Cukup</label>
          <label class="radio-option"><input type="radio" name="stok" value="Tipis" onchange="onFieldInput(this)"><div class="radio-dot"></div>⚠️ Tipis</label>
          <label class="radio-option"><input type="radio" name="stok" value="Kosong" onchange="onFieldInput(this)"><div class="radio-dot"></div>❌ Kosong</label>
        </div>
      </div>
    </div>

    <!-- KAPASITAS MESIN (Manufaktur only) -->
    <div class="conditional" id="cond-mesin">
      <div class="divider"></div>
      <div class="alert alert-info">
        <span class="alert-icon">🏭</span>
        <span>Bagian ini khusus untuk sektor <strong>Manufaktur</strong> — verifikasi kapasitas produksi mesin.</span>
      </div>
      <div class="two-col">
        <div class="field">
          <label class="field-label">Kapasitas Produksi (Klaim) <span class="req">*</span></label>
          <input type="text" id="kapasitasKlaim" placeholder="e.g. 500 unit/hari" oninput="onFieldInput(this)">
        </div>
        <div class="field">
          <label class="field-label">Kapasitas Aktual Terverifikasi <span class="req">*</span></label>
          <input type="text" id="kapasitasAktual" placeholder="e.g. 350 unit/hari" oninput="onFieldInput(this)">
        </div>
      </div>
      <div class="field">
        <label class="field-label">Kondisi Mesin Produksi <span class="req">*</span></label>
        <div class="radio-group">
          <label class="radio-option"><input type="radio" name="mesin" value="Baik & Terawat"><div class="radio-dot"></div>✅ Baik & Terawat</label>
          <label class="radio-option"><input type="radio" name="mesin" value="Perlu Perbaikan"><div class="radio-dot"></div>⚠️ Perlu Perbaikan</label>
          <label class="radio-option"><input type="radio" name="mesin" value="Rusak Sebagian"><div class="radio-dot"></div>❌ Rusak Sebagian</label>
        </div>
      </div>
    </div>

    <!-- JASA specific -->
    <div class="conditional" id="cond-jasa">
      <div class="field">
        <label class="field-label">Jenis Layanan Utama <span class="req">*</span></label>
        <input type="text" id="jenisLayanan" placeholder="e.g. Bengkel motor, Laundry, Catering" oninput="onFieldInput(this)">
      </div>
      <div class="field">
        <label class="field-label">Rata-rata Antrian / Pelanggan per Hari (klaim) <span class="req">*</span></label>
        <input type="number" id="pelangganPerHari" min="0" placeholder="e.g. 20" oninput="onFieldInput(this)">
      </div>
    </div>

    <div class="divider"></div>

    <div class="field">
      <label class="field-label">Aktivitas Kendaraan Angkut Saat Kunjungan <span class="req">*</span></label>
      <div class="radio-group">
        <label class="radio-option"><input type="radio" name="kendaraan" value="Ada & Aktif"><div class="radio-dot"></div>🚛 Ada & Aktif</label>
        <label class="radio-option"><input type="radio" name="kendaraan" value="Ada tapi Berhenti"><div class="radio-dot"></div>🚐 Ada tapi Berhenti</label>
        <label class="radio-option"><input type="radio" name="kendaraan" value="Tidak Ada"><div class="radio-dot"></div>❌ Tidak Ada</label>
      </div>
    </div>

    <div class="field">
      <label class="field-label">Catatan Observasi Lapangan</label>
      <textarea id="catatanObservasi" rows="3" placeholder="Deskripsi kondisi usaha, aktivitas, hal menarik yang diamati..."></textarea>
    </div>

    <div class="nav-bar">
      <button class="btn btn-outline" onclick="prevSection(1)">← Kembali</button>
      <button class="btn btn-primary" onclick="nextSection(1)">Lanjut Cross-Check →</button>
    </div>
  </div>
</div>

<!-- ══ SECTION C: CROSS-CHECK ══════════════════════════════════ -->
<div class="section-card" id="sec2">
  <div class="section-header">
    <div class="section-badge">C</div>
    <div>
      <div class="section-title">Wawancara Silang (Cross-Check)</div>
      <div class="section-desc">Verifikasi informasi dari pihak ketiga independen</div>
    </div>
  </div>
  <div class="section-body">

    <div class="alert alert-info">
      <span class="alert-icon">💬</span>
      <span>Tanyakan informasi ini kepada <strong>karyawan atau tetangga sekitar</strong> (bukan kepada debitur langsung) untuk mendapatkan data independen.</span>
    </div>

    <div class="two-col">
      <div class="field">
        <label class="field-label">Lama Usaha (Klaim Debitur) <span class="req">*</span></label>
        <div class="input-row">
          <input type="number" id="lamaKlaim" min="0" placeholder="e.g. 5" style="flex:1" oninput="onFieldInput(this)">
          <span class="input-prefix">tahun</span>
        </div>
      </div>
      <div class="field">
        <label class="field-label">Lama Usaha (Verifikasi Pihak Ke-3) <span class="req">*</span></label>
        <div class="input-row">
          <input type="number" id="lamaVerif" min="0" placeholder="e.g. 4" style="flex:1" oninput="onFieldInput(this)">
          <span class="input-prefix">tahun</span>
        </div>
      </div>
    </div>

    <div class="field">
      <label class="field-label">Sumber Informasi Cross-Check <span class="req">*</span></label>
      <div class="radio-group">
        <label class="radio-option"><input type="radio" name="sumber" value="Karyawan" onchange="onFieldInput(this)"><div class="radio-dot"></div>👤 Karyawan</label>
        <label class="radio-option"><input type="radio" name="sumber" value="Tetangga" onchange="onFieldInput(this)"><div class="radio-dot"></div>🏘️ Tetangga</label>
        <label class="radio-option"><input type="radio" name="sumber" value="Keduanya" onchange="onFieldInput(this)"><div class="radio-dot"></div>👥 Keduanya</label>
      </div>
    </div>

    <div class="field">
      <label class="field-label">Jam Tersibuk Usaha (dari Pihak Ke-3) <span class="req">*</span></label>
      <input type="text" id="jamSibuk" placeholder="e.g. Pagi 08.00–11.00, Sore 15.00–18.00" oninput="onFieldInput(this)">
    </div>

    <div class="two-col">
      <div class="field">
        <label class="field-label">Omzet/Bulan (Klaim Debitur) <span class="req">*</span></label>
        <div class="input-row">
          <span class="input-prefix">Rp</span>
          <input type="number" id="omzetKlaim" min="0" placeholder="e.g. 50000000" style="flex:1" oninput="onFieldInput(this); hitungKeuangan()">
        </div>
      </div>
      <div class="field">
        <label class="field-label">Omzet/Bulan (Est. Verifikasi) <span class="req">*</span></label>
        <div class="input-row">
          <span class="input-prefix">Rp</span>
          <input type="number" id="omzetVerif" min="0" placeholder="e.g. 40000000" style="flex:1" oninput="onFieldInput(this); hitungKeuangan()">
        </div>
      </div>
    </div>

    <div class="divider"></div>

    <div class="field">
      <label class="field-label">📸 Foto Nota Penjualan (Wajib min. 3 foto) <span class="req">*</span></label>
      <div class="field-hint" style="margin-bottom:10px;">Ambil 3 nota/faktur penjualan terakhir sebagai bukti omzet</div>
      <div class="photo-grid">
        <div class="photo-slot required" id="ps-nota1" onclick="triggerPhoto('photoNota1')">
          <span class="photo-icon">📄</span>
          <span class="photo-label-badge">WAJIB</span>
          <span>Nota 1</span>
          <input type="file" id="photoNota1" accept="image/*" capture="environment" onchange="previewPhoto(this, 'ps-nota1')">
          <button class="photo-remove" onclick="removePhoto(event, 'photoNota1', 'ps-nota1')">✕</button>
        </div>
        <div class="photo-slot required" id="ps-nota2" onclick="triggerPhoto('photoNota2')">
          <span class="photo-icon">📄</span>
          <span class="photo-label-badge">WAJIB</span>
          <span>Nota 2</span>
          <input type="file" id="photoNota2" accept="image/*" capture="environment" onchange="previewPhoto(this, 'ps-nota2')">
          <button class="photo-remove" onclick="removePhoto(event, 'photoNota2', 'ps-nota2')">✕</button>
        </div>
        <div class="photo-slot required" id="ps-nota3" onclick="triggerPhoto('photoNota3')">
          <span class="photo-icon">📄</span>
          <span class="photo-label-badge">WAJIB</span>
          <span>Nota 3</span>
          <input type="file" id="photoNota3" accept="image/*" capture="environment" onchange="previewPhoto(this, 'ps-nota3')">
          <button class="photo-remove" onclick="removePhoto(event, 'photoNota3', 'ps-nota3')">✕</button>
        </div>
      </div>
    </div>

    <div class="field">
      <label class="field-label">📸 Foto Bersama Debitur di Depan Usaha <span class="req">*</span></label>
      <div class="field-hint" style="margin-bottom:10px;">Foto wajib sebagai bukti kunjungan lapangan telah dilakukan</div>
      <div class="photo-grid">
        <div class="photo-slot required" id="ps-selfie" onclick="triggerPhoto('photoSelfie')" style="min-height:120px;">
          <span class="photo-icon">🤝</span>
          <span class="photo-label-badge">WAJIB</span>
          <span>Foto bersama debitur</span>
          <input type="file" id="photoSelfie" accept="image/*" capture="user" onchange="previewPhoto(this, 'ps-selfie')">
          <button class="photo-remove" onclick="removePhoto(event, 'photoSelfie', 'ps-selfie')">✕</button>
        </div>
      </div>
    </div>

    <div class="field">
      <label class="field-label">Hasil Wawancara & Catatan Cross-Check</label>
      <textarea id="catatanCC" rows="3" placeholder="Ringkasan informasi yang diperoleh dari pihak ketiga..."></textarea>
    </div>

    <div class="nav-bar">
      <button class="btn btn-outline" onclick="prevSection(2)">← Kembali</button>
      <button class="btn btn-primary" onclick="nextSection(2)">Lanjut Jaminan →</button>
    </div>
  </div>
</div>

<!-- ══ SECTION D: PENILAIAN JAMINAN ═══════════════════════════ -->
<div class="section-card" id="sec3">
  <div class="section-header">
    <div class="section-badge">D</div>
    <div>
      <div class="section-title">Penilaian Jaminan (Aset)</div>
      <div class="section-desc">Kondisi, keamanan, dan dokumentasi aset jaminan</div>
    </div>
  </div>
  <div class="section-body">

    <div class="field">
      <label class="field-label">Jenis Jaminan <span class="req">*</span></label>
      <select id="jenisJaminan" onchange="onJaminanChange()" oninput="onFieldInput(this)">
        <option value="">-- Pilih jenis jaminan --</option>
        <option value="tanah">🏗️ Tanah / Sertifikat</option>
        <option value="bangunan">🏠 Tanah & Bangunan</option>
        <option value="kendaraan">🚗 Kendaraan Bermotor</option>
        <option value="mesin">⚙️ Mesin / Peralatan</option>
        <option value="deposito">💰 Deposito</option>
      </select>
      <span class="field-error">Wajib dipilih</span>
    </div>

    <div class="field">
      <label class="field-label">Kondisi Fisik Jaminan <span class="req">*</span></label>
      <div class="radio-group">
        <label class="radio-option"><input type="radio" name="kondisiJaminan" value="Baik" onchange="onFieldInput(this)"><div class="radio-dot"></div>✅ Baik</label>
        <label class="radio-option"><input type="radio" name="kondisiJaminan" value="Cukup" onchange="onFieldInput(this)"><div class="radio-dot"></div>⚠️ Cukup</label>
        <label class="radio-option"><input type="radio" name="kondisiJaminan" value="Perlu Perbaikan" onchange="onFieldInput(this)"><div class="radio-dot"></div>🔧 Perlu Perbaikan</label>
        <label class="radio-option"><input type="radio" name="kondisiJaminan" value="Rusak" onchange="onFieldInput(this)"><div class="radio-dot"></div>❌ Rusak</label>
      </div>
    </div>

    <div class="two-col">
      <div class="field">
        <label class="field-label">Estimasi Nilai Jaminan <span class="req">*</span></label>
        <div class="input-row">
          <span class="input-prefix">Rp</span>
          <input type="number" id="nilaiJaminan" min="0" placeholder="e.g. 300000000" style="flex:1" oninput="onFieldInput(this)">
        </div>
      </div>
      <div class="field">
        <label class="field-label">Nilai Taksasi Bank</label>
        <div class="input-row">
          <span class="input-prefix">Rp</span>
          <input type="number" id="nilaiTaksasi" min="0" placeholder="e.g. 250000000" style="flex:1">
        </div>
      </div>
    </div>

    <div class="divider"></div>

    <div class="field">
      <label class="field-label">Risiko Lokasi Jaminan <span class="req">*</span></label>
      <div class="check-group" style="flex-direction:column; gap:8px;">
        <label class="check-option"><input type="checkbox" id="rBanjir" value="Risiko Banjir"><div class="check-box"></div>🌊 Risiko Banjir</label>
        <label class="check-option"><input type="checkbox" id="rLongsor" value="Risiko Longsor"><div class="check-box"></div>⛰️ Risiko Longsor/Erosi</label>
        <label class="check-option"><input type="checkbox" id="rSengketa" value="Potensi Sengketa"><div class="check-box"></div>⚖️ Potensi Sengketa</label>
        <label class="check-option"><input type="checkbox" id="rAkses" value="Akses Terbatas"><div class="check-box"></div>🚧 Akses Jalan Terbatas (tidak bisa dimasuki truk)</label>
        <label class="check-option"><input type="checkbox" id="rAman" value="Lokasi Aman" checked><div class="check-box"></div>✅ Tidak ada risiko khusus</label>
      </div>
    </div>

    <!-- Foto kendaraan (jika kendaraan) -->
    <div class="conditional" id="cond-fotoKendaraan">
      <div class="divider"></div>
      <div class="field">
        <label class="field-label">📸 Foto Wajib — Kendaraan <span class="req">*</span></label>
        <div class="field-hint" style="margin-bottom:10px;">Foto nomor rangka dan nomor mesin wajib diambil</div>
        <div class="photo-grid">
          <div class="photo-slot required" id="ps-rangka" onclick="triggerPhoto('photoRangka')">
            <span class="photo-icon">🔩</span>
            <span class="photo-label-badge">WAJIB</span>
            <span>No. Rangka</span>
            <input type="file" id="photoRangka" accept="image/*" capture="environment" onchange="previewPhoto(this, 'ps-rangka')">
            <button class="photo-remove" onclick="removePhoto(event, 'photoRangka', 'ps-rangka')">✕</button>
          </div>
          <div class="photo-slot required" id="ps-mesin" onclick="triggerPhoto('photoMesin')">
            <span class="photo-icon">⚙️</span>
            <span class="photo-label-badge">WAJIB</span>
            <span>No. Mesin</span>
            <input type="file" id="photoMesin" accept="image/*" capture="environment" onchange="previewPhoto(this, 'ps-mesin')">
            <button class="photo-remove" onclick="removePhoto(event, 'photoMesin', 'ps-mesin')">✕</button>
          </div>
          <div class="photo-slot" id="ps-kendaraanFull" onclick="triggerPhoto('photoKendaraanFull')">
            <span class="photo-icon">📷</span>
            <span>Foto Keseluruhan</span>
            <input type="file" id="photoKendaraanFull" accept="image/*" capture="environment" onchange="previewPhoto(this, 'ps-kendaraanFull')">
            <button class="photo-remove" onclick="removePhoto(event, 'photoKendaraanFull', 'ps-kendaraanFull')">✕</button>
          </div>
        </div>
      </div>
    </div>

    <!-- Foto tanah/bangunan -->
    <div class="conditional" id="cond-fotoTanah">
      <div class="divider"></div>
      <div class="field">
        <label class="field-label">📸 Foto Wajib — Tanah/Bangunan <span class="req">*</span></label>
        <div class="field-hint" style="margin-bottom:10px;">Foto batas patok dan tampak depan bangunan</div>
        <div class="photo-grid">
          <div class="photo-slot required" id="ps-patok" onclick="triggerPhoto('photoPatok')">
            <span class="photo-icon">📍</span>
            <span class="photo-label-badge">WAJIB</span>
            <span>Batas Patok</span>
            <input type="file" id="photoPatok" accept="image/*" capture="environment" onchange="previewPhoto(this, 'ps-patok')">
            <button class="photo-remove" onclick="removePhoto(event, 'photoPatok', 'ps-patok')">✕</button>
          </div>
          <div class="photo-slot required" id="ps-bangunan" onclick="triggerPhoto('photoBangunan')">
            <span class="photo-icon">🏠</span>
            <span class="photo-label-badge">WAJIB</span>
            <span>Tampak Depan</span>
            <input type="file" id="photoBangunan" accept="image/*" capture="environment" onchange="previewPhoto(this, 'ps-bangunan')">
            <button class="photo-remove" onclick="removePhoto(event, 'photoBangunan', 'ps-bangunan')">✕</button>
          </div>
          <div class="photo-slot" id="ps-sertifikat" onclick="triggerPhoto('photoSertifikat')">
            <span class="photo-icon">📜</span>
            <span>Sertifikat</span>
            <input type="file" id="photoSertifikat" accept="image/*" capture="environment" onchange="previewPhoto(this, 'ps-sertifikat')">
            <button class="photo-remove" onclick="removePhoto(event, 'photoSertifikat', 'ps-sertifikat')">✕</button>
          </div>
        </div>
      </div>
    </div>

    <div class="divider"></div>

    <div class="field">
      <label class="field-label">📸 Foto Kondisi Tempat Usaha (Umum) <span class="req">*</span></label>
      <div class="photo-grid">
        <div class="photo-slot required" id="ps-usaha1" onclick="triggerPhoto('photoUsaha1')">
          <span class="photo-icon">🏪</span>
          <span class="photo-label-badge">WAJIB</span>
          <span>Tampak Depan</span>
          <input type="file" id="photoUsaha1" accept="image/*" capture="environment" onchange="previewPhoto(this, 'ps-usaha1')">
          <button class="photo-remove" onclick="removePhoto(event, 'photoUsaha1', 'ps-usaha1')">✕</button>
        </div>
        <div class="photo-slot" id="ps-usaha2" onclick="triggerPhoto('photoUsaha2')">
          <span class="photo-icon">📦</span>
          <span>Area Produk/Stok</span>
          <input type="file" id="photoUsaha2" accept="image/*" capture="environment" onchange="previewPhoto(this, 'ps-usaha2')">
          <button class="photo-remove" onclick="removePhoto(event, 'photoUsaha2', 'ps-usaha2')">✕</button>
        </div>
        <div class="photo-slot" id="ps-usaha3" onclick="triggerPhoto('photoUsaha3')">
          <span class="photo-icon">📸</span>
          <span>Suasana Usaha</span>
          <input type="file" id="photoUsaha3" accept="image/*" capture="environment" onchange="previewPhoto(this, 'ps-usaha3')">
          <button class="photo-remove" onclick="removePhoto(event, 'photoUsaha3', 'ps-usaha3')">✕</button>
        </div>
      </div>
    </div>

    <div class="field">
      <label class="field-label">Catatan Penilaian Jaminan</label>
      <textarea id="catatanJaminan" rows="3" placeholder="Deskripsi tambahan kondisi jaminan, lokasi, akses..."></textarea>
    </div>

    <div class="nav-bar">
      <button class="btn btn-outline" onclick="prevSection(3)">← Kembali</button>
      <button class="btn btn-primary" onclick="nextSection(3)">Lanjut Analisis Keuangan →</button>
    </div>
  </div>
</div>

<!-- ══ SECTION E: KEUANGAN & RASIO ═════════════════════════════ -->
<div class="section-card" id="sec4">
  <div class="section-header">
    <div class="section-badge">E</div>
    <div>
      <div class="section-title">Analisis Keuangan & Rasio DHI</div>
      <div class="section-desc">Kalkulasi otomatis Rasio Hutang terhadap Pendapatan Bersih</div>
    </div>
  </div>
  <div class="section-body">

    <div class="alert alert-info">
      <span class="alert-icon">📊</span>
      <span>Isi data keuangan di bawah. Rasio <strong>Debt-to-Income (DHI)</strong> akan dihitung otomatis sebagai dasar rekomendasi kelayakan kredit.</span>
    </div>

    <div class="two-col">
      <div class="field">
        <label class="field-label">Omzet/Penjualan Kotor per Bulan <span class="req">*</span></label>
        <div class="input-row">
          <span class="input-prefix">Rp</span>
          <input type="number" id="omzetBulanan" min="0" placeholder="e.g. 50000000" style="flex:1" oninput="hitungKeuangan()">
        </div>
        <div class="field-hint">Gunakan angka verifikasi (bukan klaim)</div>
      </div>
      <div class="field">
        <label class="field-label">HPP / Biaya Pokok per Bulan <span class="req">*</span></label>
        <div class="input-row">
          <span class="input-prefix">Rp</span>
          <input type="number" id="hpp" min="0" placeholder="e.g. 30000000" style="flex:1" oninput="hitungKeuangan()">
        </div>
        <div class="field-hint">Harga pokok barang / bahan baku</div>
      </div>
    </div>

    <div class="field">
      <label class="field-label">Biaya Operasional per Bulan <span class="req">*</span></label>
      <div class="input-row">
        <span class="input-prefix">Rp</span>
        <input type="number" id="biayaOps" min="0" placeholder="e.g. 8000000" style="flex:1" oninput="hitungKeuangan()">
      </div>
      <div class="field-hint">Gaji karyawan, sewa, listrik, dll.</div>
    </div>

    <div class="divider"></div>

    <div class="field">
      <label class="field-label">Total Cicilan/Hutang Existing per Bulan <span class="req">*</span></label>
      <div class="input-row">
        <span class="input-prefix">Rp</span>
        <input type="number" id="hutangExisting" min="0" placeholder="e.g. 2000000" style="flex:1" oninput="hitungKeuangan()">
      </div>
      <div class="field-hint">Semua kewajiban bulanan yang sudah ada sebelum pengajuan ini</div>
    </div>

    <div class="two-col">
      <div class="field">
        <label class="field-label">Plafond Kredit Diajukan <span class="req">*</span></label>
        <div class="input-row">
          <span class="input-prefix">Rp</span>
          <input type="number" id="plafond" min="0" placeholder="e.g. 100000000" style="flex:1" oninput="hitungKeuangan()">
        </div>
      </div>
      <div class="field">
        <label class="field-label">Estimasi Angsuran Baru/Bulan <span class="req">*</span></label>
        <div class="input-row">
          <span class="input-prefix">Rp</span>
          <input type="number" id="angsuranBaru" min="0" placeholder="e.g. 3500000" style="flex:1" oninput="hitungKeuangan()">
        </div>
      </div>
    </div>

    <!-- HASIL KALKULASI -->
    <div id="kalkulasiHasil" style="display:none">
      <div class="divider"></div>
      <div style="font-size:12px;font-weight:700;color:var(--gray-dark);text-transform:uppercase;letter-spacing:0.5px;margin-bottom:12px;">Hasil Kalkulasi Otomatis</div>

      <div class="calc-row">
        <span>Omzet / Penjualan Bruto</span>
        <strong id="c-omzet">-</strong>
      </div>
      <div class="calc-row">
        <span>HPP + Biaya Operasional</span>
        <strong id="c-biaya" class="color-red">-</strong>
      </div>
      <div class="calc-row" style="background:var(--offwhite);padding:10px;border-radius:8px;margin:4px 0;">
        <span style="font-weight:700;">💰 Pendapatan Bersih / Bulan</span>
        <strong id="c-pendapatan" class="color-green" style="font-size:16px;">-</strong>
      </div>
      <div class="calc-row">
        <span>Hutang Existing / Bulan</span>
        <strong id="c-existing" class="color-red">-</strong>
      </div>
      <div class="calc-row">
        <span>Angsuran Baru / Bulan</span>
        <strong id="c-angsuran" class="color-red">-</strong>
      </div>
      <div class="calc-row" style="background:var(--offwhite);padding:10px;border-radius:8px;">
        <span style="font-weight:700;">📋 Total Kewajiban / Bulan</span>
        <strong id="c-totalHutang" class="color-red" style="font-size:16px;">-</strong>
      </div>

      <div class="ratio-card">
        <div class="ratio-title">Rasio Hutang terhadap Pendapatan Bersih (DHI)</div>
        <div class="ratio-value" id="r-persen">- %</div>
        <div class="ratio-label" id="r-formula">Total Kewajiban ÷ Pendapatan Bersih</div>
        <div class="ratio-bar-wrap">
          <div class="ratio-track">
            <div class="ratio-fill" id="r-bar" style="background:var(--teal);width:0%"></div>
          </div>
          <div class="ratio-legend">
            <span>0%</span><span>30%</span><span>50%</span><span>100%+</span>
          </div>
        </div>
        <div class="ratio-verdict" id="r-verdict"></div>
      </div>

      <div class="field" style="margin-top:16px;">
        <label class="field-label">Rekomendasi Analis <span class="req">*</span></label>
        <div class="radio-group col">
          <label class="radio-option"><input type="radio" name="rekomendasi" value="Layak — Dapat Disetujui"><div class="radio-dot"></div>✅ Layak — Dapat Disetujui</label>
          <label class="radio-option"><input type="radio" name="rekomendasi" value="Layak Bersyarat — Perlu Mitigasi Tambahan"><div class="radio-dot"></div>⚠️ Layak Bersyarat — Perlu Mitigasi Tambahan</label>
          <label class="radio-option"><input type="radio" name="rekomendasi" value="Tidak Layak — Tolak"><div class="radio-dot"></div>❌ Tidak Layak — Tolak</label>
        </div>
      </div>

      <div class="field">
        <label class="field-label">Catatan & Rekomendasi Akhir</label>
        <textarea id="catatanAkhir" rows="4" placeholder="Tuliskan kesimpulan OTS, catatan risiko, dan rekomendasi Anda..."></textarea>
      </div>
    </div>

    <div id="kalkulasiPrompt" style="padding:20px;text-align:center;color:var(--gray)">
      <div style="font-size:32px;margin-bottom:8px">📊</div>
      <div style="font-size:13px">Isi data keuangan di atas untuk melihat hasil kalkulasi rasio DHI secara otomatis</div>
    </div>

    <div class="nav-bar">
      <button class="btn btn-outline" onclick="prevSection(4)">← Kembali</button>
      <button class="btn btn-success" onclick="submitForm()">✅ Submit & Export Excel</button>
    </div>
  </div>
</div>

<!-- ══ COMPLETION SCREEN ═══════════════════════════════════════ -->
<div class="completion-screen" id="completionScreen">
  <div class="completion-icon">🎉</div>
  <div class="completion-title">OTS Berhasil Diselesaikan!</div>
  <div class="completion-sub">Data verifikasi lapangan telah lengkap.<br>Ekspor laporan ke Excel untuk dimasukkan ke MAK.</div>

  <div class="export-card">
    <h3>📥 Ekspor Laporan</h3>
    <button class="btn btn-success" style="margin-bottom:10px;width:100%" onclick="exportExcel()">
      📊 Download Laporan Excel (.xlsx)
    </button>
    <button class="btn btn-outline" style="width:100%" onclick="resetForm()">
      🔄 Mulai OTS Baru
    </button>
  </div>

  <div id="summaryCard" class="export-card" style="text-align:left">
    <h3>📋 Ringkasan OTS</h3>
    <div id="summaryContent"></div>
  </div>
</div>

</div><!-- /container -->

<script>
// ══════════════════════════════════════════════════════════
// STATE
// ══════════════════════════════════════════════════════════
let currentSection = 0;
let gpsData = null;
let skalaValue = 0;
let formData = {};

// ── CLOCK ──
function updateClock() {
  const now = new Date();
  document.getElementById('liveClock').textContent =
    now.toLocaleTimeString('id-ID', {hour:'2-digit', minute:'2-digit'});
  document.getElementById('liveDate').textContent =
    now.toLocaleDateString('id-ID', {weekday:'short', day:'numeric', month:'short', year:'numeric'});
}
setInterval(updateClock, 1000);
updateClock();

// ── OTS DATE ──
window.addEventListener('DOMContentLoaded', () => {
  const now = new Date();
  document.getElementById('tglOts').value =
    now.toLocaleDateString('id-ID', {weekday:'long', year:'numeric', month:'long', day:'numeric'}) +
    ' ' + now.toLocaleTimeString('id-ID', {hour:'2-digit', minute:'2-digit'});
});

// ══════════════════════════════════════════════════════════
// NAVIGATION
// ══════════════════════════════════════════════════════════
function goSection(idx) {
  currentSection = idx;
  document.querySelectorAll('.section-card').forEach((el, i) => {
    el.classList.toggle('active', i === idx);
  });
  document.querySelectorAll('.tab-btn').forEach((btn, i) => {
    btn.classList.toggle('active', i === idx);
  });
  window.scrollTo({ top: 0, behavior: 'smooth' });
  updateProgress();
}

function nextSection(idx) {
  if (!validateSection(idx)) return;
  if (idx < 4) goSection(idx + 1);
}

function prevSection(idx) {
  if (idx > 0) goSection(idx - 1);
}

// ══════════════════════════════════════════════════════════
// VALIDATION
// ══════════════════════════════════════════════════════════
function validateSection(idx) {
  let valid = true;

  if (idx === 0) {
    valid &= requireField('nama', 'f-nama');
    valid &= requireField('cif', 'f-cif');
    valid &= requireField('alamat', 'f-alamat');
    valid &= requireField('sektor', 'f-sektor');
    valid &= requireField('tujuan', 'f-tujuan');
    if (!gpsData) {
      alert('⚠️ GPS belum diambil!\n\nTekan tombol "Ambil GPS" terlebih dahulu untuk memverifikasi lokasi kunjungan.');
      valid = false;
    }
  }
  if (idx === 1) {
    if (!skalaValue) {
      alert('⚠️ Skala kesibukan usaha belum dipilih.'); valid = false;
    }
    valid &= requireField('karyawanKlaim', null);
    valid &= requireField('karyawanAktual', null);
  }
  if (idx === 2) {
    valid &= requireField('lamaKlaim', null);
    valid &= requireField('lamaVerif', null);
    valid &= requireField('omzetKlaim', null);
    valid &= requireField('omzetVerif', null);
    // Check mandatory photos
    const mandatoryPhotos = ['photoNota1','photoNota2','photoNota3','photoSelfie'];
    const missing = mandatoryPhotos.filter(id => {
      const el = document.getElementById(id);
      return !el || !el.files || !el.files.length;
    });
    if (missing.length > 0) {
      alert('⚠️ Foto wajib belum lengkap!\n\nPastikan 3 foto nota dan 1 foto bersama debitur sudah diunggah.');
      valid = false;
    }
  }
  if (idx === 3) {
    valid &= requireField('jenisJaminan', null);
    valid &= requireField('nilaiJaminan', null);
    // Check jaminan-specific photos
    const jj = document.getElementById('jenisJaminan').value;
    if (jj === 'kendaraan') {
      const kMissing = ['photoRangka','photoMesin'].filter(id => {
        const el = document.getElementById(id);
        return !el || !el.files || !el.files.length;
      });
      if (kMissing.length) { alert('⚠️ Foto nomor rangka dan nomor mesin wajib diupload untuk jaminan kendaraan!'); valid = false; }
    }
    if (['tanah','bangunan'].includes(jj)) {
      const tMissing = ['photoPatok','photoBangunan'].filter(id => {
        const el = document.getElementById(id);
        return !el || !el.files || !el.files.length;
      });
      if (tMissing.length) { alert('⚠️ Foto patok dan tampak depan wajib diupload untuk jaminan tanah/bangunan!'); valid = false; }
    }
    const usahaMissing = ['photoUsaha1'].filter(id => {
      const el = document.getElementById(id);
      return !el || !el.files || !el.files.length;
    });
    if (usahaMissing.length) { alert('⚠️ Foto tampak depan tempat usaha wajib diupload!'); valid = false; }
  }

  if (!valid) {
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }
  return !!valid;
}

function requireField(id, wrapId) {
  const el = document.getElementById(id);
  if (!el) return true;
  const val = el.value.trim();
  if (!val) {
    if (wrapId) {
      const wrap = document.getElementById(wrapId);
      if (wrap) wrap.classList.add('invalid');
    }
    return false;
  } else {
    if (wrapId) {
      const wrap = document.getElementById(wrapId);
      if (wrap) wrap.classList.remove('invalid');
    }
    return true;
  }
}

function onFieldInput(el) {
  // Remove invalid class on input
  const wrap = el.closest('.field');
  if (wrap) wrap.classList.remove('invalid');
  updateProgress();
}

// ══════════════════════════════════════════════════════════
// GPS
// ══════════════════════════════════════════════════════════
function captureGPS() {
  const btn = document.getElementById('gpsBtn');
  const status = document.getElementById('gpsStatus');
  btn.disabled = true;
  btn.textContent = '🔄 Mengambil...';
  status.className = 'gps-status';
  status.textContent = 'Mengambil koordinat GPS... (mohon tunggu)';

  if (!navigator.geolocation) {
    status.className = 'gps-status error';
    status.textContent = '❌ Browser tidak mendukung GPS. Gunakan Chrome atau Safari.';
    btn.disabled = false;
    btn.textContent = '📡 Coba Lagi';
    return;
  }

  navigator.geolocation.getCurrentPosition(
    (pos) => {
      gpsData = {
        lat: pos.coords.latitude.toFixed(6),
        lng: pos.coords.longitude.toFixed(6),
        acc: Math.round(pos.coords.accuracy)
      };
      document.getElementById('gpsLat').value = gpsData.lat;
      document.getElementById('gpsLng').value = gpsData.lng;
      document.getElementById('gpsAcc').value = gpsData.acc;

      status.className = 'gps-status success';
      status.innerHTML = `✅ <strong>Lokasi terverifikasi!</strong><br>
        📍 Lat: ${gpsData.lat}, Lng: ${gpsData.lng}<br>
        🎯 Akurasi: ±${gpsData.acc} meter<br>
        🗺️ <a href="https://maps.google.com/?q=${gpsData.lat},${gpsData.lng}" target="_blank" style="color:inherit">Lihat di Google Maps</a>`;
      btn.textContent = '📡 Update GPS';
      btn.disabled = false;
      updateProgress();
    },
    (err) => {
      const msgs = {
        1: 'Izin GPS ditolak. Aktifkan izin lokasi di pengaturan browser.',
        2: 'Sinyal GPS tidak ditemukan. Coba di area terbuka.',
        3: 'Waktu habis. Coba lagi di area dengan sinyal lebih baik.'
      };
      status.className = 'gps-status error';
      status.textContent = '❌ ' + (msgs[err.code] || 'Error GPS tidak diketahui.');
      btn.textContent = '📡 Coba Lagi';
      btn.disabled = false;
    },
    { enableHighAccuracy: true, timeout: 15000, maximumAge: 0 }
  );
}

// ══════════════════════════════════════════════════════════
// SEKTOR LOGIC BRANCHING
// ══════════════════════════════════════════════════════════
const sektorLabels = {
  dagang: '🛒 Perdagangan',
  jasa: '🔧 Jasa',
  manufaktur: '🏭 Manufaktur',
  pertanian: '🌾 Pertanian',
  lainnya: '📦 Lainnya'
};

function onSektorChange() {
  const sektor = document.getElementById('sektor').value;
  const badge = document.getElementById('sektorBadge');
  const label = document.getElementById('sektorLabel');

  if (sektor) {
    badge.style.display = 'inline-flex';
    label.textContent = sektorLabels[sektor] || sektor;
  } else {
    badge.style.display = 'none';
  }

  // Show/hide conditional sections
  show('cond-stok', ['dagang','manufaktur','pertanian'].includes(sektor));
  show('cond-mesin', sektor === 'manufaktur');
  show('cond-jasa', sektor === 'jasa');
  updateProgress();
}

function onJaminanChange() {
  const j = document.getElementById('jenisJaminan').value;
  show('cond-fotoKendaraan', j === 'kendaraan');
  show('cond-fotoTanah', ['tanah','bangunan'].includes(j));
}

function show(id, visible) {
  const el = document.getElementById(id);
  if (el) el.classList.toggle('show', visible);
}

// ══════════════════════════════════════════════════════════
// SCALE RATING
// ══════════════════════════════════════════════════════════
function setScale(val) {
  skalaValue = val;
  document.getElementById('skala').value = val;
  document.querySelectorAll('.scale-btn').forEach((btn, i) => {
    btn.classList.toggle('selected', i < val);
  });
  updateProgress();
}

// ══════════════════════════════════════════════════════════
// KARYAWAN SELISIH
// ══════════════════════════════════════════════════════════
function hitungSelisih() {
  const klaim = parseInt(document.getElementById('karyawanKlaim').value) || 0;
  const aktual = parseInt(document.getElementById('karyawanAktual').value) || 0;
  const wrap = document.getElementById('selisihKaryawan');
  const txt = document.getElementById('selisihKaryawanText');
  if (klaim > 0 && aktual >= 0) {
    const selisih = klaim - aktual;
    const pct = klaim > 0 ? Math.abs(selisih / klaim * 100).toFixed(0) : 0;
    if (selisih > 0) {
      txt.innerHTML = `⚠️ <strong>Deviasi Karyawan:</strong> Klaim ${klaim} orang, aktual terlihat ${aktual} orang (selisih ${selisih} orang / ${pct}%). Perlu dianalisis lebih lanjut.`;
      wrap.style.display = 'flex';
    } else if (selisih < 0) {
      txt.innerHTML = `ℹ️ Karyawan aktual (${aktual}) lebih banyak dari klaim (${klaim}). Kemungkinan karyawan harian/borongan.`;
      wrap.style.display = 'flex';
    } else {
      wrap.style.display = 'none';
    }
  } else {
    wrap.style.display = 'none';
  }
}

// ══════════════════════════════════════════════════════════
// KALKULASI KEUANGAN & RASIO DHI
// ══════════════════════════════════════════════════════════
function hitungKeuangan() {
  const omzet = parseFloat(document.getElementById('omzetBulanan').value) || 0;
  const hpp = parseFloat(document.getElementById('hpp').value) || 0;
  const ops = parseFloat(document.getElementById('biayaOps').value) || 0;
  const existing = parseFloat(document.getElementById('hutangExisting').value) || 0;
  const angsuran = parseFloat(document.getElementById('angsuranBaru').value) || 0;

  if (!omzet) {
    document.getElementById('kalkulasiHasil').style.display = 'none';
    document.getElementById('kalkulasiPrompt').style.display = 'block';
    return;
  }

  document.getElementById('kalkulasiHasil').style.display = 'block';
  document.getElementById('kalkulasiPrompt').style.display = 'none';

  const totalBiaya = hpp + ops;
  const pendapatan = omzet - totalBiaya;
  const totalHutang = existing + angsuran;
  const rasio = pendapatan > 0 ? (totalHutang / pendapatan * 100) : 0;

  const fmt = n => 'Rp ' + Math.abs(n).toLocaleString('id-ID');

  document.getElementById('c-omzet').textContent = fmt(omzet);
  document.getElementById('c-biaya').textContent = '- ' + fmt(totalBiaya);
  document.getElementById('c-pendapatan').textContent = pendapatan >= 0 ? fmt(pendapatan) : '- ' + fmt(pendapatan);
  document.getElementById('c-existing').textContent = '- ' + fmt(existing);
  document.getElementById('c-angsuran').textContent = '- ' + fmt(angsuran);
  document.getElementById('c-totalHutang').textContent = fmt(totalHutang);

  // Pendapatan color
  document.getElementById('c-pendapatan').className = pendapatan >= 0 ? 'color-green' : 'color-red';

  // Ratio
  document.getElementById('r-persen').textContent = rasio.toFixed(1) + '%';
  document.getElementById('r-formula').textContent =
    `${fmt(totalHutang)} ÷ ${fmt(pendapatan)} = ${rasio.toFixed(1)}%`;

  const barW = Math.min(rasio, 100);
  let barColor, verdict, verdictClass;

  if (rasio <= 30) {
    barColor = '#02C39A';
    verdict = '✅ RASIO SEHAT — Debitur memiliki kemampuan bayar yang baik. Direkomendasikan untuk disetujui.';
    verdictClass = 'verdict-good';
  } else if (rasio <= 50) {
    barColor = '#F39C12';
    verdict = '⚠️ RASIO PERLU PERHATIAN — Kemampuan bayar cukup, namun perlu mitigasi risiko tambahan.';
    verdictClass = 'verdict-warn';
  } else {
    barColor = '#E74C3C';
    verdict = '❌ RASIO TINGGI — Beban hutang melebihi 50% pendapatan bersih. Risiko gagal bayar tinggi.';
    verdictClass = 'verdict-bad';
  }

  document.getElementById('r-bar').style.cssText = `width:${barW}%;background:${barColor};`;
  const vEl = document.getElementById('r-verdict');
  vEl.textContent = verdict;
  vEl.className = 'ratio-verdict ' + verdictClass;
  updateProgress();
}

// ══════════════════════════════════════════════════════════
// PHOTO UPLOAD
// ══════════════════════════════════════════════════════════
function triggerPhoto(id) {
  document.getElementById(id).click();
}

function previewPhoto(input, slotId) {
  if (input.files && input.files[0]) {
    const reader = new FileReader();
    reader.onload = e => {
      const slot = document.getElementById(slotId);
      // Remove existing img
      const existing = slot.querySelector('img');
      if (existing) existing.remove();
      const img = document.createElement('img');
      img.src = e.target.result;
      slot.appendChild(img);
      slot.classList.add('uploaded');
      slot.classList.remove('required');
    };
    reader.readAsDataURL(input.files[0]);
    updateProgress();
  }
}

function removePhoto(e, inputId, slotId) {
  e.stopPropagation();
  const input = document.getElementById(inputId);
  const slot = document.getElementById(slotId);
  input.value = '';
  const img = slot.querySelector('img');
  if (img) img.remove();
  slot.classList.remove('uploaded');
  if (['photoNota1','photoNota2','photoNota3','photoSelfie','photoRangka','photoMesin','photoPatok','photoBangunan','photoUsaha1'].includes(inputId)) {
    slot.classList.add('required');
  }
  updateProgress();
}

// ══════════════════════════════════════════════════════════
// PROGRESS
// ══════════════════════════════════════════════════════════
function updateProgress() {
  let filled = 0, total = 12;
  if (document.getElementById('nama').value.trim()) filled++;
  if (document.getElementById('cif').value.trim()) filled++;
  if (document.getElementById('sektor').value) filled++;
  if (gpsData) filled++;
  if (skalaValue) filled++;
  if (document.getElementById('karyawanKlaim').value) filled++;
  if (document.getElementById('omzetKlaim').value) filled++;
  const photoSelfie = document.getElementById('photoSelfie');
  if (photoSelfie.files && photoSelfie.files.length) filled++;
  if (document.getElementById('jenisJaminan').value) filled++;
  if (document.getElementById('omzetBulanan').value) filled++;
  if (document.getElementById('angsuranBaru').value) filled++;
  if (document.getElementById('plafond').value) filled++;

  const pct = Math.round(filled / total * 100);
  document.getElementById('progressFill').style.width = pct + '%';
  document.getElementById('progressPct').textContent = pct + '%';

  // Mark done tabs
  const tabs = document.querySelectorAll('.tab-btn');
  // Simple: mark previous tabs as done
  tabs.forEach((t, i) => {
    if (i < currentSection) t.classList.add('done');
    else t.classList.remove('done');
  });
}

// ══════════════════════════════════════════════════════════
// SUBMIT
// ══════════════════════════════════════════════════════════
function submitForm() {
  if (!validateSection(4)) return;

  // Collect form data
  const getVal = id => { const el = document.getElementById(id); return el ? el.value : ''; };
  const getRadio = name => { const el = document.querySelector(`input[name="${name}"]:checked`); return el ? el.value : ''; };

  formData = {
    // A
    nama: getVal('nama'),
    cif: getVal('cif'),
    alamat: getVal('alamat'),
    sektor: document.getElementById('sektor').options[document.getElementById('sektor').selectedIndex]?.text || '',
    tujuan: getVal('tujuan'),
    analis: getVal('analis'),
    tglOts: getVal('tglOts'),
    gpsLat: getVal('gpsLat'),
    gpsLng: getVal('gpsLng'),
    gpsAkurasi: getVal('gpsAcc') + ' meter',
    // B
    skalakesibukan: skalaValue,
    karyawanKlaim: getVal('karyawanKlaim'),
    karyawanAktual: getVal('karyawanAktual'),
    kondisiStok: getRadio('stok'),
    kondisiMesin: getRadio('mesin'),
    aktivitasKendaraan: getRadio('kendaraan'),
    catatanObservasi: getVal('catatanObservasi'),
    // C
    lamaUsahaKlaim: getVal('lamaKlaim') + ' tahun',
    lamaUsahaVerif: getVal('lamaVerif') + ' tahun',
    sumberInfoCC: getRadio('sumber'),
    jamSibuk: getVal('jamSibuk'),
    omzetKlaim: 'Rp ' + parseInt(getVal('omzetKlaim')).toLocaleString('id-ID'),
    omzetVerif: 'Rp ' + parseInt(getVal('omzetVerif')).toLocaleString('id-ID'),
    catatanCrossCheck: getVal('catatanCC'),
    // D
    jenisJaminan: document.getElementById('jenisJaminan').options[document.getElementById('jenisJaminan').selectedIndex]?.text || '',
    kondisiJaminan: getRadio('kondisiJaminan'),
    nilaiJaminan: 'Rp ' + parseInt(getVal('nilaiJaminan')).toLocaleString('id-ID'),
    nilaiTaksasi: getVal('nilaiTaksasi') ? 'Rp ' + parseInt(getVal('nilaiTaksasi')).toLocaleString('id-ID') : '-',
    risikoLokasi: getRisikoLokasi(),
    catatanJaminan: getVal('catatanJaminan'),
    // E
    omzetBulanan: 'Rp ' + parseInt(getVal('omzetBulanan')).toLocaleString('id-ID'),
    hpp: 'Rp ' + parseInt(getVal('hpp')).toLocaleString('id-ID'),
    biayaOps: 'Rp ' + parseInt(getVal('biayaOps')).toLocaleString('id-ID'),
    pendapatanBersih: getPendapatanBersih(),
    hutangExisting: 'Rp ' + parseInt(getVal('hutangExisting')).toLocaleString('id-ID'),
    angsuranBaru: 'Rp ' + parseInt(getVal('angsuranBaru')).toLocaleString('id-ID'),
    totalKewajiban: getTotalKewajiban(),
    plafond: 'Rp ' + parseInt(getVal('plafond')).toLocaleString('id-ID'),
    rasioDHI: getRasioDHI(),
    rekomendasi: getRadio('rekomendasi'),
    catatanAkhir: getVal('catatanAkhir'),
  };

  // Show completion
  document.querySelectorAll('.section-card').forEach(el => el.classList.remove('active'));
  document.getElementById('sectionTabs').style.display = 'none';

  const cs = document.getElementById('completionScreen');
  cs.classList.add('show');
  document.getElementById('progressFill').style.width = '100%';
  document.getElementById('progressPct').textContent = '100%';

  buildSummary();
}

function getRisikoLokasi() {
  const checks = ['rBanjir','rLongsor','rSengketa','rAkses','rAman'];
  return checks.filter(id => document.getElementById(id)?.checked)
    .map(id => document.getElementById(id).value).join(', ') || 'Tidak ada';
}

function getPendapatanBersih() {
  const omzet = parseFloat(document.getElementById('omzetBulanan').value) || 0;
  const hpp = parseFloat(document.getElementById('hpp').value) || 0;
  const ops = parseFloat(document.getElementById('biayaOps').value) || 0;
  return 'Rp ' + (omzet - hpp - ops).toLocaleString('id-ID');
}

function getTotalKewajiban() {
  const existing = parseFloat(document.getElementById('hutangExisting').value) || 0;
  const angsuran = parseFloat(document.getElementById('angsuranBaru').value) || 0;
  return 'Rp ' + (existing + angsuran).toLocaleString('id-ID');
}

function getRasioDHI() {
  const omzet = parseFloat(document.getElementById('omzetBulanan').value) || 0;
  const hpp = parseFloat(document.getElementById('hpp').value) || 0;
  const ops = parseFloat(document.getElementById('biayaOps').value) || 0;
  const existing = parseFloat(document.getElementById('hutangExisting').value) || 0;
  const angsuran = parseFloat(document.getElementById('angsuranBaru').value) || 0;
  const pendapatan = omzet - hpp - ops;
  const totalHutang = existing + angsuran;
  const rasio = pendapatan > 0 ? (totalHutang / pendapatan * 100).toFixed(1) : 'N/A';
  const verdict = parseFloat(rasio) <= 30 ? 'SEHAT' : parseFloat(rasio) <= 50 ? 'PERLU PERHATIAN' : 'RISIKO TINGGI';
  return rasio + '% (' + verdict + ')';
}

function buildSummary() {
  const fields = [
    ['Debitur', formData.nama],
    ['No. CIF', formData.cif],
    ['Sektor', formData.sektor],
    ['GPS', `${formData.gpsLat}, ${formData.gpsLng} (±${formData.gpsAkurasi})`],
    ['Omzet Verifikasi', formData.omzetVerif],
    ['Pendapatan Bersih', formData.pendapatanBersih],
    ['Total Kewajiban', formData.totalKewajiban],
    ['Rasio DHI', formData.rasioDHI],
    ['Rekomendasi', formData.rekomendasi],
  ];
  const html = fields.map(([k,v]) =>
    `<div class="calc-row"><span>${k}</span><strong>${v || '-'}</strong></div>`
  ).join('');
  document.getElementById('summaryContent').innerHTML = html;
}

// ══════════════════════════════════════════════════════════
// EXCEL EXPORT
// ══════════════════════════════════════════════════════════
function exportExcel() {
  const wb = XLSX.utils.book_new();

  const rows = [
    ['LAPORAN VERIFIKASI LAPANGAN (OTS)', '', '', ''],
    ['Digital Smart-OTS', '', '', ''],
    [''],
    ['BAGIAN A — IDENTITAS & GEOTAGGING', '', '', ''],
    ['Nama Debitur', formData.nama, '', ''],
    ['No. CIF / Rekening', formData.cif, '', ''],
    ['Alamat Usaha', formData.alamat, '', ''],
    ['Sektor Usaha', formData.sektor, '', ''],
    ['Tujuan Kredit', formData.tujuan, '', ''],
    ['Nama Analis', formData.analis, '', ''],
    ['Tanggal OTS', formData.tglOts, '', ''],
    ['GPS Latitude', formData.gpsLat, '', ''],
    ['GPS Longitude', formData.gpsLng, '', ''],
    ['GPS Akurasi', formData.gpsAkurasi, '', ''],
    [''],
    ['BAGIAN B — VERIFIKASI KAPASITAS USAHA', '', '', ''],
    ['Skala Kesibukan (1-5)', formData.skalakesibukan, '', ''],
    ['Karyawan (Klaim Nasabah)', formData.karyawanKlaim, '', ''],
    ['Karyawan (Aktual Terlihat)', formData.karyawanAktual, '', ''],
    ['Kondisi Stok', formData.kondisiStok || '-', '', ''],
    ['Kondisi Mesin', formData.kondisiMesin || '-', '', ''],
    ['Aktivitas Kendaraan Angkut', formData.aktivitasKendaraan, '', ''],
    ['Catatan Observasi', formData.catatanObservasi || '-', '', ''],
    [''],
    ['BAGIAN C — WAWANCARA SILANG (CROSS-CHECK)', '', '', ''],
    ['Lama Usaha (Klaim)', formData.lamaUsahaKlaim, '', ''],
    ['Lama Usaha (Verifikasi)', formData.lamaUsahaVerif, '', ''],
    ['Sumber Informasi', formData.sumberInfoCC, '', ''],
    ['Jam Tersibuk', formData.jamSibuk, '', ''],
    ['Omzet/Bulan (Klaim)', formData.omzetKlaim, '', ''],
    ['Omzet/Bulan (Verifikasi)', formData.omzetVerif, '', ''],
    ['Catatan Cross-Check', formData.catatanCrossCheck || '-', '', ''],
    [''],
    ['BAGIAN D — PENILAIAN JAMINAN', '', '', ''],
    ['Jenis Jaminan', formData.jenisJaminan, '', ''],
    ['Kondisi Fisik', formData.kondisiJaminan, '', ''],
    ['Nilai Estimasi', formData.nilaiJaminan, '', ''],
    ['Nilai Taksasi Bank', formData.nilaiTaksasi, '', ''],
    ['Risiko Lokasi', formData.risikoLokasi, '', ''],
    ['Catatan Jaminan', formData.catatanJaminan || '-', '', ''],
    [''],
    ['BAGIAN E — ANALISIS KEUANGAN', '', '', ''],
    ['Omzet Bulanan (Terverifikasi)', formData.omzetBulanan, '', ''],
    ['HPP / Biaya Pokok', formData.hpp, '', ''],
    ['Biaya Operasional', formData.biayaOps, '', ''],
    ['PENDAPATAN BERSIH / BULAN', formData.pendapatanBersih, '', ''],
    ['Hutang Existing / Bulan', formData.hutangExisting, '', ''],
    ['Angsuran Baru / Bulan', formData.angsuranBaru, '', ''],
    ['TOTAL KEWAJIBAN / BULAN', formData.totalKewajiban, '', ''],
    ['Plafond Kredit Diajukan', formData.plafond, '', ''],
    ['RASIO DHI (Debt-to-Income)', formData.rasioDHI, '', ''],
    [''],
    ['REKOMENDASI & KESIMPULAN', '', '', ''],
    ['Rekomendasi Analis', formData.rekomendasi, '', ''],
    ['Catatan Akhir', formData.catatanAkhir || '-', '', ''],
  ];

  const ws = XLSX.utils.aoa_to_sheet(rows);

  // Column widths
  ws['!cols'] = [{ wch: 35 }, { wch: 45 }, { wch: 20 }, { wch: 20 }];

  // Style headers (basic - bold for section headers)
  ['A1','A4','A15','A23','A32','A39','A50','A57'].forEach(ref => {
    if (ws[ref]) ws[ref].s = { font: { bold: true, sz: 12 }, fill: { fgColor: { rgb: "0A2342" } }, font: { bold: true, color: { rgb: "FFFFFF" } } };
  });

  XLSX.utils.book_append_sheet(wb, ws, 'Laporan OTS');

  const fname = `OTS_${(formData.nama||'Debitur').replace(/\s+/g,'-')}_${new Date().toISOString().slice(0,10)}.xlsx`;
  XLSX.writeFile(wb, fname);
}

// ══════════════════════════════════════════════════════════
// RESET
// ══════════════════════════════════════════════════════════
function resetForm() {
  if (!confirm('Reset form? Semua data yang belum di-export akan hilang.')) return;
  location.reload();
}
</script>
</body>
</html>
