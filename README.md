<!DOCTYPE html>
<html lang="tr">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>EstateFlow CRM v11</title>
<link href="https://fonts.googleapis.com/css2?family=Playfair+Display:wght@400;600;700&family=DM+Sans:wght@300;400;500;600&display=swap" rel="stylesheet">
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js"></script>
<style>
  :root {
    --bg: #0f0f0f;
    --surface: #161616;
    --surface2: #1e1e1e;
    --surface3: #252525;
    --border: #2a2a2a;
    --border2: #333;
    --font-serif: "Playfair Display", serif;
  --font-sans: "DM Sans", sans-serif;
  --gold: #c9a84c;
    --gold-light: #e8c96a;
    --gold-dim: rgba(201,168,76,0.15);
    --gold-glow: rgba(201,168,76,0.08);
    --text: #f0ece4;
    --text2: #a09a90;
    --text3: #666;
    --green: #4caf82;
    --green-dim: rgba(76,175,130,0.15);
    --red: #e05c5c;
    --red-dim: rgba(224,92,92,0.15);
    --blue: #5b8dee;
    --blue-dim: rgba(91,141,238,0.15);
    --amber: #e0a84a;
    --amber-dim: rgba(224,168,74,0.15);
    --purple: #9b6fd4;
    --purple-dim: rgba(155,111,212,0.15);
    --radius: 12px;
    --radius-sm: 8px;
    --transition: 0.2s ease;
    --shadow: 0 4px 24px rgba(0,0,0,0.4);
    --shadow-lg: 0 8px 48px rgba(0,0,0,0.6);
  }

  * { margin:0; padding:0; box-sizing:border-box; }

  body {
    font-family: 'DM Sans', sans-serif;
    background: var(--bg);
    color: var(--text);
    min-height: 100vh;
    overflow-x: hidden;
  }

  /* LAYOUT */
  .app { display:flex; min-height:100vh; overflow-x: hidden; }

  /* SIDEBAR */
  .sidebar {
    width: 240px;
    background: var(--surface);
    border-right: 1px solid var(--border);
    display: flex;
    flex-direction: column;
    position: fixed;
    top:0; left:0; bottom:0;
    z-index: 100;
    transition: transform 0.3s ease;
  }

  .logo {
    padding: 28px 24px 20px;
    border-bottom: 1px solid var(--border);
  }

  .logo-mark {
    font-family:var(--font-serif);
    font-size: 22px;
    font-weight: 700;
    color: var(--gold);
    letter-spacing: -0.5px;
    display: flex;
    align-items: center;
    gap: 8px;
  }

  .logo-mark span { color: var(--text); }
  .logo-sub { font-size: 11px; color: var(--text3); letter-spacing: 2px; text-transform: uppercase; margin-top: 2px; }

  nav { padding: 16px 12px; flex:1; overflow-y:auto; }

  .nav-section-label {
    font-size: 10px;
    color: var(--text3);
    letter-spacing: 2px;
    text-transform: uppercase;
    padding: 8px 12px 4px;
    margin-top: 8px;
  }

  .nav-item {
    display: flex;
    align-items: center;
    gap: 10px;
    padding: 9px 12px;
    border-radius: var(--radius-sm);
    cursor: pointer;
    color: var(--text2);
    font-size: 14px;
    font-weight: 400;
    transition: var(--transition);
    position: relative;
    text-decoration: none;
    margin-bottom: 2px;
  }

  .nav-item:hover { color: var(--text); background: var(--surface2); }
  .nav-item.active { color: var(--gold); background: var(--gold-dim); font-weight: 500; }
  .nav-item.active::before {
    content: '';
    position: absolute;
    left: 0; top: 20%; bottom: 20%;
    width: 3px;
    background: var(--gold);
    border-radius: 0 3px 3px 0;
  }

  .nav-icon { font-size: 16px; width: 20px; text-align: center; }

  .nav-badge {
    margin-left: auto;
    background: var(--red);
    color: #fff;
    font-size: 10px;
    font-weight: 600;
    padding: 1px 6px;
    border-radius: 10px;
    min-width: 18px;
    text-align: center;
  }

  .sidebar-footer {
    padding: 16px;
    border-top: 1px solid var(--border);
    font-size: 12px;
    color: var(--text3);
    text-align: center;
  }

  /* MAIN */
  .main {
    margin-left: 240px;
    flex: 1;
    display: flex;
    flex-direction: column;
    min-height: 100vh;
    overflow-x: hidden;
  }

  /* TOPBAR */
  .topbar {
    background: var(--surface);
    border-bottom: 1px solid var(--border);
    padding: 0 32px;
    height: 64px;
    display: flex;
    align-items: center;
    gap: 16px;
    position: sticky;
    top: 0;
    z-index: 50;
  }

  .hamburger {
    display: none;
    background: none;
    border: none;
    color: var(--text);
    font-size: 20px;
    cursor: pointer;
    padding: 4px;
  }

  .topbar-title {
    font-family:var(--font-serif);
    font-size: 20px;
    font-weight: 600;
    color: var(--text);
    flex: 1;
  }

  .topbar-actions { display:flex; align-items:center; gap:12px; }

  .btn-primary {
    background: var(--gold);
    color: #0f0f0f;
    border: none;
    padding: 8px 18px;
    border-radius: var(--radius-sm);
    font-size: 13px;
    font-weight: 600;
    cursor: pointer;
    transition: var(--transition);
    font-family: 'DM Sans', sans-serif;
    display: flex;
    align-items: center;
    gap: 6px;
  }

  .btn-primary:hover { background: var(--gold-light); }

  .btn-secondary {
    background: var(--surface2);
    color: var(--text);
    border: 1px solid var(--border2);
    padding: 8px 16px;
    border-radius: var(--radius-sm);
    font-size: 13px;
    font-weight: 500;
    cursor: pointer;
    transition: var(--transition);
    font-family: 'DM Sans', sans-serif;
    display: flex;
    align-items: center;
    gap: 6px;
  }

  .btn-secondary:hover { background: var(--surface3); border-color: var(--border2); }

  .btn-danger {
    background: var(--red-dim);
    color: var(--red);
    border: 1px solid rgba(224,92,92,0.2);
    padding: 6px 12px;
    border-radius: var(--radius-sm);
    font-size: 12px;
    font-weight: 500;
    cursor: pointer;
    transition: var(--transition);
    font-family: 'DM Sans', sans-serif;
  }

  .btn-danger:hover { background: rgba(224,92,92,0.25); }

  .btn-icon {
    background: var(--surface2);
    color: var(--text2);
    border: 1px solid var(--border);
    padding: 7px 10px;
    border-radius: var(--radius-sm);
    font-size: 14px;
    cursor: pointer;
    transition: var(--transition);
    display: flex;
    align-items: center;
    justify-content: center;
  }

  .btn-icon:hover { color: var(--text); background: var(--surface3); }

  /* CONTENT */
  .content {
    padding: 32px;
    flex: 1;
  }

  /* PAGES */
  .page { display: none; }
  .page.active { display: block; }

  /* DASHBOARD */
  .stats-grid {
    display: grid;
    grid-template-columns: repeat(auto-fill, minmax(200px, 1fr));
    gap: 16px;
    margin-bottom: 32px;
  }

  .stat-card {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    padding: 20px;
    position: relative;
    overflow: hidden;
    transition: var(--transition);
  }

  .stat-card:hover { border-color: var(--border2); transform: translateY(-1px); }

  .stat-card::after {
    content: '';
    position: absolute;
    top: 0; right: 0;
    width: 60px; height: 60px;
    border-radius: 50%;
    transform: translate(20px,-20px);
    opacity: 0.15;
  }

  .stat-card.gold::after { background: var(--gold); }
  .stat-card.green::after { background: var(--green); }
  .stat-card.blue::after { background: var(--blue); }
  .stat-card.red::after { background: var(--red); }
  .stat-card.purple::after { background: var(--purple); }

  .stat-icon { font-size: 22px; margin-bottom: 12px; }
  .stat-value {
    font-family:var(--font-serif);
    font-size: 32px;
    font-weight: 700;
    line-height: 1;
    margin-bottom: 4px;
  }

  .stat-card.gold .stat-value { color: var(--gold); }
  .stat-card.green .stat-value { color: var(--green); }
  .stat-card.blue .stat-value { color: var(--blue); }
  .stat-card.red .stat-value { color: var(--red); }
  .stat-card.purple .stat-value { color: var(--purple); }

  .stat-label { font-size: 13px; color: var(--text2); font-weight: 400; }
  .stat-trend { font-size: 11px; color: var(--text3); margin-top: 6px; }

  /* SECTIONS */
  .section-header {
    display: flex;
    align-items: center;
    justify-content: space-between;
    margin-bottom: 20px;
  }

  .section-title {
    font-family:var(--font-serif);
    font-size: 18px;
    font-weight: 600;
    color: var(--text);
  }

  .section-sub {
    font-size: 13px;
    color: var(--text3);
    margin-top: 2px;
  }

  /* TABLE */
  .table-wrap {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    overflow: hidden;
  }

  .table-filters {
    padding: 16px 20px;
    border-bottom: 1px solid var(--border);
    display: flex;
    gap: 12px;
    align-items: center;
    flex-wrap: wrap;
  }

  .search-input {
    background: var(--surface2);
    border: 1px solid var(--border);
    color: var(--text);
    padding: 8px 14px;
    border-radius: var(--radius-sm);
    font-size: 13px;
    font-family: 'DM Sans', sans-serif;
    width: 220px;
    transition: var(--transition);
    outline: none;
  }

  .search-input:focus { border-color: var(--gold); background: var(--surface3); }
  .search-input::placeholder { color: var(--text3); }

  select.filter-select {
    background: var(--surface2);
    border: 1px solid var(--border);
    color: var(--text);
    padding: 8px 14px;
    border-radius: var(--radius-sm);
    font-size: 13px;
    font-family: 'DM Sans', sans-serif;
    cursor: pointer;
    outline: none;
    transition: var(--transition);
    appearance: none;
    padding-right: 28px;
    background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='12' height='8' viewBox='0 0 12 8'%3E%3Cpath fill='%23666' d='M6 8L0 0h12z'/%3E%3C/svg%3E");
    background-repeat: no-repeat;
    background-position: right 10px center;
  }

  select.filter-select:focus { border-color: var(--gold); }

  table { width: 100%; border-collapse: collapse; }

  thead th {
    background: var(--surface2);
    padding: 12px 16px;
    text-align: left;
    font-size: 11px;
    font-weight: 600;
    color: var(--text3);
    letter-spacing: 1px;
    text-transform: uppercase;
    border-bottom: 1px solid var(--border);
    white-space: nowrap;
  }

  tbody td {
    padding: 14px 16px;
    font-size: 13px;
    color: var(--text);
    border-bottom: 1px solid var(--border);
    vertical-align: middle;
  }

  tbody tr:last-child td { border-bottom: none; }
  tbody tr:hover { background: var(--surface2); }

  .empty-state {
    text-align: center;
    padding: 48px 20px;
    color: var(--text3);
  }

  .empty-icon { font-size: 36px; margin-bottom: 12px; }
  .empty-text { font-size: 14px; }

  /* BADGES */
  .badge {
    display: inline-flex;
    align-items: center;
    padding: 3px 10px;
    border-radius: 20px;
    font-size: 11px;
    font-weight: 600;
    letter-spacing: 0.3px;
    white-space: nowrap;
  }

  .badge-green { background: var(--green-dim); color: var(--green); }
  .badge-red { background: var(--red-dim); color: var(--red); }
  .badge-gold { background: var(--gold-dim); color: var(--gold); }
  .badge-blue { background: var(--blue-dim); color: var(--blue); }
  .badge-purple { background: var(--purple-dim); color: var(--purple); }
  .badge-amber { background: var(--amber-dim); color: var(--amber); }
  .badge-gray { background: var(--surface3); color: var(--text2); }

  /* SCORE BAR */
  .score-bar {
    display: flex;
    align-items: center;
    gap: 8px;
  }

  .score-track {
    flex: 1;
    height: 4px;
    background: var(--surface3);
    border-radius: 4px;
    overflow: hidden;
    max-width: 80px;
  }

  .score-fill {
    height: 100%;
    border-radius: 4px;
    background: var(--gold);
    transition: width 0.5s ease;
  }

  .score-num { font-size: 12px; font-weight: 600; color: var(--text2); min-width: 24px; }

  /* MODAL */
  .modal-overlay {
    display: none;
    position: fixed;
    inset: 0;
    background: rgba(0,0,0,0.8);
    z-index: 1000;
    align-items: center;
    justify-content: center;
    padding: 20px;
    backdrop-filter: blur(4px);
  }

  .modal-overlay.open { display: flex; }

  .modal {
    background: var(--surface);
    border: 1px solid var(--border2);
    border-radius: 16px;
    width: 100%;
    max-width: 560px;
    max-height: 90vh;
    overflow-y: auto;
    box-shadow: var(--shadow-lg);
    animation: modalIn 0.2s ease;
  }

  @keyframes modalIn {
    from { opacity: 0; transform: scale(0.96) translateY(8px); }
    to { opacity: 1; transform: scale(1) translateY(0); }
  }

  .modal-header {
    padding: 24px 24px 0;
    display: flex;
    align-items: flex-start;
    justify-content: space-between;
    gap: 16px;
  }

  .modal-title {
    font-family:var(--font-serif);
    font-size: 20px;
    font-weight: 600;
    color: var(--text);
  }

  .modal-close {
    background: var(--surface2);
    border: 1px solid var(--border);
    color: var(--text2);
    width: 32px;
    height: 32px;
    border-radius: 8px;
    display: flex;
    align-items: center;
    justify-content: center;
    cursor: pointer;
    font-size: 16px;
    flex-shrink: 0;
    transition: var(--transition);
  }

  .modal-close:hover { color: var(--text); background: var(--surface3); }

  .modal-body { padding: 20px 24px 24px; }

  /* FORMS */
  .form-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 14px; }
  .form-grid .full { grid-column: 1 / -1; }

  .form-group { display: flex; flex-direction: column; gap: 6px; }

  label {
    font-size: 12px;
    font-weight: 500;
    color: var(--text2);
    letter-spacing: 0.3px;
  }

  input, select, textarea {
    background: var(--surface2);
    border: 1px solid var(--border);
    color: var(--text);
    padding: 10px 14px;
    border-radius: var(--radius-sm);
    font-size: 13px;
    font-family: 'DM Sans', sans-serif;
    transition: var(--transition);
    outline: none;
    width: 100%;
  }

  input:focus, select:focus, textarea:focus {
    border-color: var(--gold);
    background: var(--surface3);
  }

  input::placeholder, textarea::placeholder { color: var(--text3); }

  textarea { resize: vertical; min-height: 80px; line-height: 1.5; }

  select {
    appearance: none;
    cursor: pointer;
    padding-right: 32px;
    background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='12' height='8' viewBox='0 0 12 8'%3E%3Cpath fill='%23666' d='M6 8L0 0h12z'/%3E%3C/svg%3E");
    background-repeat: no-repeat;
    background-position: right 12px center;
  }

  select option { background: var(--surface2); }

  .form-actions {
    display: flex;
    gap: 10px;
    justify-content: flex-end;
    margin-top: 20px;
    padding-top: 16px;
    border-top: 1px solid var(--border);
  }

  /* PIPELINE */
  .pipeline-board {
    display: flex;
    gap: 16px;
    overflow-x: auto;
    padding-bottom: 16px;
  }

  .pipeline-col {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    min-width: 220px;
    flex: 1;
    display: flex;
    flex-direction: column;
    max-height: calc(100vh - 200px);
  }

  .pipeline-col-header {
    padding: 14px 16px;
    border-bottom: 1px solid var(--border);
    display: flex;
    align-items: center;
    justify-content: space-between;
    position: sticky;
    top: 0;
    background: var(--surface);
    border-radius: var(--radius) var(--radius) 0 0;
    z-index: 1;
  }

  .pipeline-col-title {
    font-size: 12px;
    font-weight: 600;
    color: var(--text2);
    text-transform: uppercase;
    letter-spacing: 0.8px;
    display: flex;
    align-items: center;
    gap: 8px;
  }

  .pipeline-dot {
    width: 8px; height: 8px;
    border-radius: 50%;
  }

  .pipeline-count {
    font-size: 11px;
    color: var(--text3);
    background: var(--surface2);
    padding: 2px 8px;
    border-radius: 10px;
    font-weight: 500;
  }

  .pipeline-col-body {
    padding: 12px;
    display: flex;
    flex-direction: column;
    gap: 8px;
    flex: 1;
    overflow-y: auto;
  }

  .pipeline-card {
    background: var(--surface2);
    border: 1px solid var(--border);
    border-radius: var(--radius-sm);
    padding: 12px;
    cursor: pointer;
    transition: var(--transition);
  }

  .pipeline-card:hover { border-color: var(--gold); background: var(--surface3); }

  .pipeline-card-name {
    font-size: 13px;
    font-weight: 500;
    color: var(--text);
    margin-bottom: 4px;
  }

  .pipeline-card-meta { font-size: 11px; color: var(--text3); }

  /* FOLLOW-UP */
  .followup-grid {
    display: grid;
    grid-template-columns: repeat(auto-fill, minmax(280px, 1fr));
    gap: 14px;
    margin-bottom: 24px;
  }

  .followup-card {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    padding: 18px;
    transition: var(--transition);
    position: relative;
    overflow: hidden;
  }

  .followup-card:hover { border-color: var(--border2); }

  .followup-card.urgent { border-left: 3px solid var(--red); }
  .followup-card.today { border-left: 3px solid var(--gold); }
  .followup-card.soon { border-left: 3px solid var(--blue); }

  .followup-name {
    font-size: 14px;
    font-weight: 600;
    color: var(--text);
    margin-bottom: 4px;
  }

  .followup-meta { font-size: 12px; color: var(--text2); margin-bottom: 12px; }

  .followup-actions { display: flex; gap: 8px; flex-wrap: wrap; }

  .btn-sm {
    padding: 5px 12px;
    font-size: 12px;
    border-radius: 6px;
    font-weight: 500;
    cursor: pointer;
    border: none;
    font-family: 'DM Sans', sans-serif;
    transition: var(--transition);
  }

  .btn-sm-gold { background: var(--gold-dim); color: var(--gold); }
  .btn-sm-gold:hover { background: rgba(201,168,76,0.25); }
  .btn-sm-green { background: var(--green-dim); color: var(--green); }
  .btn-sm-green:hover { background: rgba(76,175,130,0.25); }

  /* DASHBOARD GRID */
  .dashboard-grid {
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 20px;
  }

  .dashboard-grid .full { grid-column: 1 / -1; }

  /* CARD */
  .card {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    overflow: hidden;
  }

  .card-header {
    padding: 18px 20px;
    border-bottom: 1px solid var(--border);
    display: flex;
    align-items: center;
    justify-content: space-between;
  }

  .card-title {
    font-size: 14px;
    font-weight: 600;
    color: var(--text);
    display: flex;
    align-items: center;
    gap: 8px;
  }

  .card-body { padding: 16px 20px; }

  /* PROGRESS */
  .progress-item {
    display: flex;
    align-items: center;
    gap: 12px;
    margin-bottom: 12px;
  }

  .progress-label { font-size: 12px; color: var(--text2); width: 110px; flex-shrink: 0; }
  .progress-track { flex: 1; height: 6px; background: var(--surface3); border-radius: 4px; overflow: hidden; }
  .progress-fill { height: 100%; border-radius: 4px; transition: width 0.6s ease; }
  .progress-val { font-size: 12px; color: var(--text3); width: 30px; text-align: right; }

  /* PERFORMANCE CHART */
  /* ===== PERF MODAL (kept for compat) ===== */
  .perf-modal-overlay {
    display: none; position: fixed; inset: 0;
    background: rgba(0,0,0,0.85); z-index: 2000;
    align-items: center; justify-content: center;
    padding: 20px; backdrop-filter: blur(6px);
  }
  .perf-modal-overlay.open { display: flex; }
  .perf-modal {
    background: var(--surface); border: 1px solid var(--border2);
    border-radius: 18px; width: 100%; max-width: 900px;
    max-height: 90vh; overflow-y: auto;
    box-shadow: var(--shadow-lg); animation: modalIn 0.22s ease;
  }
  .perf-header { padding: 24px 28px 18px; display: flex; align-items: flex-start; justify-content: space-between; gap: 16px; border-bottom: 1px solid var(--border); }
  .perf-title { font-family: var(--font-serif); font-size: 22px; font-weight: 700; color: var(--text); }
  .perf-close { background: var(--surface2); border: 1px solid var(--border); color: var(--text2); width: 34px; height: 34px; border-radius: 8px; display: flex; align-items: center; justify-content: center; cursor: pointer; font-size: 17px; flex-shrink: 0; transition: var(--transition); }
  .perf-close:hover { color: var(--text); background: var(--surface3); }
  .perf-body { padding: 24px 28px; }

  /* PERIOD TABS */
  .perf-period-tabs { display: flex; gap: 6px; background: var(--surface2); padding: 4px; border-radius: 10px; width: fit-content; }
  .perf-period-tab { padding: 6px 16px; border-radius: 7px; font-size: 12px; font-weight: 600; cursor: pointer; border: none; background: none; color: var(--text3); font-family: 'DM Sans', sans-serif; transition: var(--transition); }
  .perf-period-tab.active { background: var(--surface); color: var(--gold); box-shadow: 0 1px 4px rgba(0,0,0,0.3); }

  /* ── PODIUM ── */
  .perf-podium-wrap {
    display: flex;
    align-items: flex-end;
    justify-content: center;
    gap: 12px;
    margin-bottom: 32px;
    padding: 0 8px 0;
  }
  .perf-podium-slot {
    display: flex;
    flex-direction: column;
    align-items: center;
    flex: 1;
    max-width: 200px;
    cursor: pointer;
  }
  .perf-podium-slot:hover .perf-podium-bar { filter: brightness(1.15); }
  .perf-podium-badge {
    width: 48px; height: 48px;
    border-radius: 50%;
    display: flex; align-items: center; justify-content: center;
    font-size: 20px; font-weight: 800;
    font-family: var(--font-serif);
    margin-bottom: 8px;
    border: 2px solid transparent;
    position: relative;
    transition: transform 0.2s;
  }
  .perf-podium-slot:hover .perf-podium-badge { transform: translateY(-3px); }
  .perf-podium-name { font-size: 12px; font-weight: 600; color: var(--text); margin-bottom: 4px; text-align: center; max-width: 120px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .perf-podium-comm { font-size: 13px; font-weight: 700; font-family: var(--font-serif); margin-bottom: 6px; text-align: center; }
  .perf-podium-bar {
    width: 100%;
    border-radius: 8px 8px 0 0;
    transition: height 1s cubic-bezier(.4,0,.2,1);
    position: relative;
    overflow: hidden;
    min-height: 20px;
  }
  .perf-podium-bar::after {
    content: '';
    position: absolute;
    top: 0; left: -60%;
    width: 40%; height: 100%;
    background: linear-gradient(90deg, transparent, rgba(255,255,255,0.12), transparent);
    animation: podiumShine 3s ease-in-out infinite;
  }
  @keyframes podiumShine {
    0%   { left: -60%; opacity: 0; }
    20%  { opacity: 1; }
    80%  { opacity: 1; }
    100% { left: 120%; opacity: 0; }
  }
  .perf-podium-base {
    width: 100%;
    height: 28px;
    border-radius: 0 0 6px 6px;
    display: flex; align-items: center; justify-content: center;
    font-size: 11px; font-weight: 700; letter-spacing: 0.5px;
  }

  /* ── SVG COLUMN CHART ── */
  .perf-chart-section {
    background: var(--surface2);
    border: 1px solid var(--border);
    border-radius: 16px;
    padding: 24px;
    margin-bottom: 20px;
  }
  .perf-chart-title {
    font-size: 12px; font-weight: 700; color: var(--text3);
    letter-spacing: 1.5px; text-transform: uppercase;
    margin-bottom: 18px;
  }

  /* ── RADIAL RINGS ROW ── */
  .perf-rings-row {
    display: flex;
    gap: 16px;
    flex-wrap: wrap;
    margin-bottom: 20px;
  }
  .perf-ring-card {
    background: var(--surface2);
    border: 1px solid var(--border);
    border-radius: 16px;
    padding: 20px;
    flex: 1;
    min-width: 160px;
    display: flex;
    flex-direction: column;
    align-items: center;
    gap: 10px;
    cursor: pointer;
    transition: border-color 0.2s, transform 0.2s;
  }
  .perf-ring-card:hover { border-color: var(--border2); transform: translateY(-2px); }

  /* ── HORIZONTAL BARS ── */
  .perf-hbar-section {
    background: var(--surface2); border: 1px solid var(--border);
    border-radius: 16px; padding: 22px 24px; margin-bottom: 20px;
  }
  .perf-hbar-title { font-size: 12px; font-weight: 700; color: var(--text3); letter-spacing: 1.5px; text-transform: uppercase; margin-bottom: 20px; }
  .perf-hbar-row { display: grid; grid-template-columns: 120px 1fr 90px; align-items: center; gap: 14px; margin-bottom: 16px; }
  .perf-hbar-row:last-child { margin-bottom: 0; }
  .perf-hbar-label { font-size: 12px; color: var(--text2); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; font-weight: 500; }
  .perf-hbar-track { height: 8px; background: var(--surface3); border-radius: 8px; overflow: hidden; position: relative; }
  .perf-hbar-fill { height: 100%; border-radius: 8px; width: 0; transition: width 1s cubic-bezier(.4,0,.2,1); }
  .perf-hbar-val { font-size: 12px; font-weight: 700; color: var(--text2); text-align: right; }

  @keyframes shimmer {
    0%   { left: -100%; }
    100% { left: 200%; }
  }

  /* ── DETAIL TABLE ── */
  .perf-agent-section {
    background: var(--surface2); border: 1px solid var(--border);
    border-radius: 16px; padding: 20px 24px; margin-bottom: 16px;
  }
  .perf-agent-section-header {
    display: flex; align-items: center; justify-content: space-between;
    margin-bottom: 14px; flex-wrap: wrap; gap: 8px;
  }
  .perf-agent-section-name { font-size: 15px; font-weight: 700; color: var(--text); display: flex; align-items: center; gap: 8px; }
  .perf-agent-section-summary { font-size: 12px; color: var(--text3); display: flex; gap: 12px; flex-wrap: wrap; }
  .perf-agent-section-summary span { background: var(--surface3); padding: 3px 10px; border-radius: 8px; font-weight: 600; }
  .perf-detail-table { width: 100%; border-collapse: collapse; font-size: 13px; }
  .perf-detail-table th { background: var(--surface3); padding: 10px 14px; text-align: left; font-size: 11px; color: var(--text3); font-weight: 600; letter-spacing: 1px; text-transform: uppercase; border-bottom: 1px solid var(--border); }
  .perf-detail-table td { padding: 12px 14px; border-bottom: 1px solid var(--border); color: var(--text); vertical-align: middle; }
  .perf-detail-table tr:last-child td { border-bottom: none; }
  .perf-detail-table tbody tr:hover { background: rgba(255,255,255,0.025); }

  /* legacy compat */
  .perf-cards-grid { display: none; }
  .perf-bar-section { display: none; }
  .perf-leaderboard { display: none; }


  /* WhatsApp button */
  .btn-wa {
    display: inline-flex; align-items: center; justify-content: center;
    width: 26px; height: 26px;
    background: #25D366; color: #fff;
    border-radius: 6px; text-decoration: none;
    flex-shrink: 0; transition: opacity 0.15s;
    vertical-align: middle;
  }
  .btn-wa:hover { opacity: 0.82; }
  .phone-with-wa { display: inline-flex; align-items: center; gap: 6px; }

  /* Kanban drag */
  .pipeline-card.dragging { opacity: 0.4; transform: scale(0.97); }
  .pipeline-col-body.drag-over { background: var(--gold-glow); border-radius: 0 0 var(--radius) var(--radius); }
  .pipeline-card { cursor: grab; user-select: none; }
  .pipeline-card:active { cursor: grabbing; }
  .pipeline-card-phone { font-size: 11px; color: var(--text3); margin-top: 4px; display: flex; align-items: center; gap: 5px; }
  .pipeline-stage-actions { display: flex; gap: 4px; }
  .pipeline-move-btn { background: var(--surface3); border: none; color: var(--text3); font-size: 11px; padding: 2px 7px; border-radius: 5px; cursor: pointer; transition: 0.15s; }
  .pipeline-move-btn:hover { background: var(--gold-dim); color: var(--gold); }

  /* Task notebook (followup replacement) */
  .task-board { display: grid; grid-template-columns: 1fr 1fr; gap: 20px; }
  @media(max-width:768px){ .task-board { grid-template-columns: 1fr; } }
  .task-col { background: var(--surface); border: 1px solid var(--border); border-radius: 14px; display: flex; flex-direction: column; }
  .task-col-header { padding: 16px 18px; border-bottom: 1px solid var(--border); display: flex; align-items: center; justify-content: space-between; }
  .task-col-title { font-size: 13px; font-weight: 700; color: var(--text); display: flex; align-items: center; gap: 8px; }
  .task-col-count { font-size: 11px; color: var(--text3); background: var(--surface2); padding: 2px 8px; border-radius: 8px; font-weight: 600; }
  .task-list { padding: 12px; display: flex; flex-direction: column; gap: 8px; flex: 1; min-height: 80px; }
  .task-item {
    background: var(--surface2); border: 1px solid var(--border);
    border-radius: 10px; padding: 12px 14px;
    display: flex; align-items: flex-start; gap: 10px;
    transition: border-color 0.15s;
  }
  .task-item.done { opacity: 0.5; }
  .task-item.done .task-text { text-decoration: line-through; color: var(--text3); }
  .task-check {
    width: 18px; height: 18px; border-radius: 5px;
    border: 2px solid var(--border2); background: var(--surface3);
    flex-shrink: 0; cursor: pointer; display: flex; align-items: center; justify-content: center;
    transition: 0.15s; margin-top: 1px;
  }
  .task-check.checked { background: var(--green); border-color: var(--green); }
  .task-check.checked::after { content: '✓'; color: #fff; font-size: 11px; font-weight: 700; }
  .task-text { font-size: 13px; color: var(--text); line-height: 1.4; flex: 1; word-break: break-word; }
  .task-meta { font-size: 10px; color: var(--text3); margin-top: 3px; }
  .task-del { background: none; border: none; color: var(--text3); cursor: pointer; font-size: 14px; padding: 0; flex-shrink: 0; transition: color 0.15s; }
  .task-del:hover { color: var(--red); }
  .task-add-row { padding: 10px 12px; border-top: 1px solid var(--border); display: flex; gap: 8px; }
  .task-input { flex: 1; background: var(--surface2); border: 1px solid var(--border); color: var(--text); padding: 8px 12px; border-radius: 8px; font-size: 13px; font-family: 'DM Sans',sans-serif; outline: none; }
  .task-input:focus { border-color: var(--gold); }
  .task-input::placeholder { color: var(--text3); }
  .task-add-btn { background: var(--gold); color: #0f0f0f; border: none; padding: 8px 14px; border-radius: 8px; font-size: 13px; font-weight: 700; cursor: pointer; transition: 0.15s; }
  .task-add-btn:hover { background: var(--gold-light); }
  .task-priority { width: 4px; border-radius: 4px; flex-shrink: 0; align-self: stretch; min-height: 18px; }

  /* Client alert strip in followup */
  .fu-client-alert { background: var(--surface2); border: 1px solid var(--border); border-radius: 10px; padding: 10px 14px; display: flex; align-items: center; gap: 10px; }
  .fu-client-alert.urgent { border-left: 3px solid var(--red); }
  .fu-client-alert.today  { border-left: 3px solid var(--gold); }
  .fu-client-alert.soon   { border-left: 3px solid var(--blue); }

  /* USER EXPIRY BADGE */
  .expiry-badge.none { background: var(--surface3); color: var(--text3); }

  /* TOAST */
  .toast-container {
    position: fixed;
    bottom: 24px;
    right: 24px;
    z-index: 9999;
    display: flex;
    flex-direction: column;
    gap: 8px;
  }

  .toast {
    background: var(--surface2);
    border: 1px solid var(--border2);
    border-radius: var(--radius-sm);
    padding: 12px 18px;
    font-size: 13px;
    color: var(--text);
    box-shadow: var(--shadow);
    animation: toastIn 0.2s ease;
    display: flex;
    align-items: center;
    gap: 10px;
    max-width: 320px;
  }

  @keyframes toastIn {
    from { opacity: 0; transform: translateX(20px); }
    to { opacity: 1; transform: translateX(0); }
  }

  .toast.success { border-left: 3px solid var(--green); }
  .toast.error { border-left: 3px solid var(--red); }
  .toast.info { border-left: 3px solid var(--gold); }

  /* OVERLAY SIDEBAR */
  .sidebar-overlay {
    display: none;
    position: fixed;
    inset: 0;
    background: rgba(0,0,0,0.6);
    z-index: 99;
  }

  /* RESPONSIVE */
  @media (max-width: 768px) {
    .sidebar {
      transform: translateX(-100%);
    }

    .sidebar.open {
      transform: translateX(0);
    }

    .sidebar-overlay.open { display: block; }

    .main { margin-left: 0; }

    .hamburger { display: flex; }

    .content { padding: 16px; }

    .topbar { padding: 0 16px; }

    .stats-grid { grid-template-columns: 1fr 1fr; gap: 12px; }

    .form-grid { grid-template-columns: 1fr; }
    .form-grid .full { grid-column: 1; }

    .dashboard-grid { grid-template-columns: 1fr; }
    .dashboard-grid .full { grid-column: 1; }

    .topbar-title { font-size: 16px; }
  }

  @media (max-width: 480px) {
    .stats-grid { grid-template-columns: 1fr; }
    .stat-value { font-size: 26px; }
  }

  /* CHART BARS */
  .mini-chart {
    display: flex;
    align-items: flex-end;
    gap: 6px;
    height: 80px;
    padding: 8px 0;
  }

  .chart-bar-wrap {
    flex: 1;
    display: flex;
    flex-direction: column;
    align-items: center;
    gap: 4px;
    height: 100%;
    justify-content: flex-end;
  }

  .chart-bar {
    width: 100%;
    border-radius: 4px 4px 0 0;
    background: var(--gold-dim);
    border-top: 2px solid var(--gold);
    transition: height 0.5s ease;
    min-height: 4px;
  }

  .chart-bar-label { font-size: 9px; color: var(--text3); text-align: center; }

  /* ACTION BUTTONS */
  .action-cell { display: flex; gap: 6px; }

  .divider { height: 1px; background: var(--border); margin: 20px 0; }

  /* Tab pills */
  .tabs { display: flex; gap: 4px; background: var(--surface2); border-radius: 8px; padding: 4px; margin-bottom: 20px; }
  .tab {
    flex: 1;
    padding: 7px 16px;
    border-radius: 6px;
    border: none;
    background: none;
    color: var(--text2);
    font-size: 13px;
    font-weight: 500;
    cursor: pointer;
    transition: var(--transition);
    font-family: 'DM Sans', sans-serif;
    text-align: center;
  }
  .tab.active { background: var(--surface); color: var(--text); box-shadow: 0 1px 4px rgba(0,0,0,0.3); }

  /* Owner phone list in property modal */
  .phone-row {
    display: flex; gap: 8px; align-items: center; margin-bottom: 6px;
  }
  .phone-row input { flex: 1; }
  .phone-row .btn-rm {
    background: var(--red-dim); color: var(--red);
    border: 1px solid rgba(224,92,92,0.2); border-radius: 6px;
    padding: 6px 10px; cursor: pointer; font-size: 13px;
    flex-shrink: 0; transition: var(--transition);
  }
  .phone-row .btn-rm:hover { background: rgba(224,92,92,0.28); }
  .btn-add-phone {
    background: var(--surface3); color: var(--text2);
    border: 1px dashed var(--border2); border-radius: 6px;
    padding: 5px 12px; cursor: pointer; font-size: 12px;
    font-family: 'DM Sans',sans-serif; transition: var(--transition);
    display: inline-flex; align-items: center; gap: 5px; margin-top: 2px;
  }
  .btn-add-phone:hover { color: var(--text); border-color: var(--text3); }

  /* Phone chips in table/drawer */
  .phone-chip {
    display: inline-flex; align-items: center; gap: 4px;
    font-size: 11px; color: var(--text2);
  }
  .phone-chip + .phone-chip::before { content: ' · '; color: var(--text3); }



  /* ===== MÜLKSAHİPLERİ ===== */
  .owners-grid {
    display: grid;
    grid-template-columns: repeat(auto-fill, minmax(300px, 1fr));
    gap: 16px;
  }
  .owner-card {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    overflow: hidden;
    transition: var(--transition);
    display: flex;
    flex-direction: column;
  }
  .owner-card:hover { border-color: var(--border2); transform: translateY(-1px); box-shadow: var(--shadow); }
  .owner-card-header {
    padding: 16px 18px 12px;
    border-bottom: 1px solid var(--border);
    display: flex; align-items: flex-start; gap: 12px;
  }
  .owner-avatar {
    width: 44px; height: 44px; border-radius: 12px;
    background: var(--gold-dim); display: flex; align-items: center;
    justify-content: center; font-size: 22px; flex-shrink: 0;
  }
  .owner-card-name {
    font-size: 15px; font-weight: 700; color: var(--text); margin-bottom: 3px;
    line-height: 1.2;
  }
  .owner-card-sub { font-size: 11px; color: var(--text3); }
  .owner-card-body { padding: 12px 18px; flex: 1; }
  .owner-info-row {
    display: flex; align-items: flex-start; gap: 10px;
    margin-bottom: 8px; font-size: 12px;
  }
  .owner-info-label {
    color: var(--text3); width: 80px; flex-shrink: 0; font-weight: 500;
  }
  .owner-info-value { color: var(--text); flex: 1; word-break: break-word; line-height: 1.5; }
  .owner-card-footer {
    padding: 10px 18px;
    border-top: 1px solid var(--border);
    display: flex; gap: 8px;
  }
  #ownersList table { background: var(--surface); }
  #ownersList tbody tr { background: var(--surface); }
  #ownersList tbody tr:hover { background: var(--surface2); }
  /* phone list in owner card */
  .owner-phones { display: flex; flex-direction: column; gap: 3px; }
  .owner-phone-row {
    display: flex; align-items: center; gap: 6px;
  }
  .owner-phone-label {
    font-size: 10px; color: var(--text3); background: var(--surface3);
    padding: 1px 6px; border-radius: 8px; flex-shrink: 0;
  }
  .owner-phone-num { font-size: 12px; color: var(--text); font-weight: 500; }
  /* owner files strip */
  .owner-files-strip {
    display: flex; gap: 6px; flex-wrap: wrap; padding: 8px 18px 0;
  }

  /* ===== KİRA KONTRATLARI ===== */
  .contract-grid {
    display: grid;
    grid-template-columns: repeat(auto-fill, minmax(340px, 1fr));
    gap: 16px;
  }
  .contract-card {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    overflow: hidden;
    transition: var(--transition);
    display: flex;
    flex-direction: column;
  }
  .contract-card:hover { border-color: var(--border2); transform: translateY(-1px); box-shadow: var(--shadow); }
  .contract-card.expiring-soon { border-left: 3px solid var(--amber); }
  .contract-card.expired       { border-left: 3px solid var(--red); }
  .contract-card.active-ok     { border-left: 3px solid var(--green); }

  .contract-card-header {
    padding: 16px 18px 12px;
    border-bottom: 1px solid var(--border);
    display: flex; align-items: flex-start; gap: 10px;
  }
  .contract-card-icon {
    width: 40px; height: 40px; border-radius: 10px;
    background: var(--gold-dim); display: flex; align-items: center;
    justify-content: center; font-size: 20px; flex-shrink: 0;
  }
  .contract-card-title {
    font-size: 14px; font-weight: 700;
    color: var(--text); line-height: 1.3; margin-bottom: 3px;
  }
  .contract-card-sub { font-size: 11px; color: var(--text3); }

  .contract-card-body { padding: 14px 18px; flex: 1; }
  .contract-info-row {
    display: flex; align-items: flex-start; gap: 10px;
    margin-bottom: 8px; font-size: 12px;
  }
  .contract-info-label {
    color: var(--text3); width: 90px; flex-shrink: 0; font-weight: 500;
  }
  .contract-info-value { color: var(--text); flex: 1; word-break: break-word; }

  .contract-card-footer {
    padding: 10px 18px;
    border-top: 1px solid var(--border);
    display: flex; align-items: center; gap: 8px;
  }

  /* File strip inside contract card */
  .contract-files-strip {
    display: flex; gap: 6px; flex-wrap: wrap;
    padding: 10px 18px 0;
  }
  .contract-file-thumb {
    width: 48px; height: 48px; border-radius: 6px;
    object-fit: cover; border: 1px solid var(--border);
    cursor: pointer; transition: var(--transition);
  }
  .contract-file-thumb:hover { border-color: var(--gold); transform: scale(1.05); }
  .contract-file-doc {
    width: 48px; height: 48px; border-radius: 6px;
    background: var(--surface2); border: 1px solid var(--border);
    display: flex; flex-direction: column; align-items: center;
    justify-content: center; cursor: pointer; transition: var(--transition);
    font-size: 20px;
  }
  .contract-file-doc:hover { border-color: var(--gold); }
  .contract-file-doc small { font-size: 8px; color: var(--text3); }

  /* Contract status badge helper */
  .contract-days-label {
    font-size: 11px; font-weight: 700; padding: 3px 9px;
    border-radius: 20px;
  }
  .contract-days-label.red    { background: var(--red-dim);   color: var(--red); }
  .contract-days-label.amber  { background: var(--amber-dim); color: var(--amber); }
  .contract-days-label.green  { background: var(--green-dim); color: var(--green); }
  .contract-days-label.gray   { background: var(--surface3);  color: var(--text3); }

  .contract-card.vacated  { border-left: 3px solid var(--text3); opacity: 0.75; }
  .contract-card.renewed  { border-left: 3px solid var(--blue); }
  .contract-status-badge {
    display: inline-flex; align-items: center; gap: 4px;
    font-size: 10px; font-weight: 700; padding: 2px 9px;
    border-radius: 10px; margin-left: 6px; vertical-align: middle;
  }
  .csb-active   { background: var(--green-dim); color: var(--green); }
  .csb-expiring { background: var(--amber-dim); color: var(--amber); }
  .csb-expired  { background: var(--red-dim);   color: var(--red); }
  .csb-renewed  { background: var(--blue-dim);  color: var(--blue); }
  .csb-vacated  { background: var(--surface3);  color: var(--text3); }


  /* ===== LINKS & FILES ===== */
  .section-divider {
    font-size: 11px; font-weight: 600; color: var(--text3);
    text-transform: uppercase; letter-spacing: 1.5px;
    padding: 14px 0 8px; margin-top: 4px;
    border-top: 1px solid var(--border);
    display: flex; align-items: center; gap: 8px;
  }

  .link-row {
    display: flex; gap: 8px; align-items: center; margin-bottom: 6px;
  }
  .link-row input { flex: 1; }
  .link-row .btn-rm {
    background: var(--red-dim); color: var(--red);
    border: 1px solid rgba(224,92,92,0.2); border-radius: 6px;
    padding: 6px 10px; cursor: pointer; font-size: 13px;
    flex-shrink: 0; transition: var(--transition);
  }
  .link-row .btn-rm:hover { background: rgba(224,92,92,0.28); }
  .btn-add-link {
    background: var(--surface3); color: var(--text2);
    border: 1px dashed var(--border2); border-radius: 6px;
    padding: 6px 14px; cursor: pointer; font-size: 12px;
    font-family: 'DM Sans',sans-serif; transition: var(--transition);
    display: flex; align-items: center; gap: 6px; margin-top: 4px;
  }
  .btn-add-link:hover { color: var(--text); border-color: var(--text3); }

  /* File upload zone */
  .file-drop-zone {
    border: 2px dashed var(--border2); border-radius: 8px;
    padding: 20px; text-align: center; cursor: pointer;
    transition: var(--transition); background: var(--surface2);
    position: relative; margin-bottom: 10px;
  }
  .file-drop-zone:hover, .file-drop-zone.drag-over {
    border-color: var(--gold); background: var(--gold-glow);
  }
  .file-drop-zone input[type=file] {
    position: absolute; inset: 0; opacity: 0;
    cursor: pointer; width: 100%; height: 100%;
  }
  .file-drop-zone-text { font-size: 12px; color: var(--text3); }

  /* Uploaded file chips */
  .file-chips { display: flex; flex-wrap: wrap; gap: 8px; }
  .file-chip {
    display: flex; align-items: center; gap: 8px;
    background: var(--surface3); border: 1px solid var(--border);
    border-radius: 8px; padding: 6px 10px; max-width: 200px;
    transition: var(--transition);
  }
  .file-chip:hover { border-color: var(--border2); }
  .file-chip-thumb {
    width: 36px; height: 36px; border-radius: 5px;
    object-fit: cover; flex-shrink: 0;
  }
  .file-chip-doc {
    width: 36px; height: 36px; border-radius: 5px;
    background: var(--blue-dim); display: flex; align-items: center;
    justify-content: center; font-size: 18px; flex-shrink: 0;
  }
  .file-chip-info { flex: 1; min-width: 0; }
  .file-chip-name {
    font-size: 11px; color: var(--text); font-weight: 500;
    white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
  }
  .file-chip-size { font-size: 10px; color: var(--text3); }
  .file-chip-rm {
    background: none; border: none; color: var(--text3);
    cursor: pointer; padding: 2px 4px; font-size: 13px;
    flex-shrink: 0; transition: var(--transition);
  }
  .file-chip-rm:hover { color: var(--red); }

  /* Detail drawer */
  .detail-overlay {
    display: none; position: fixed; inset: 0;
    background: rgba(0,0,0,0.75); z-index: 1000;
    align-items: flex-start; justify-content: flex-end;
    backdrop-filter: blur(3px);
  }
  .detail-overlay.open { display: flex; }
  .detail-drawer {
    background: var(--surface); width: 480px; max-width: 95vw;
    height: 100vh; overflow-y: auto;
    border-left: 1px solid var(--border2);
    box-shadow: -8px 0 48px rgba(0,0,0,0.5);
    animation: drawerIn 0.25s ease;
  }
  @keyframes drawerIn {
    from { transform: translateX(40px); opacity: 0; }
    to   { transform: translateX(0);    opacity: 1; }
  }
  .drawer-header {
    padding: 24px 24px 16px;
    border-bottom: 1px solid var(--border);
    display: flex; align-items: flex-start; gap: 12px;
    position: sticky; top: 0; background: var(--surface); z-index: 2;
  }
  .drawer-title {
    font-family:var(--font-serif);
    font-size: 18px; font-weight: 700; color: var(--text); flex: 1;
    line-height: 1.3;
  }
  .drawer-close {
    background: var(--surface2); border: 1px solid var(--border);
    color: var(--text2); width: 32px; height: 32px; border-radius: 8px;
    display: flex; align-items: center; justify-content: center;
    cursor: pointer; font-size: 16px; flex-shrink: 0; transition: var(--transition);
  }
  .drawer-close:hover { color: var(--text); background: var(--surface3); }
  .drawer-body { padding: 20px 24px 40px; }
  .drawer-section { margin-bottom: 28px; }
  .drawer-section-title {
    font-size: 11px; font-weight: 600; color: var(--text3);
    text-transform: uppercase; letter-spacing: 1.5px;
    margin-bottom: 12px; display: flex; align-items: center; gap: 6px;
  }
  .drawer-meta-grid {
    display: grid; grid-template-columns: 1fr 1fr; gap: 12px;
  }
  .drawer-meta-item { }
  .drawer-meta-label { font-size: 11px; color: var(--text3); margin-bottom: 2px; }
  .drawer-meta-value { font-size: 13px; color: var(--text); font-weight: 500; }

  /* Link list in drawer */
  .link-list { display: flex; flex-direction: column; gap: 8px; }
  .link-item {
    display: flex; align-items: center; gap: 10px;
    background: var(--surface2); border: 1px solid var(--border);
    border-radius: 8px; padding: 10px 14px;
    text-decoration: none; color: var(--text);
    transition: var(--transition);
  }
  .link-item:hover { border-color: var(--gold); color: var(--gold); }
  .link-item-icon { font-size: 16px; flex-shrink: 0; }
  .link-item-info { flex: 1; min-width: 0; }
  .link-item-title { font-size: 13px; font-weight: 500; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
  .link-item-url { font-size: 10px; color: var(--text3); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }

  /* File gallery in drawer */
  .file-gallery { display: grid; grid-template-columns: repeat(3,1fr); gap: 8px; }
  .file-gallery-item {
    border-radius: 8px; overflow: hidden;
    border: 1px solid var(--border); cursor: pointer;
    transition: var(--transition); position: relative;
    aspect-ratio: 1;
  }
  .file-gallery-item:hover { border-color: var(--gold); transform: scale(1.02); }
  .file-gallery-item img { width: 100%; height: 100%; object-fit: cover; display: block; }
  .file-gallery-item .file-doc-thumb {
    width: 100%; height: 100%; background: var(--surface2);
    display: flex; flex-direction: column; align-items: center;
    justify-content: center; gap: 6px;
  }
  .file-gallery-item .file-doc-thumb span { font-size: 28px; }
  .file-gallery-item .file-doc-thumb small {
    font-size: 10px; color: var(--text3); text-align: center;
    padding: 0 4px; overflow: hidden; text-overflow: ellipsis; width: 100%;
    white-space: nowrap;
  }
  .file-gallery-item .file-overlay {
    position: absolute; inset: 0; background: rgba(0,0,0,0.5);
    display: flex; align-items: center; justify-content: center;
    opacity: 0; transition: var(--transition);
  }
  .file-gallery-item:hover .file-overlay { opacity: 1; }
  .file-gallery-item .file-overlay span { font-size: 24px; }

  /* Lightbox — eski stiller kaldırıldı, yeni overlay inline style kullanıyor */
  .lightbox-dl-btn {
    background: var(--gold); color: #0f0f0f;
    border-radius: 6px; padding: 5px 14px;
    font-size: 12px; font-weight: 700;
    text-decoration: none; white-space: nowrap;
    transition: background 0.15s ease;
  }
  .lightbox-dl-btn:hover { background: var(--gold-light); }

  /* table link badge */
  .link-badge {
    display: inline-flex; align-items: center; gap: 4px;
    background: var(--blue-dim); color: var(--blue);
    border-radius: 4px; padding: 2px 7px; font-size: 10px; font-weight: 600;
    margin-right: 4px; white-space: nowrap;
  }
  .file-badge {
    display: inline-flex; align-items: center; gap: 4px;
    background: var(--purple-dim); color: var(--purple);
    border-radius: 4px; padding: 2px 7px; font-size: 10px; font-weight: 600;
    white-space: nowrap;
  }


  /* ===== EXCEL IMPORT ===== */
  .drop-zone {
    border: 2px dashed var(--border2);
    border-radius: var(--radius);
    padding: 40px 24px;
    text-align: center;
    cursor: pointer;
    transition: var(--transition);
    background: var(--surface2);
    position: relative;
  }
  .drop-zone:hover, .drop-zone.drag-over {
    border-color: var(--gold);
    background: var(--gold-glow);
  }
  .drop-zone input[type=file] {
    position: absolute; inset: 0; opacity: 0; cursor: pointer; width: 100%; height: 100%;
  }
  .drop-icon { font-size: 40px; margin-bottom: 12px; }
  .drop-title { font-size: 15px; font-weight: 600; color: var(--text); margin-bottom: 4px; }
  .drop-sub { font-size: 12px; color: var(--text3); }

  .import-steps { display: flex; gap: 8px; margin-bottom: 20px; }
  .import-step {
    flex: 1; padding: 8px 12px; border-radius: var(--radius-sm);
    font-size: 11px; font-weight: 600; text-align: center; color: var(--text3);
    background: var(--surface2); border: 1px solid var(--border);
    display: flex; align-items: center; justify-content: center; gap: 6px;
  }
  .import-step.active { color: var(--gold); border-color: var(--gold); background: var(--gold-dim); }
  .import-step.done { color: var(--green); border-color: var(--green); background: var(--green-dim); }

  .col-map-grid {
    display: grid; grid-template-columns: 1fr auto 1fr; gap: 8px;
    align-items: center; margin-bottom: 8px;
  }
  .col-map-grid .arrow { color: var(--text3); text-align: center; font-size: 14px; }
  .col-map-label { font-size: 12px; color: var(--text2); font-weight: 500; }
  .col-map-label.required::after { content: ' *'; color: var(--red); }

  .preview-wrap { overflow-x: auto; max-height: 240px; overflow-y: auto; border-radius: var(--radius-sm); border: 1px solid var(--border); }
  .preview-wrap table { width: 100%; border-collapse: collapse; font-size: 12px; }
  .preview-wrap thead th {
    background: var(--surface2); padding: 8px 10px; text-align: left;
    color: var(--text3); font-weight: 600; position: sticky; top: 0;
    border-bottom: 1px solid var(--border); white-space: nowrap;
  }
  .preview-wrap tbody td {
    padding: 7px 10px; border-bottom: 1px solid var(--border); color: var(--text);
    white-space: nowrap; max-width: 160px; overflow: hidden; text-overflow: ellipsis;
  }
  .preview-wrap tbody tr:last-child td { border-bottom: none; }
  .preview-wrap tbody tr.row-ok { background: rgba(76,175,130,0.05); }
  .preview-wrap tbody tr.row-skip { background: rgba(224,92,92,0.05); opacity: 0.6; }
  .preview-wrap tbody tr.row-dup { background: rgba(224,168,74,0.05); }

  .import-summary {
    display: flex; gap: 12px; margin-bottom: 16px; flex-wrap: wrap;
  }
  .import-summary-item {
    display: flex; align-items: center; gap: 6px;
    font-size: 12px; color: var(--text2);
    background: var(--surface2); padding: 6px 12px;
    border-radius: 20px; border: 1px solid var(--border);
  }
  .import-summary-item b { color: var(--text); }

  .template-hint {
    background: var(--blue-dim); border: 1px solid rgba(91,141,238,0.2);
    border-radius: var(--radius-sm); padding: 10px 14px;
    font-size: 12px; color: var(--blue); margin-bottom: 16px;
    display: flex; align-items: flex-start; gap: 8px; line-height: 1.5;
  }

  .modal.modal-wide { max-width: 780px; }

  /* ALERT CARDS */

  /* Alert section headers */
  .alert-section-header {
    font-family: var(--font-serif);
    font-size: 15px; font-weight: 600; color: var(--text);
    margin: 0 0 12px; padding-bottom: 8px;
    border-bottom: 1px solid var(--border);
    display: flex; align-items: center; justify-content: space-between;
  }
  .alert-section-count {
    font-size: 11px; font-weight: 600;
    background: var(--surface2); color: var(--text3);
    padding: 2px 10px; border-radius: 10px;
  }
  .alert-tier-header {
    font-size: 11px; font-weight: 700;
    text-transform: uppercase; letter-spacing: 1px;
    margin: 0 0 8px; display: flex; align-items: center; gap: 6px;
  }
  .alert-section { margin-bottom: 24px; }
  .alert-section-title {
    font-size: 12px; font-weight: 600; color: var(--text3);
    text-transform: uppercase; letter-spacing: 1.5px;
    margin-bottom: 10px; display: flex; align-items: center; gap: 8px;
  }
  .alert-grid {
    display: grid;
    grid-template-columns: repeat(auto-fill, minmax(260px, 1fr));
    gap: 10px;
  }
  .alert-card {
    background: var(--surface);
    border: 1px solid var(--border2);
    border-radius: var(--radius-sm);
    padding: 14px 16px;
    display: flex;
    align-items: center;
    gap: 14px;
    transition: var(--transition);
    box-shadow: 0 2px 8px rgba(0,0,0,0.18);
  }
  .alert-card:hover { border-color: var(--gold); transform: translateY(-1px); box-shadow: 0 4px 16px rgba(0,0,0,0.28); }
  .alert-card.alert-red  { border-left: 4px solid var(--red);   background: linear-gradient(135deg, var(--red-dim) 0%, var(--surface) 60%); }
  .alert-card.alert-gold { border-left: 4px solid var(--gold);  background: linear-gradient(135deg, var(--gold-dim) 0%, var(--surface) 60%); }
  .alert-card.alert-blue { border-left: 4px solid var(--blue);  background: linear-gradient(135deg, var(--blue-dim) 0%, var(--surface) 60%); }
  .alert-card.alert-green{ border-left: 4px solid var(--green); background: linear-gradient(135deg, var(--green-dim) 0%, var(--surface) 60%); }
  .alert-card.alert-done { border-left: 4px solid var(--green); background: var(--surface2); border-color: var(--green); opacity: 0.85; }
  .alert-icon-wrap {
    width: 36px; height: 36px; border-radius: 8px;
    display: flex; align-items: center; justify-content: center;
    font-size: 18px; flex-shrink: 0;
  }
  .alert-icon-wrap.red { background: var(--red-dim); }
  .alert-icon-wrap.gold { background: var(--gold-dim); }
  .alert-icon-wrap.blue { background: var(--blue-dim); }
  .alert-icon-wrap.green { background: var(--green-dim); }
  .alert-info { flex: 1; min-width: 0; }
  .alert-name { font-size: 13px; font-weight: 600; color: var(--text); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
  .alert-detail { font-size: 11px; color: var(--text2); margin-top: 2px; }
  .alert-days { font-size: 11px; font-weight: 700; white-space: nowrap; }
  .alert-days.red { color: var(--red); }
  .alert-days.gold { color: var(--gold); }
  .alert-days.blue { color: var(--blue); }
  .alert-days.green { color: var(--green); }

  /* ALERTS PAGE */
  #page-alerts .alert-section { margin-bottom: 32px; }


  /* ===== TEMA AYARLARI PANELİ ===== */
  .settings-panel {
    position: fixed;
    top: 0; right: -360px;
    width: 360px;
    height: 100vh;
    background: var(--surface);
    border-left: 1px solid var(--border2);
    z-index: 200;
    display: flex;
    flex-direction: column;
    transition: right 0.3s cubic-bezier(0.4,0,0.2,1);
    box-shadow: -8px 0 32px rgba(0,0,0,0.5);
  }
  .settings-panel.open { right: 0; }
  .settings-overlay {
    position: fixed; inset: 0;
    background: rgba(0,0,0,0.5);
    z-index: 199;
    display: none;
    backdrop-filter: blur(2px);
    pointer-events: none;
  }
  .settings-overlay.open { pointer-events: auto; }
  .settings-overlay.open { display: block; }
  .settings-header {
    padding: 20px 24px;
    border-bottom: 1px solid var(--border);
    display: flex; align-items: center; justify-content: space-between;
    flex-shrink: 0;
  }
  .settings-title {
    font-family: var(--font-serif);
    font-size: 16px; font-weight: 600; color: var(--text);
  }
  .settings-close {
    background: none; border: none; color: var(--text3);
    cursor: pointer; font-size: 20px; padding: 4px;
    transition: var(--transition);
  }
  .settings-close:hover { color: var(--text); }
  .settings-body {
    flex: 1; overflow-y: auto;
    padding: 20px 24px;
  }
  .settings-section {
    margin-bottom: 24px;
  }
  .settings-section-title {
    font-size: 10px; font-weight: 700; color: var(--text3);
    text-transform: uppercase; letter-spacing: 1.5px;
    margin-bottom: 14px;
    padding-bottom: 6px;
    border-bottom: 1px solid var(--border);
  }
  .setting-row {
    display: flex; align-items: center; justify-content: space-between;
    margin-bottom: 12px;
    gap: 12px;
  }
  .setting-label {
    font-size: 12px; font-weight: 500; color: var(--text2);
    min-width: 100px;
    display: flex; align-items: center; gap: 6px;
  }
  .setting-control {
    display: flex; align-items: center; gap: 8px;
  }
  .setting-color {
    width: 36px; height: 36px;
    border-radius: 8px;
    border: 2px solid var(--border2);
    cursor: pointer;
    padding: 0;
    background: none;
    overflow: hidden;
  }
  .setting-color input[type="color"] {
    width: 100%; height: 100%;
    border: none; cursor: pointer;
    padding: 0; margin: 0;
    background: none;
  }
  .setting-hex {
    width: 72px;
    background: var(--surface2);
    border: 1px solid var(--border2);
    color: var(--text);
    padding: 6px 8px;
    border-radius: 6px;
    font-size: 11px;
    font-family: monospace;
    text-transform: uppercase;
  }
  .setting-range {
    width: 110px;
    accent-color: var(--gold);
  }
  .setting-range-val {
    font-size: 11px; color: var(--text3);
    min-width: 32px; text-align: right;
  }
  .settings-preset-row {
    display: grid; grid-template-columns: repeat(4, 1fr);
    gap: 8px; margin-bottom: 20px;
  }
  .settings-preset {
    border-radius: 8px; padding: 8px 4px;
    font-size: 10px; font-weight: 600;
    cursor: pointer; border: 2px solid var(--border);
    text-align: center; transition: var(--transition);
    background: var(--surface2);
    color: var(--text2);
  }
  .settings-preset:hover { border-color: var(--gold); color: var(--text); }
  .settings-footer {
    padding: 16px 24px;
    border-top: 1px solid var(--border);
    display: flex; gap: 10px;
    flex-shrink: 0;
  }
  .btn-settings-reset {
    flex: 1; background: var(--surface2); color: var(--text2);
    border: 1px solid var(--border2); border-radius: var(--radius-sm);
    padding: 10px; font-size: 12px; font-family: inherit;
    cursor: pointer; transition: var(--transition);
  }
  .btn-settings-reset:hover { border-color: var(--text3); color: var(--text); }
  .btn-settings-save {
    flex: 2; background: var(--gold); color: #000;
    border: none; border-radius: var(--radius-sm);
    padding: 10px; font-size: 12px; font-weight: 600;
    font-family: inherit; cursor: pointer; transition: var(--transition);
  }
  .btn-settings-save:hover { opacity: 0.85; }

  /* Settings gear button in topbar */
  .btn-settings-gear {
    background: none; border: 1px solid var(--border2);
    color: var(--text3); border-radius: var(--radius-sm);
    padding: 6px 10px; cursor: pointer;
    font-size: 16px; transition: var(--transition);
    display: flex; align-items: center;
  }
  .btn-settings-gear:hover { color: var(--gold); border-color: var(--gold); }


  /* Sidebar editor in settings panel */
  .settings-tabs {
    display: flex; border-bottom: 1px solid var(--border);
    margin: 0 -24px 20px; padding: 0 24px;
    gap: 0;
  }
  .settings-tab {
    padding: 10px 16px; font-size: 12px; font-weight: 600;
    color: var(--text3); cursor: pointer; border: none;
    background: none; border-bottom: 2px solid transparent;
    transition: var(--transition); font-family: inherit;
    white-space: nowrap;
  }
  .settings-tab.active { color: var(--gold); border-bottom-color: var(--gold); }
  .settings-tab:hover:not(.active) { color: var(--text2); }

  .sb-edit-item {
    display: flex; align-items: center; gap: 8px;
    background: var(--surface2); border: 1px solid var(--border);
    border-radius: 8px; padding: 8px 10px;
    margin-bottom: 8px; transition: var(--transition);
  }
  .sb-edit-item:hover { border-color: var(--border2); }
  .sb-drag-handle {
    color: var(--text3); cursor: grab; font-size: 14px; flex-shrink: 0;
    user-select: none;
  }
  .sb-drag-handle:active { cursor: grabbing; }
  .sb-item-icon-input {
    width: 36px; text-align: center;
    background: var(--surface3); border: 1px solid var(--border2);
    color: var(--text); border-radius: 6px; padding: 5px 4px;
    font-size: 16px; font-family: inherit;
  }
  .sb-item-label-input {
    flex: 1; background: var(--surface3); border: 1px solid var(--border2);
    color: var(--text); border-radius: 6px; padding: 5px 8px;
    font-size: 12px; font-family: inherit;
  }
  .sb-item-label-input:focus, .sb-item-icon-input:focus {
    outline: none; border-color: var(--gold);
  }
  .sb-item-type {
    font-size: 9px; color: var(--text3); background: var(--surface3);
    padding: 2px 6px; border-radius: 4px; flex-shrink: 0;
  }
  .sb-delete-btn {
    background: none; border: none; color: var(--text3);
    cursor: pointer; font-size: 14px; padding: 2px 4px;
    transition: var(--transition); flex-shrink: 0;
  }
  .sb-delete-btn:hover { color: var(--red); }
  .sb-section-header {
    display: flex; align-items: center; gap: 8px;
    background: var(--surface3); border: 1px solid var(--border2);
    border-radius: 8px; padding: 8px 10px;
    margin-bottom: 8px;
  }
  .sb-section-input {
    flex: 1; background: none; border: none; color: var(--text3);
    font-size: 10px; font-weight: 700; text-transform: uppercase;
    letter-spacing: 1.5px; font-family: inherit; padding: 0;
  }
  .sb-section-input:focus { outline: none; color: var(--text2); }
  .sb-add-btns {
    display: flex; gap: 8px; margin-top: 12px; margin-bottom: 20px;
  }
  .sb-add-btn {
    flex: 1; background: var(--surface2); border: 1px dashed var(--border2);
    color: var(--text3); border-radius: 8px; padding: 8px;
    font-size: 11px; font-family: inherit; cursor: pointer;
    transition: var(--transition); display: flex; align-items: center;
    justify-content: center; gap: 4px;
  }
  .sb-add-btn:hover { color: var(--gold); border-color: var(--gold); }
  .sb-logo-section { margin-bottom: 20px; }
  .sb-logo-input {
    width: 100%; background: var(--surface2); border: 1px solid var(--border2);
    color: var(--text); border-radius: 8px; padding: 8px 12px;
    font-size: 13px; font-family: inherit; margin-bottom: 8px;
  }
  .sb-logo-input:focus { outline: none; border-color: var(--gold); }
  .sb-vis-toggle {
    display: flex; align-items: center; gap: 8px;
    font-size: 11px; color: var(--text2); margin-bottom: 6px;
    cursor: pointer;
  }
  .sb-vis-toggle input[type="checkbox"] { accent-color: var(--gold); }


  /* ===== MUHASEBe RAPOR ===== */
  .acc-report-tabs {
    display: flex; gap: 0; margin-bottom: 24px;
    background: var(--surface2); border-radius: var(--radius-sm);
    padding: 4px; width: fit-content;
  }
  .acc-report-tab {
    padding: 7px 18px; font-size: 12px; font-weight: 600;
    color: var(--text3); cursor: pointer; border: none;
    background: none; border-radius: 6px;
    transition: var(--transition); font-family: inherit;
  }
  .acc-report-tab.active {
    background: var(--surface); color: var(--text);
    box-shadow: 0 1px 4px rgba(0,0,0,0.3);
  }
  .acc-period-nav {
    display: flex; align-items: center; gap: 12px; margin-bottom: 20px;
  }
  .acc-period-label {
    font-family: var(--font-serif); font-size: 18px; font-weight: 600;
    color: var(--text); min-width: 180px; text-align: center;
  }
  .acc-period-btn {
    background: var(--surface2); border: 1px solid var(--border2);
    color: var(--text2); border-radius: 8px; width: 32px; height: 32px;
    cursor: pointer; font-size: 16px; display: flex; align-items: center;
    justify-content: center; transition: var(--transition);
    flex-shrink: 0;
  }
  .acc-period-btn:hover { color: var(--gold); border-color: var(--gold); }
  .acc-period-btn.today-btn {
    width: auto; padding: 0 12px; font-size: 11px; font-weight: 600;
  }
  .acc-summary-grid {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(160px, 1fr));
    gap: 12px; margin-bottom: 24px;
  }
  .acc-summary-card {
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius-sm);
    padding: 14px 16px;
  }
  .acc-summary-card.income { border-left: 3px solid var(--green); }
  .acc-summary-card.expense { border-left: 3px solid var(--red); }
  .acc-summary-card.net-pos { border-left: 3px solid var(--blue); }
  .acc-summary-card.net-neg { border-left: 3px solid var(--red); }
  .acc-summary-val {
    font-family: var(--font-serif); font-size: 20px; font-weight: 700;
    color: var(--text); margin-bottom: 3px;
  }
  .acc-summary-val.green { color: var(--green); }
  .acc-summary-val.red   { color: var(--red);   }
  .acc-summary-val.blue  { color: var(--blue);  }
  .acc-summary-lbl { font-size: 11px; color: var(--text3); font-weight: 600; text-transform: uppercase; letter-spacing: .5px; }
  .acc-summary-sub { font-size: 11px; color: var(--text3); margin-top: 4px; }

  /* Monthly breakdown chart */
  .acc-chart-wrap {
    background: var(--surface); border: 1px solid var(--border);
    border-radius: var(--radius); padding: 20px; margin-bottom: 24px;
  }
  .acc-chart-title {
    font-size: 13px; font-weight: 600; color: var(--text);
    margin-bottom: 16px; display: flex; align-items: center;
    justify-content: space-between;
  }
  .acc-bar-chart {
    display: flex; align-items: flex-end; gap: 6px;
    height: 120px; padding: 0 4px;
  }
  .acc-bar-group {
    display: flex; flex-direction: column; align-items: center;
    gap: 2px; flex: 1;
  }
  .acc-bar-wrap { display: flex; gap: 2px; align-items: flex-end; width: 100%; }
  .acc-bar {
    border-radius: 3px 3px 0 0; min-height: 2px;
    transition: height .3s ease, opacity .15s ease, transform .15s ease, box-shadow .15s ease;
    cursor: pointer; flex: 1; position: relative;
  }
  .acc-bar.income-bar { background: var(--green); opacity: 0.8; }
  .acc-bar.expense-bar { background: var(--red); opacity: 0.8; }
  .acc-bar:hover {
    opacity: 1;
    transform: scaleY(1.04);
    transform-origin: bottom;
    box-shadow: 0 -3px 12px rgba(0,0,0,0.35);
    z-index: 2;
  }
  .acc-bar-group:hover .acc-bar-label {
    color: var(--text2);
    font-weight: 600;
  }
  .acc-bar-tooltip {
    position: absolute;
    bottom: calc(100% + 6px);
    left: 50%;
    transform: translateX(-50%);
    background: var(--surface);
    border: 1px solid var(--border2);
    border-radius: 6px;
    padding: 5px 9px;
    font-size: 11px;
    font-weight: 600;
    white-space: nowrap;
    pointer-events: none;
    box-shadow: var(--shadow);
    opacity: 0;
    transition: opacity .15s ease;
    z-index: 10;
  }
  .acc-bar:hover .acc-bar-tooltip { opacity: 1; }
  .acc-bar-tooltip.income { color: var(--green); }
  .acc-bar-tooltip.expense { color: var(--red); }
  .acc-bar-label { font-size: 9px; color: var(--text3); text-align: center; }
  .acc-bar-legend {
    display: flex; gap: 16px; margin-top: 12px;
    justify-content: center; font-size: 11px; color: var(--text3);
  }
  .acc-bar-legend span { display: flex; align-items: center; gap: 5px; }
  .acc-legend-dot { width: 8px; height: 8px; border-radius: 50%; }

  /* Category breakdown */
  .acc-category-grid {
    display: grid; grid-template-columns: 1fr 1fr; gap: 16px;
    margin-bottom: 24px;
  }
  .acc-category-card {
    background: var(--surface); border: 1px solid var(--border);
    border-radius: var(--radius); padding: 16px;
  }
  .acc-category-title {
    font-size: 12px; font-weight: 600; color: var(--text3);
    text-transform: uppercase; letter-spacing: .5px; margin-bottom: 12px;
  }
  .acc-category-row {
    display: flex; align-items: center; justify-content: space-between;
    margin-bottom: 8px; gap: 8px;
  }
  .acc-category-name { font-size: 12px; color: var(--text2); flex: 1; }
  .acc-category-amount { font-size: 12px; font-weight: 600; }
  .acc-category-bar-bg {
    height: 4px; background: var(--surface3); border-radius: 2px;
    margin-top: 3px; overflow: hidden;
  }
  .acc-category-bar-fill { height: 100%; border-radius: 2px; }
  @media (max-width: 600px) {
    .acc-category-grid { grid-template-columns: 1fr; }
  }


  /* ===== TOPLU SEÇİM ===== */
  .bulk-bar {
    display: none; align-items: center; gap: 12px;
    background: var(--gold-dim); border: 1px solid var(--gold);
    border-radius: var(--radius-sm); padding: 8px 14px;
    margin-bottom: 12px; flex-wrap: wrap;
  }
  .bulk-bar.visible { display: flex; }
  .bulk-count {
    font-size: 13px; font-weight: 600; color: var(--gold);
    flex-shrink: 0;
  }
  .bulk-actions { display: flex; gap: 8px; flex-wrap: wrap; }
  .bulk-btn {
    background: var(--surface2); border: 1px solid var(--border2);
    color: var(--text2); border-radius: 6px; padding: 5px 12px;
    font-size: 11px; font-weight: 600; font-family: inherit;
    cursor: pointer; transition: var(--transition);
  }
  .bulk-btn:hover { color: var(--text); border-color: var(--text3); }
  .bulk-btn.danger { color: var(--red); border-color: var(--red-dim); }
  .bulk-btn.danger:hover { background: var(--red-dim); }
  .bulk-deselect {
    margin-left: auto; background: none; border: none;
    color: var(--text3); cursor: pointer; font-size: 12px;
    font-family: inherit;
  }
  .bulk-deselect:hover { color: var(--text); }
  /* Row checkbox */
  .row-check { width: 16px; height: 16px; accent-color: var(--gold); cursor: pointer; }
  .th-check { width: 36px; }
  tr.selected-row { background: var(--gold-dim) !important; }
  /* Card checkbox for owners/contracts */
  .card-check-wrap {
    position: absolute; top: 10px; right: 10px;
    z-index: 2;
  }
  .card-check-wrap input { width: 16px; height: 16px; accent-color: var(--gold); cursor: pointer; }
  .owner-card, .contract-card { position: relative; }


  /* ===== GİRİŞ EKRANI ===== */
  .login-wrap {
    min-height:100vh;display:flex;align-items:center;
    justify-content:center;background:var(--bg);padding:20px;
  }
  .login-card {
    background:var(--surface);border:1px solid var(--border2);
    border-radius:20px;padding:40px;width:100%;max-width:400px;
    box-shadow:var(--shadow-lg);animation:modalIn .3s ease;
    overflow:hidden;
  }

  /* Login skyline animation */
  .login-anim {
    margin: -40px -40px 24px -40px;
    background: linear-gradient(180deg, #060a10 0%, #0a0f18 60%, var(--surface) 100%);
    padding: 12px 0 0;
    border-bottom: 1px solid rgba(201,168,76,0.12);
    animation: loginAnimFadeIn 1s ease both;
  }
  @keyframes loginAnimFadeIn {
    from { opacity: 0; transform: translateY(-10px); }
    to   { opacity: 1; transform: translateY(0); }
  }

  /* Rising buildings */
  .login-anim svg rect[fill="#c9a84c"],
  .login-anim svg rect[fill="none"] {
    animation: buildingRise 1.2s cubic-bezier(0.22,1,0.36,1) both;
    transform-origin: bottom;
  }

  /* Blinking windows */
  @keyframes winBlink {
    0%, 100% { opacity: 1; }
    45%       { opacity: 1; }
    50%       { opacity: 0.15; }
    55%       { opacity: 1; }
  }
  @keyframes winBlink2 {
    0%, 100% { opacity: 1; }
    20%       { opacity: 1; }
    25%       { opacity: 0.1; }
    30%       { opacity: 1; }
    70%       { opacity: 1; }
    75%       { opacity: 0.2; }
    80%       { opacity: 1; }
  }
  @keyframes winBlink3 {
    0%, 60%, 100% { opacity: 1; }
    65%            { opacity: 0; }
    70%            { opacity: 1; }
  }
  .win-lit   { animation: winBlink  4.5s infinite ease-in-out; }
  .win-lit-2 { animation: winBlink2 6s   infinite ease-in-out; }
  .win-lit-3 { animation: winBlink3 3.8s infinite ease-in-out; }

  /* Twinkling stars */
  @keyframes starTwinkle {
    0%, 100% { opacity: 0.6; r: 0.8px; }
    50%       { opacity: 0.1; r: 0.4px; }
  }
  .stars circle { animation: starTwinkle 3s infinite ease-in-out; }
  .stars circle:nth-child(2) { animation-delay: 0.7s; }
  .stars circle:nth-child(3) { animation-delay: 1.4s; }
  .stars circle:nth-child(4) { animation-delay: 0.3s; }
  .stars circle:nth-child(5) { animation-delay: 1.9s; }
  .stars circle:nth-child(6) { animation-delay: 0.9s; }
  .stars circle:nth-child(7) { animation-delay: 2.2s; }
  .stars circle:nth-child(8) { animation-delay: 1.1s; }

  .login-logo {
    font-family:var(--font-serif);font-size:26px;font-weight:700;
    color:var(--gold);text-align:center;margin-bottom:6px;
  }
  .login-sub {
    font-size:12px;color:var(--text3);text-align:center;
    letter-spacing:2px;text-transform:uppercase;margin-bottom:32px;
  }
  .login-field{margin-bottom:16px;}
  .login-field label{font-size:12px;color:var(--text2);font-weight:500;display:block;margin-bottom:6px;}
  .login-field input{
    width:100%;background:var(--surface2);border:1px solid var(--border2);
    color:var(--text);padding:11px 14px;border-radius:var(--radius-sm);
    font-size:14px;font-family:inherit;outline:none;transition:var(--transition);
  }
  .login-field input:focus{border-color:var(--gold);background:var(--surface3);}
  .login-btn{
    width:100%;background:var(--gold);color:#000;border:none;
    padding:13px;border-radius:var(--radius-sm);font-size:14px;
    font-weight:700;font-family:inherit;cursor:pointer;
    transition:var(--transition);margin-top:8px;
  }
  .login-btn:hover{background:var(--gold-light);}
  .login-error{
    background:var(--red-dim);border:1px solid rgba(224,92,92,.3);
    color:var(--red);border-radius:var(--radius-sm);padding:10px 14px;
    font-size:13px;margin-bottom:16px;display:none;
  }
  .login-error.show{display:block;}
  .admin-badge{
    background:var(--gold-dim);color:var(--gold);font-size:10px;
    font-weight:700;padding:2px 8px;border-radius:10px;
    border:1px solid rgba(201,168,76,.3);margin-left:6px;
  }
  .user-menu{position:relative;}
  .user-menu-btn{
    background:var(--surface2);border:1px solid var(--border2);
    color:var(--text2);border-radius:var(--radius-sm);
    padding:6px 12px;cursor:pointer;font-size:12px;
    font-family:inherit;display:flex;align-items:center;gap:6px;
    transition:var(--transition);
  }
  .user-menu-btn:hover{color:var(--text);border-color:var(--text3);}
  .user-dropdown{
    position:absolute;top:calc(100% + 6px);right:0;
    background:var(--surface);border:1px solid var(--border2);
    border-radius:var(--radius-sm);min-width:220px;
    box-shadow:var(--shadow-lg);z-index:200;display:none;overflow:hidden;
  }
  .user-dropdown.open{display:block;}
  .user-dropdown-info{
    padding:12px 14px;border-bottom:1px solid var(--border);
    background:var(--surface2);
  }
  .user-dropdown-email{font-size:11px;color:var(--text3);}
  .user-dropdown-name{font-size:13px;font-weight:600;color:var(--text);}
  .user-dropdown-item{
    padding:10px 14px;font-size:13px;color:var(--text2);
    cursor:pointer;transition:var(--transition);
    border-bottom:1px solid var(--border);
  }
  .user-dropdown-item:last-child{border-bottom:none;}
  .user-dropdown-item:hover{background:var(--surface2);color:var(--text);}
  .user-dropdown-item.danger{color:var(--red);}
  .user-dropdown-item.danger:hover{background:var(--red-dim);}
  .admin-user-row{
    display:flex;align-items:center;gap:10px;
    padding:10px 0;border-bottom:1px solid var(--border);
  }
  .admin-user-row:last-child{border-bottom:none;}
  .admin-user-avatar{
    width:36px;height:36px;border-radius:10px;
    background:var(--gold-dim);color:var(--gold);
    display:flex;align-items:center;justify-content:center;
    font-size:14px;font-weight:700;flex-shrink:0;
  }


  /* ===== MUHASEBE ANİMASYON ===== */

  /* Bar büyüme: aşağıdan yukarı süpürme */
  @keyframes accBarGrow {
    0%   { transform: scaleY(0); opacity: 0; }
    60%  { opacity: 1; }
    80%  { transform: scaleY(1.08); }
    100% { transform: scaleY(1);   opacity: 1; }
  }
  .acc-bar {
    transform-origin: bottom;
    animation: accBarGrow 0.55s cubic-bezier(0.22,1,0.36,1) both;
  }
  .acc-bar.income-bar  { animation-delay: calc(var(--bar-idx, 0) * 50ms); }
  .acc-bar.expense-bar { animation-delay: calc(var(--bar-idx, 0) * 50ms + 25ms); }

  /* Özet kartlar: aşağıdan fırlama */
  @keyframes accSummaryIn {
    0%   { opacity: 0; transform: translateY(24px) scale(0.95); }
    70%  { transform: translateY(-4px) scale(1.01); }
    100% { opacity: 1; transform: translateY(0)    scale(1); }
  }
  .acc-summary-card {
    animation: accSummaryIn 0.5s cubic-bezier(0.22,1,0.36,1) both;
  }
  .acc-summary-card:nth-child(1) { animation-delay: 0ms;   }
  .acc-summary-card:nth-child(2) { animation-delay: 80ms;  }
  .acc-summary-card:nth-child(3) { animation-delay: 160ms; }
  .acc-summary-card:nth-child(4) { animation-delay: 240ms; }

  /* Kategori satırları: soldan süzülme */
  @keyframes accCategoryIn {
    0%   { opacity: 0; transform: translateX(-20px); }
    100% { opacity: 1; transform: translateX(0); }
  }
  .acc-category-row {
    animation: accCategoryIn 0.4s cubic-bezier(0.22,1,0.36,1) both;
  }

  /* Bar chart wrapper: soldan açılma */
  @keyframes accChartIn {
    0%   { opacity: 0; transform: translateY(16px); }
    100% { opacity: 1; transform: translateY(0); }
  }
  .acc-chart-wrap {
    animation: accChartIn 0.45s cubic-bezier(0.22,1,0.36,1) both;
  }


  /* ===== ARKA PLAN FOTOĞRAFI ===== */
  .bg-image-preview {
    width: 100%; height: 120px; border-radius: var(--radius-sm);
    object-fit: cover; border: 1px solid var(--border2);
    display: block; margin-bottom: 8px;
    background: var(--surface2);
  }
  .bg-image-drop {
    border: 2px dashed var(--border2); border-radius: var(--radius-sm);
    padding: 20px; text-align: center; cursor: pointer;
    transition: var(--transition); background: var(--surface2);
    position: relative; margin-bottom: 8px;
  }
  .bg-image-drop:hover, .bg-image-drop.drag-over {
    border-color: var(--gold); background: var(--gold-glow);
  }
  .bg-image-drop input[type=file] {
    position: absolute; inset: 0; opacity: 0;
    cursor: pointer; width: 100%; height: 100%;
  }
  .bg-image-drop-text { font-size: 12px; color: var(--text3); line-height: 1.5; }
  .bg-options-row {
    display: flex; gap: 6px; flex-wrap: wrap; margin-bottom: 8px;
  }
  .bg-option-btn {
    flex: 1; min-width: 60px;
    background: var(--surface2); border: 1px solid var(--border2);
    color: var(--text2); border-radius: 6px; padding: 6px 8px;
    font-size: 11px; font-family: inherit; cursor: pointer;
    transition: var(--transition); text-align: center;
  }
  .bg-option-btn:hover { border-color: var(--gold); color: var(--gold); }
  .bg-option-btn.active { background: var(--gold-dim); color: var(--gold); border-color: var(--gold); }
  .bg-opacity-row {
    display: flex; align-items: center; gap: 8px; margin-bottom: 8px;
  }
  .bg-opacity-label { font-size: 11px; color: var(--text3); white-space: nowrap; }

</style>
</head>
<body>

<div id="appBgLayer" style="position:fixed;inset:0;z-index:0;pointer-events:none;display:none"></div>
<div id="loginScreen" style="position:relative;z-index:1" class="login-wrap" style="display:none">
  <div class="login-card">
    <!-- Animated building skyline above the panel -->
    <div class="login-anim" aria-hidden="true">
      <svg viewBox="0 0 380 90" xmlns="http://www.w3.org/2000/svg" style="width:100%;height:90px;display:block">
        <!-- Ambient glow -->
        <defs>
          <radialGradient id="horizGlow" cx="50%" cy="100%" r="60%">
            <stop offset="0%" stop-color="#c9a84c" stop-opacity="0.18"/>
            <stop offset="100%" stop-color="#c9a84c" stop-opacity="0"/>
          </radialGradient>
          <filter id="softBlur"><feGaussianBlur stdDeviation="1.2"/></filter>
        </defs>
        <rect x="0" y="0" width="380" height="90" fill="url(#horizGlow)"/>

        <!-- Back buildings (dimmer) -->
        <g opacity="0.3" fill="#c9a84c">
          <rect x="10"  y="55" width="18" height="35" rx="1"/>
          <rect x="35"  y="42" width="14" height="48" rx="1"/>
          <rect x="320" y="50" width="20" height="40" rx="1"/>
          <rect x="346" y="38" width="16" height="52" rx="1"/>
        </g>

        <!-- Mid buildings -->
        <g opacity="0.55" fill="#c9a84c">
          <rect x="55"  y="48" width="22" height="42" rx="1"/>
          <rect x="82"  y="32" width="18" height="58" rx="1"/>
          <rect x="105" y="52" width="16" height="38" rx="1"/>
          <rect x="270" y="46" width="20" height="44" rx="1"/>
          <rect x="295" y="30" width="18" height="60" rx="1"/>
          <rect x="318" y="54" width="14" height="36" rx="1"/>
        </g>

        <!-- Windows mid buildings -->
        <g fill="#0f0f0f" opacity="0.6">
          <rect x="59"  y="52" width="5" height="5" rx="0.5"/><rect x="68"  y="52" width="5" height="5" rx="0.5"/>
          <rect x="59"  y="62" width="5" height="5" rx="0.5"/><rect x="68"  y="62" width="5" height="5" rx="0.5"/>
          <rect x="86"  y="38" width="5" height="5" rx="0.5"/><rect x="95"  y="38" width="5" height="5" rx="0.5"/>
          <rect x="86"  y="48" width="5" height="5" rx="0.5"/><rect x="95"  y="48" width="5" height="5" rx="0.5"/>
          <rect x="274" y="50" width="5" height="5" rx="0.5"/><rect x="283" y="50" width="5" height="5" rx="0.5"/>
          <rect x="299" y="36" width="5" height="5" rx="0.5"/><rect x="308" y="36" width="5" height="5" rx="0.5"/>
        </g>

        <!-- Center tall tower -->
        <rect x="168" y="10" width="44" height="80" rx="2" fill="#c9a84c" opacity="0.85"/>
        <!-- Tower spire -->
        <polygon points="190,0 182,12 198,12" fill="#c9a84c" opacity="0.85"/>
        <!-- Tower windows - lit ones animate -->
        <g fill="#0f0f0f">
          <rect x="174" y="18" width="7" height="7" rx="0.5"/>
          <rect x="185" y="18" width="7" height="7" rx="0.5"/>
          <rect x="196" y="18" width="7" height="7" rx="0.5"/>
          <rect x="174" y="30" width="7" height="7" rx="0.5"/>
          <rect x="185" y="30" width="7" height="7" rx="0.5"/>
          <rect x="196" y="30" width="7" height="7" rx="0.5"/>
          <rect x="174" y="42" width="7" height="7" rx="0.5"/>
          <rect x="185" y="42" width="7" height="7" rx="0.5"/>
          <rect x="196" y="42" width="7" height="7" rx="0.5"/>
          <rect x="174" y="54" width="7" height="7" rx="0.5"/>
          <rect x="185" y="54" width="7" height="7" rx="0.5"/>
          <rect x="196" y="54" width="7" height="7" rx="0.5"/>
        </g>
        <!-- Lit windows (gold) with flicker animation -->
        <rect class="win-lit" x="185" y="18" width="7" height="7" rx="0.5" fill="#fff3c4"/>
        <rect class="win-lit win-lit-2" x="174" y="30" width="7" height="7" rx="0.5" fill="#fff3c4"/>
        <rect class="win-lit win-lit-3" x="196" y="42" width="7" height="7" rx="0.5" fill="#fff3c4"/>
        <rect class="win-lit win-lit-2" x="185" y="54" width="7" height="7" rx="0.5" fill="#fff3c4"/>

        <!-- Left tower -->
        <rect x="126" y="22" width="30" height="68" rx="2" fill="#c9a84c" opacity="0.7"/>
        <g fill="#0f0f0f">
          <rect x="131" y="28" width="6" height="6" rx="0.5"/><rect x="141" y="28" width="6" height="6" rx="0.5"/>
          <rect x="131" y="40" width="6" height="6" rx="0.5"/><rect x="141" y="40" width="6" height="6" rx="0.5"/>
          <rect x="131" y="52" width="6" height="6" rx="0.5"/><rect x="141" y="52" width="6" height="6" rx="0.5"/>
        </g>
        <rect class="win-lit win-lit-3" x="141" y="28" width="6" height="6" rx="0.5" fill="#fff3c4"/>
        <rect class="win-lit" x="131" y="52" width="6" height="6" rx="0.5" fill="#fff3c4"/>

        <!-- Right tower -->
        <rect x="224" y="22" width="30" height="68" rx="2" fill="#c9a84c" opacity="0.7"/>
        <g fill="#0f0f0f">
          <rect x="229" y="28" width="6" height="6" rx="0.5"/><rect x="239" y="28" width="6" height="6" rx="0.5"/>
          <rect x="229" y="40" width="6" height="6" rx="0.5"/><rect x="239" y="40" width="6" height="6" rx="0.5"/>
          <rect x="229" y="52" width="6" height="6" rx="0.5"/><rect x="239" y="52" width="6" height="6" rx="0.5"/>
        </g>
        <rect class="win-lit win-lit-2" x="229" y="40" width="6" height="6" rx="0.5" fill="#fff3c4"/>
        <rect class="win-lit win-lit-3" x="239" y="52" width="6" height="6" rx="0.5" fill="#fff3c4"/>

        <!-- Horizon line glow -->
        <line x1="0" y1="90" x2="380" y2="90" stroke="#c9a84c" stroke-width="1.5" opacity="0.25"/>

        <!-- Stars -->
        <g class="stars" fill="#c9a84c">
          <circle cx="20"  cy="8"  r="0.8" opacity="0.6"/><circle cx="50"  cy="4"  r="1"   opacity="0.5"/>
          <circle cx="100" cy="6"  r="0.7" opacity="0.7"/><circle cx="160" cy="3"  r="0.9" opacity="0.5"/>
          <circle cx="220" cy="5"  r="0.7" opacity="0.6"/><circle cx="280" cy="4"  r="1"   opacity="0.5"/>
          <circle cx="340" cy="7"  r="0.8" opacity="0.6"/><circle cx="360" cy="3"  r="0.6" opacity="0.4"/>
        </g>
      </svg>
    </div>

    <div class="login-logo">🏛 EstateFlow</div>
    <div class="login-sub">Gayrimenkul CRM</div>
    <div class="login-error" id="loginError"></div>
    <div class="login-field">
      <label>Kullanıcı Adı</label>
      <input type="text" id="loginUser" placeholder="kullanici_adi"
        onkeydown="if(event.key==='Enter')document.getElementById('loginPass').focus()">
    </div>
    <div class="login-field">
      <label>Şifre</label>
      <input type="password" id="loginPass" placeholder="••••••••"
        onkeydown="if(event.key==='Enter')handleLogin()">
    </div>
    <button class="login-btn" onclick="handleLogin()">Giriş Yap</button>
  </div>
</div>

<div id="appRoot" style="display:none;position:relative;z-index:1">
<div class="sidebar-overlay" id="sidebarOverlay" onclick="closeSidebar()"></div>

<div class="app">
  <!-- SIDEBAR -->
  <aside class="sidebar" id="sidebar">
    <div class="logo">
      <div class="logo-mark">🏛 Estate<span>Flow</span></div>
      <div class="logo-sub">Gayrimenkul CRM</div>
    </div>
    <nav>
      <div class="nav-section-label">Genel Bakış</div>
      <div class="nav-item active" data-page="dashboard">
        <span class="nav-icon">📊</span> Gösterge Paneli
      </div>
      <div class="nav-item" data-page="followup">
        <span class="nav-icon">🔔</span> Takipler
        <span class="nav-badge" id="followupBadge" style="display:none">0</span>
      </div>
      <div class="nav-item" data-page="alerts">
        <span class="nav-icon">⚠️</span> Hatırlatıcılar
        <span class="nav-badge" id="alertsBadge" style="display:none">0</span>
      </div>
      <div class="nav-section-label">Ana Modüller</div>
      <div class="nav-item" data-page="clients">
        <span class="nav-icon">👥</span> Müşteriler & Adaylar
      </div>
      <div class="nav-item" data-page="demands">
        <span class="nav-icon">📋</span> Talepler
        <span class="nav-badge" id="demandsBadge" style="display:none">0</span>
      </div>
      <div class="nav-item" data-page="properties">
        <span class="nav-icon">🏠</span> Portföy
      </div>
      <div class="nav-item" data-page="owners">
        <span class="nav-icon">👤</span> Mülk Sahipleri
      </div>
      <div class="nav-item" data-page="showings">
        <span class="nav-icon">🔑</span> Gösterimler
      </div>
      <div class="nav-item" data-page="pipeline">
        <span class="nav-icon">📈</span> Satış Hunisi
      </div>
      <div class="nav-item" data-page="performance">
        <span class="nav-icon">📊</span> Danışman Performansı
      </div>
      <div class="nav-section-label">Finans</div>
      <div class="nav-item" data-page="transactions">
        <span class="nav-icon">💼</span> İşlemler
      </div>
      <div class="nav-item" data-page="accounting">
        <span class="nav-icon">💰</span> Muhasebe
      </div>
      <div class="nav-item" data-page="contracts">
        <span class="nav-icon">📄</span> Kira Kontratları
      </div>
      <div class="nav-section-label">Araçlar</div>
      <div class="nav-item" id="fsboNavBtn" data-page="fsbo">
        <span class="nav-icon">📞</span> FSBO Arama Defteri
      </div>
    </nav>
    <div class="sidebar-footer">EstateFlow CRM v1.0</div>
  </aside>

  <!-- MAIN -->
  <div class="main">
    <!-- TOPBAR -->
    <div class="topbar">
      <button class="hamburger" onclick="toggleSidebar()">☰</button>
      <div class="topbar-title" id="pageTitle">Gösterge Paneli</div>
      <div class="topbar-actions">
        <div class="user-menu" id="userMenuWrap">
        <button type="button" class="user-menu-btn" onclick="toggleUserMenu()">
          <span id="userMenuName">...</span> ▾
        </button>
        <div class="user-dropdown" id="userDropdown">
          <div class="user-dropdown-info">
            <div class="user-dropdown-name" id="dropdownName">—</div>
            <div class="user-dropdown-email" id="dropdownRole">—</div>
          </div>
          <div class="user-dropdown-item" id="adminPanelBtn" onclick="openAdminPanel()" style="display:none">👥 Kullanıcı Yönetimi</div>
          <div class="user-dropdown-item" onclick="openAdvisorsPanel()">👨‍💼 Danışmanlar</div>
          <div class="user-dropdown-item danger" onclick="handleLogout()">🚪 Çıkış Yap</div>
        </div>
      </div>
      <button type="button" class="btn-settings-gear" onclick="openSettings()" title="Tema Ayarları">⚙️</button>
        <button class="btn-secondary" type="button" onclick="openBackupModal()" title="Yedekleme Merkezi" style="display:flex">💾 Yedekleme</button>
        <input type="file" id="backupRestoreInput" accept=".json" onchange="handleBackupRestore(this.files[0])" style="display:none">
        <button class="btn-secondary" id="importBtn" onclick="showImportModal()" title="Excel'den Veri Aktar" style="display:none">📥 Excel İçe Aktar</button>
        <button class="btn-primary" id="addBtn" onclick="handleAddBtn()">+ Ekle</button>
      </div>
    </div>

    <!-- CONTENT -->
    <div class="content">

      <!-- DASHBOARD -->
      <div class="page active" id="page-dashboard">
        <div class="stats-grid" id="dashboardStats"></div>
        <div class="dashboard-grid">
          <div class="card">
            <div class="card-header">
              <div class="card-title">📅 Bugünkü Takipler</div>
              <button class="btn-secondary" style="font-size:12px;padding:5px 12px" onclick="navigate('followup')">Tümünü Gör</button>
            </div>
            <div class="card-body" id="dashFollowups"></div>
          </div>
          <div class="card">
            <div class="card-header">
              <div class="card-title">📊 Aylık Gelir</div>
            </div>
            <div class="card-body">
              <div class="mini-chart" id="miniChart"></div>
            </div>
          </div>
          <div class="card full">
            <div class="card-header">
              <div class="card-title">🏠 Son İlanlar</div>
              <button class="btn-secondary" style="font-size:12px;padding:5px 12px" onclick="navigate('properties')">Tümünü Gör</button>
            </div>
            <div class="card-body" id="recentProperties"></div>
          </div>
          <div class="card">
            <div class="card-header">
              <div class="card-title">📈 Müşteri Kaynakları</div>
            </div>
            <div class="card-body" id="leadSourceChart"></div>
          </div>
          <div class="card full">
            <div class="card-header">
              <div class="card-title">⚠️ Kira Kontrat Hatırlatmaları & Yaklaşan Uyarılar</div>
              <button class="btn-secondary" style="font-size:12px;padding:5px 12px" onclick="navigate('alerts')">Tümünü Gör</button>
            </div>
            <div class="card-body">
              <div class="alert-grid" id="dashAlerts"></div>
            </div>
          </div>
          <div class="card">
            <div class="card-header">
              <div class="card-title">🔑 Son Gösterimler</div>
              <button class="btn-secondary" style="font-size:12px;padding:5px 12px" onclick="navigate('showings')">Tümünü Gör</button>
            </div>
            <div class="card-body" id="recentShowings"></div>
          </div>
        </div>
      </div>


      <!-- ALERTS -->
      <div class="page" id="page-alerts">
        <!-- Unified tab bar -->
        <div class="tabs" id="alertsTabs" style="margin-bottom:20px">
          <button class="tab active" onclick="switchAlertsTab('all',this)">🔔 Tümü</button>
          <button class="tab" onclick="switchAlertsTab('contract',this)">📄 Kontrat</button>
          <button class="tab" onclick="switchAlertsTab('bday',this)">🎂 Doğum Günleri</button>
          <button class="tab" onclick="switchAlertsTab('authorization',this)">📑 Yetki Belgesi</button>
        </div>
        <div id="alertsUnified"></div>
      </div>

      <!-- FOLLOW-UPS -->
      <div class="page" id="page-followup">
        <div id="followupContent"></div>
      </div>

      <!-- CLIENTS -->
      <div class="page" id="page-clients">
        <div class="table-wrap">
          <div class="table-filters">
            <input type="text" class="search-input" placeholder="🔍 Müşteri ara…" oninput="filterTable('clients', this.value)" id="clientSearch">
            <select class="filter-select" onchange="filterClientStatus(this.value)">
              <option value="">Tüm Durumlar</option>
              <option value="new">Yeni</option><option value="contacted">İletişim Kuruldu</option><option value="property shown">İlan Gösterildi</option>
              <option value="negotiation">Müzakere</option><option value="closed">Kapandı</option>
            </select>
            <select class="filter-select" onchange="filterClientDemand(this.value)">
              <option value="">Tüm Talepler</option>
              <option value="buy">Satın Al</option><option value="rent">Kira</option>
            </select>
            <select class="filter-select" id="clientSortSelect" onchange="setClientSort(this.value)">
              <option value="date_desc">En Yeni Önce</option>
              <option value="date_asc">En Eski Önce</option>
              <option value="name_asc">A → Z (İsim)</option>
              <option value="name_desc">Z → A (İsim)</option>
              <option value="meeting_desc">Son Görüşme (Yeni)</option>
              <option value="meeting_asc">Son Görüşme (Eski)</option>
              <option value="score_desc">Puan (Yüksek)</option>
              <option value="budget_desc">Bütçe (Yüksek)</option>
            </select>
            <button type="button" id="clientViewTable" class="btn-secondary" style="padding:6px 10px;font-size:12px" onclick="setClientView('table')" title="Tablo Görünümü">☰</button>
            <button type="button" id="clientViewCard" class="btn-secondary" style="padding:6px 10px;font-size:12px" onclick="setClientView('card')" title="Kart Görünümü">⊞</button>
          </div>
          <div style="overflow-x:auto">
            <div class="bulk-bar" id="bulk-bar-clients">
  <span class="bulk-count" id="bulk-count-clients">0 kayıt seçili</span>
  <div class="bulk-actions">
    <button type="button" class="bulk-btn" onclick="selectAll('clients')">☑ Tümünü Seç</button>
    
    <button type="button" class="bulk-btn" onclick="bulkExportCSV('clients')">📥 CSV</button>
    <button type="button" class="bulk-btn danger" onclick="bulkDelete('clients')">🗑 Seçilenleri Sil</button>
  </div>
  <button type="button" class="bulk-deselect" onclick="deselectAll('clients')">✕ Seçimi Kaldır</button>
</div>
            <table>
              <thead><tr>
                <th class="th-check"><input type="checkbox" id="hdr-check-clients" class="row-check" onchange="this.checked?selectAll('clients'):deselectAll('clients')"></th>
                <th>Ad Soyad</th><th>Telefon</th><th>Talep</th><th>Lokasyon</th><th>Bütçe</th>
                <th>Oda</th><th>m²</th><th>Kaynak</th><th>Durum</th><th>Doğum Günü</th><th>Puan</th><th>İşlemler</th>
              </tr></thead>
              <tbody id="clientsTable"></tbody>
            </table>
          </div>
        </div>
        <div class="owners-grid" id="clientsGrid" style="display:none"></div>
      </div>

      <!-- PROPERTIES -->
      <div class="page" id="page-properties">
        <div class="table-wrap">
          <div class="table-filters">
            <input type="text" class="search-input" placeholder="🔍 İlan ara…" oninput="filterTable('properties', this.value)">
            <select class="filter-select" onchange="filterPropStatus(this.value)">
              <option value="">Tüm Durumlar</option>
              <option value="active">Aktif</option><option value="sold">Satıldı</option><option value="rented">Kiralandı</option>
            </select>
            <select class="filter-select" onchange="filterPropType(this.value)">
              <option value="">Tüm Tipler</option>
              <option value="apartment">Daire</option><option value="villa">Villa</option><option value="land">Arsa</option><option value="commercial">Ticari</option><option value="A1">A1</option><option value="A2">A2</option><option value="A3">A3</option><option value="A4">A4</option><option value="B1">B1</option><option value="B2">B2</option><option value="B3">B3</option><option value="B4">B4</option><option value="G1">G1</option><option value="G2">G2</option><option value="ara-blok">Ara Blok</option><option value="GD1">GD1</option><option value="GD2">GD2</option><option value="GD3">GD3</option><option value="is-hani">İş Hanı Bloğu</option><option value="carsi">Çarşı Bloğu</option>
            </select>
          </div>
          <div style="overflow-x:auto">
<div class="bulk-bar" id="bulk-bar-properties">
  <span class="bulk-count" id="bulk-count-properties">0 kayıt seçili</span>
  <div class="bulk-actions">
    <button type="button" class="bulk-btn" onclick="selectAll('properties')">☑ Tümünü Seç</button>
    
    <button type="button" class="bulk-btn" onclick="bulkExportCSV('properties')">📥 CSV</button>
    <button type="button" class="bulk-btn danger" onclick="bulkDelete('properties')">🗑 Seçilenleri Sil</button>
  </div>
  <button type="button" class="bulk-deselect" onclick="deselectAll('properties')">✕ Seçimi Kaldır</button>
</div>
            <table>
              <thead><tr>
                <th class="th-check"><input type="checkbox" id="hdr-check-properties" class="row-check" onchange="this.checked?selectAll('properties'):deselectAll('properties')"></th>
                <th>Başlık</th><th>İlan Türü</th><th>Tip</th><th>Lokasyon</th>
                <th>m²</th><th>Oda</th><th>Fiyat</th><th>Danışman</th><th>Yetk. Bitiş</th><th>Durum</th><th>İşlemler</th>
              </tr></thead>
              <tbody id="propertiesTable"></tbody>
            </table>
          </div>
        </div>
      </div>


      <!-- TALEPLER -->
      <div class="page" id="page-demands">
        <div class="table-wrap">
          <div class="table-filters">
            <input type="text" class="search-input" placeholder="🔍 Talep ara…" oninput="filterDemands(this.value)" id="demandSearch">
            <select class="filter-select" onchange="filterDemandType(this.value)">
              <option value="">Tüm Talepler</option>
              <option value="buy">Satın Almak</option>
              <option value="rent">Kiralamak</option>
            </select>
            <select class="filter-select" onchange="filterDemandStatus(this.value)">
              <option value="">Tüm Durumlar</option>
              <option value="open">Açık</option>
              <option value="matched">Eşleşme Var</option>
              <option value="closed">Kapatıldı</option>
            </select>
            <button type="button" class="btn-secondary" style="font-size:12px;padding:6px 12px" onclick="checkAllDemandMatches()" title="Tüm talepler için mevcut portföyle eşleştir">🔄 Eşleşmeleri Tara</button>
          </div>
          <div style="overflow-x:auto">
            <table>
              <thead><tr>
                <th>Müşteri</th><th>Telefon</th><th>Talep</th><th>Tip</th><th>Lokasyon</th>
                <th>Bütçe</th><th>Oda</th><th>m²</th><th>Durum</th><th>Eşleşme</th><th>İşlemler</th>
              </tr></thead>
              <tbody id="demandsTable"></tbody>
            </table>
          </div>
        </div>
      </div>

      <!-- SHOWINGS -->
      <div class="page" id="page-showings">
        <div class="table-wrap">
          <div class="table-filters">
            <input type="text" class="search-input" placeholder="🔍 Gösterim ara…" oninput="filterTable('showings', this.value)">
            <select class="filter-select" onchange="filterShowingResult(this.value)">
              <option value="">Tüm Sonuçlar</option>
              <option value="interested">İlgili</option><option value="thinking">Düşünüyor</option><option value="rejected">Reddetti</option>
            </select>
          </div>
          <div style="overflow-x:auto">
            <div class="bulk-bar" id="bulk-bar-showings">
  <span class="bulk-count" id="bulk-count-showings">0 kayıt seçili</span>
  <div class="bulk-actions">
    <button type="button" class="bulk-btn" onclick="selectAll('showings')">☑ Tümünü Seç</button>
    <button type="button" class="bulk-btn" onclick="bulkExportCSV('showings')">📥 CSV</button>
    <button type="button" class="bulk-btn danger" onclick="bulkDelete('showings')">🗑 Seçilenleri Sil</button>
  </div>
  <button type="button" class="bulk-deselect" onclick="deselectAll('showings')">✕ Seçimi Kaldır</button>
</div>
            <table>
              <thead><tr>
                <th class="th-check"><input type="checkbox" id="hdr-check-showings" class="row-check" onchange="this.checked?selectAll('showings'):deselectAll('showings')"></th><th>Müşteri</th><th>Telefon</th><th>Tarih</th><th>Mülk</th><th>Sonuç</th><th>Notlar</th><th>İşlemler</th>
              </tr></thead>
              <tbody id="showingsTable"></tbody>
            </table>
          </div>
        </div>
      </div>

      <!-- PIPELINE -->
      <div class="page" id="page-pipeline">
<div class="bulk-bar" id="bulk-bar-clients">
  <span class="bulk-count" id="bulk-count-clients">0 kayıt seçili</span>
  <div class="bulk-actions">
    <button type="button" class="bulk-btn" onclick="selectAll('clients')">☑ Tümünü Seç</button>
    
    <button type="button" class="bulk-btn" onclick="bulkExportCSV('clients')">📥 CSV</button>
    <button type="button" class="bulk-btn danger" onclick="bulkDelete('clients')">🗑 Seçilenleri Sil</button>
  </div>
  <button type="button" class="bulk-deselect" onclick="deselectAll('clients')">✕ Seçimi Kaldır</button>
</div>
        <div class="pipeline-board" id="pipelineBoard"></div>
      </div>

      <!-- TRANSACTIONS -->
      <div class="page" id="page-transactions">
        <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:16px;flex-wrap:wrap;gap:10px">
          <div style="font-family:var(--font-serif);font-size:16px;font-weight:600;color:var(--text)">İşlem Kayıtları</div>
        </div>
        <!-- Danışman özet kartları -->
        <div id="agentSummaryCards" style="display:grid;grid-template-columns:repeat(auto-fill,minmax(180px,1fr));gap:12px;margin-bottom:20px"></div>
        <div class="table-wrap">
          <div class="table-filters">
            <input type="text" class="search-input" placeholder="🔍 İşlem ara…" oninput="filterTable('transactions', this.value)">
            <select class="filter-select" onchange="filterTxType(this.value)">
              <option value="">Tüm Tipler</option>
              <option value="sale">Satış</option><option value="rental">Kiralık</option>
            </select>
            <select class="filter-select" id="txAgentFilter" onchange="filterTxAgent(this.value)">
              <option value="">Tüm Danışmanlar</option>
            </select>
          </div>
          <div style="overflow-x:auto">
            <table>
              <thead><tr>
                <th>Tarih</th><th>Tip</th><th>İlan</th><th>İlan Fiyatı</th><th>Danışman</th><th>Müşteri</th><th>Telefon</th><th>Komisyon</th><th>İşlemler</th>
              </tr></thead>
              <tbody id="transactionsTable"></tbody>
            </table>
          </div>
        </div>
      </div>

      <!-- PERFORMANCE PAGE -->
      <div class="page" id="page-performance">
        <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:20px;flex-wrap:wrap;gap:10px">
          <div>
            <div style="font-family:var(--font-serif);font-size:22px;font-weight:700;color:var(--text)">Danışman Performansı</div>
            <div style="font-size:13px;color:var(--text3);margin-top:3px">İşlem ve komisyon karşılaştırması</div>
          </div>
          <div class="perf-period-tabs" id="perfPagePeriodTabs">
            <button class="perf-period-tab active" onclick="setPerfPagePeriod('all',this)">Tümü</button>
            <button class="perf-period-tab" onclick="setPerfPagePeriod('month',this)">Bu Ay</button>
            <button class="perf-period-tab" onclick="setPerfPagePeriod('quarter',this)">3 Ay</button>
            <button class="perf-period-tab" onclick="setPerfPagePeriod('year',this)">Bu Yıl</button>
          </div>
        </div>
        <div id="perfPageContent"></div>
      </div>

      <!-- ACCOUNTING -->
      <div class="page" id="page-accounting">
        <!-- Report Tabs -->
        <div style="display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:12px;margin-bottom:20px">
          <div class="acc-report-tabs">
            <button type="button" class="acc-report-tab active" onclick="switchAccTab('monthly',this)">📅 Aylık</button>
            <button type="button" class="acc-report-tab" onclick="switchAccTab('yearly',this)">📆 Yıllık</button>
            <button type="button" class="acc-report-tab" onclick="switchAccTab('all',this)">📋 Tüm Kayıtlar</button>
          </div>
          <div class="acc-period-nav" id="accPeriodNav">
            <button type="button" class="acc-period-btn" onclick="accPeriodShift(-1)">‹</button>
            <div class="acc-period-label" id="accPeriodLabel">—</div>
            <button type="button" class="acc-period-btn" onclick="accPeriodShift(1)">›</button>
            <button type="button" class="acc-period-btn today-btn" onclick="accGoToday()">Bugün</button>
          </div>
        </div>

        <!-- Summary cards -->
        <div class="acc-summary-grid" id="accountingSummary"></div>

        <!-- Bar chart (monthly/yearly view) -->
        <div class="acc-chart-wrap" id="accChartWrap" style="display:none">
          <div class="acc-chart-title">
            <span id="accChartTitle">Aylık Dağılım</span>
          </div>
          <div class="acc-bar-chart" id="accBarChart"></div>
          <div class="acc-bar-legend">
            <span><span class="acc-legend-dot" style="background:var(--green)"></span>Gelir</span>
            <span><span class="acc-legend-dot" style="background:var(--red)"></span>Gider</span>
          </div>
        </div>

        <!-- Category breakdown (monthly/yearly view) -->
        <div class="acc-category-grid" id="accCategoryGrid" style="display:none"></div>

        <!-- Filters + Table -->
        <div class="table-wrap">
          <div class="table-filters">
            <input type="text" class="search-input" placeholder="🔍 Kayıt ara…" oninput="filterTable('accounting', this.value)">
            <select class="filter-select" onchange="filterAccType(this.value)">
              <option value="">Tümü</option>
              <option value="income">Gelir</option><option value="expense">Gider</option>
            </select>
            <button type="button" class="btn-secondary" onclick="exportAccountingCSV()" style="font-size:12px;padding:6px 12px">📥 CSV</button>
            <button type="button" class="btn-secondary" onclick="exportAccountingXLSX()" style="font-size:12px;padding:6px 12px">📊 Excel</button>
          </div>
          <div style="overflow-x:auto">
            <table>
              <thead><tr>
                <th>Tarih</th><th>Tip</th><th>Açıklama</th><th>Danışman</th><th>Tutar</th><th>İşlemler</th>
              </tr></thead>
              <tbody id="accountingTable"></tbody>
            </table>
          </div>
        </div>
      </div>

<!-- CONTRACTS -->
      <div class="page" id="page-contracts">
        <div class="table-filters" style="background:var(--surface);border:1px solid var(--border);border-radius:var(--radius);margin-bottom:20px;border-bottom:none;border-radius:var(--radius) var(--radius) 0 0">
          <input type="text" class="search-input" placeholder="🔍 Kontrat ara…" oninput="filterContracts(this.value)">
          <select class="filter-select" onchange="filterContractStatus(this.value)">
            <option value="">Tüm Durumlar</option>
            <option value="active">Aktif</option>
            <option value="expiring">Yakında Bitiyor</option>
            <option value="expired">Süresi Dolmuş</option>
            <option value="renewed">Kontrat Yenilendi</option>
            <option value="vacated">Kiracı Çıktı</option>
          </select>
        </div>
        <div class="contract-grid" id="contractsGrid"></div>
      </div>


      <!-- OWNERS -->
      <div class="page" id="page-owners">
        <!-- Tab Navigation -->
        <div style="display:flex;gap:8px;margin-bottom:16px;border-bottom:1px solid var(--border);padding-bottom:8px">
          <button type="button" id="ownersTabBtn" class="btn-secondary active" style="flex:1;padding:10px 16px;font-size:13px;font-weight:600" onclick="switchOwnersTab('owners')">👤 Mülk Sahipleri</button>
          <button type="button" id="tapularTabBtn" class="btn-secondary" style="flex:1;padding:10px 16px;font-size:13px;font-weight:600" onclick="switchOwnersTab('tapular')">📜 Tapular</button>
        </div>

        <!-- Mülk Sahipleri Tab Content -->
        <div id="ownersTabContent">
          <div class="table-filters" style="background:var(--surface);border:1px solid var(--border);border-radius:var(--radius) var(--radius) 0 0;margin-bottom:0;border-bottom:1px solid var(--border)">
            <input type="text" class="search-input" placeholder="🔍 Mülk sahibi ara…" oninput="filterOwners(this.value)">
          </div>
          <div style="background:var(--surface);border:1px solid var(--border);border-top:none;border-radius:0 0 var(--radius) var(--radius);padding:20px;margin-bottom:20px" id="ownersStatsBar"></div>
          <div class="bulk-bar" id="bulk-bar-owners">
            <span class="bulk-count" id="bulk-count-owners">0 kayıt seçili</span>
            <div class="bulk-actions">
              <button type="button" class="bulk-btn" onclick="selectAll('owners')">☑ Tümünü Seç</button>
              <button type="button" class="bulk-btn" onclick="bulkExportCSV('owners')">📥 CSV</button>
              <button type="button" class="bulk-btn danger" onclick="bulkDelete('owners')">🗑 Seçilenleri Sil</button>
            </div>
            <button type="button" class="bulk-deselect" onclick="deselectAll('owners')">✕ Seçimi Kaldır</button>
          </div>
          <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:12px;gap:8px;flex-wrap:wrap">
            <div style="display:flex;align-items:center;gap:6px">
              <span style="font-size:11px;color:var(--text3);font-weight:600">Sırala:</span>
              <select class="filter-select" id="ownersSortSelect" onchange="setOwnerSort(this.value)" style="font-size:11px;padding:5px 10px">
                <option value="name_asc">A → Z (İsim)</option>
                <option value="name_desc">Z → A (İsim)</option>
                <option value="block_asc">Blok A → Z</option>
                <option value="block_desc">Blok Z → A</option>
                <option value="door_asc">Kapı No (Artan)</option>
                <option value="door_desc">Kapı No (Azalan)</option>
                <option value="date_desc">En Yeni Önce</option>
                <option value="date_asc">En Eski Önce</option>
              </select>
            </div>
            <div style="display:flex;gap:8px">
              <button type="button" id="ownersViewGrid" class="btn-secondary" style="padding:6px 10px;font-size:12px" onclick="setOwnersView('grid')" title="Kart Görünümü">⊞</button>
              <button type="button" id="ownersViewList" class="btn-secondary" style="padding:6px 10px;font-size:12px" onclick="setOwnersView('list')" title="Liste Görünümü">☰</button>
            </div>
          </div>
          <div class="owners-grid" id="ownersGrid"></div>
          <div style="overflow-x:auto;display:none" id="ownersList">
            <table>
              <thead><tr>
                <th class="th-check"><input type="checkbox" id="hdr-check-owners-list" class="row-check" onchange="this.checked?selectAll('owners'):deselectAll('owners')"></th>
                <th>Ad Soyad</th><th>Blok</th><th>Kapı No</th><th>Adres</th><th>Telefon</th><th>Doğum Tarihi</th><th>İşlemler</th>
              </tr></thead>
              <tbody id="ownersListBody"></tbody>
            </table>
          </div>
        </div>

        <!-- Tapular Tab Content -->
        <div id="tapularTabContent" style="display:none">
          <div class="table-filters" style="background:var(--surface);border:1px solid var(--border);border-radius:var(--radius) var(--radius) 0 0;margin-bottom:0;border-bottom:1px solid var(--border);display:flex;gap:10px;flex-wrap:wrap;align-items:center">
            <input type="text" class="search-input" id="tapuSearchInput" placeholder="🔍 Tapu ara (isim, blok, kapı no)…" oninput="filterTapular(this.value)" style="flex:1;min-width:200px">
            <select class="filter-select" id="tapuBlockFilter" onchange="filterTapularByBlock(this.value)" style="min-width:120px">
              <option value="">Tüm Bloklar</option>
              <option value="A1">A1</option>
              <option value="A2">A2</option>
              <option value="A3">A3</option>
              <option value="A4">A4</option>
              <option value="B1">B1</option>
              <option value="B2">B2</option>
              <option value="B3">B3</option>
              <option value="B4">B4</option>
              <option value="G1">G1</option>
              <option value="G2">G2</option>
            </select>
          </div>
          <div style="background:var(--surface);border:1px solid var(--border);border-top:none;border-radius:0 0 var(--radius) var(--radius);padding:20px;margin-bottom:20px" id="tapularStatsBar"></div>
          <div class="owners-grid" id="tapularGrid"></div>
          <div id="tapularEmpty" style="display:none;text-align:center;padding:40px;color:var(--text3)">
            <div style="font-size:48px;margin-bottom:16px">📜</div>
            <div style="font-size:16px;font-weight:600;margin-bottom:8px">Henüz tapu kaydı yok</div>
            <div style="font-size:13px">Mülk sahiplerine tapu fotoğrafları ekleyerek burada görüntüleyebilirsiniz.</div>
          </div>
        </div>
      </div>

      <!-- FSBO ARAMA DEFTERİ PAGE -->
      <div class="page" id="page-fsbo">
        <div class="section-header">
          <div>
            <div class="section-title">📞 FSBO Arama Defteri</div>
            <div class="section-sub">Mülk sahibi veya müşteri numaralarını adrese göre bulun, görüşmelerinizi kaydedin</div>
          </div>
        </div>
        <!-- Adres / kişi arama kutusu -->
        <div class="card" style="margin-bottom:20px">
          <div class="card-header">
            <div class="card-title">🔍 Kişi / Adres Ara</div>
          </div>
          <div class="card-body">
            <div style="display:flex;gap:12px;flex-wrap:wrap;align-items:flex-end">
              <div class="form-group" style="flex:1;min-width:140px">
                <label>Blok</label>
                <select id="fsboBlockSearch" onchange="fsboLookup()">
                  <option value="">— Tümü —</option>
                  <option value="A1">A1</option><option value="A2">A2</option><option value="A3">A3</option><option value="A4">A4</option>
                  <option value="B1">B1</option><option value="B2">B2</option><option value="B3">B3</option><option value="B4">B4</option>
                  <option value="G1">G1</option><option value="G2">G2</option><option value="GD1">GD1</option><option value="GD2">GD2</option><option value="GD3">GD3</option>
                  <option value="ara-blok">Ara Blok</option><option value="is-hani">İş Hanı</option><option value="carsi">Çarşı</option>
                </select>
              </div>
              <div class="form-group" style="flex:1;min-width:120px">
                <label>Kapı No</label>
                <input type="text" id="fsboDoorSearch" placeholder="örn. 12" oninput="fsboLookup()">
              </div>
              <div class="form-group" style="flex:2;min-width:200px">
                <label>İsim / Telefon</label>
                <input type="text" id="fsboNameSearch" placeholder="Ad soyad veya telefon numarası…" oninput="fsboLookup()">
              </div>
            </div>
            <div id="fsboLookupResult" style="margin-top:16px"></div>
          </div>
        </div>
        <!-- Kayıtlı aramalar -->
        <div class="section-header" style="margin-top:8px">
          <div class="section-title" style="font-size:15px">📋 Arama Kayıtları</div>
          <input type="text" class="search-input" placeholder="Kayıt ara…" oninput="renderFSBOLogs(this.value)" style="width:200px">
        </div>
        <div id="fsboLogsContainer"></div>
      </div>

</div>

    </div>
  </div>
</div>


<!-- PERFORMANCE CHART MODAL -->
<div class="perf-modal-overlay" id="perfModalOverlay" onclick="if(event.target===this)closePerfModal()">
  <div class="perf-modal">
    <div class="perf-header">
      <div>
        <div class="perf-title">📊 Danışman Performansı</div>
        <div style="font-size:12px;color:var(--text3);margin-top:3px">İşlem ve komisyon karşılaştırması</div>
      </div>
      <button class="perf-close" onclick="closePerfModal()">✕</button>
    </div>
    <div class="perf-body">
      <div class="perf-period-tabs" id="perfPeriodTabs">
        <button class="perf-period-tab active" onclick="setPerfPeriod('all',this)">Tümü</button>
        <button class="perf-period-tab" onclick="setPerfPeriod('month',this)">Bu Ay</button>
        <button class="perf-period-tab" onclick="setPerfPeriod('quarter',this)">3 Ay</button>
        <button class="perf-period-tab" onclick="setPerfPeriod('year',this)">Bu Yıl</button>
      </div>
      <div id="perfChartContent"></div>
    </div>
  </div>
</div>

<!-- SETTINGS PANEL -->
<div class="settings-overlay" id="settingsOverlay"></div>
<div class="settings-panel" id="settingsPanel">
  <div class="settings-header">
    <div class="settings-title">⚙️ Tema Ayarları</div>
    <button class="settings-close" onclick="closeSettings()">✕</button>
  </div>
  <div class="settings-body" id="settingsBody">
    <!-- Rendered by JS -->
  </div>
  <div class="settings-footer">
    <button class="btn-settings-reset" onclick="resetSettings()">↺ Sıfırla</button>
    <button class="btn-settings-save" onclick="saveSettings()">💾 Kaydet</button>
  </div>
</div>

<!-- MODALS -->
<div class="modal-overlay" id="modalOverlay">
  <div class="modal">
    <div class="modal-header">
      <div class="modal-title" id="modalTitle">Add</div>
      <button class="modal-close" onclick="closeModal()">✕</button>
    </div>
    <div class="modal-body" id="modalBody"></div>
  </div>
</div>


<!-- IMPORT MODAL -->
<div class="modal-overlay" id="importModalOverlay">
  <div class="modal modal-wide">
    <div class="modal-header">
      <div class="modal-title" id="importModalTitle">📥 Excel'den Müşteri Aktar</div>
      <button class="modal-close" onclick="closeImportModal()">✕</button>
    </div>
    <div class="modal-body" id="importModalBody"></div>
  </div>
</div>


<!-- PROPERTY DETAIL DRAWER -->
<div class="detail-overlay" id="detailOverlay">
  <div class="detail-drawer" id="detailDrawer">
    <div class="drawer-header">
      <div class="drawer-title" id="drawerTitle">İlan Detayı</div>
      <button class="drawer-close" onclick="closeDetailDrawer()">✕</button>
    </div>
    <div class="drawer-body" id="drawerBody"></div>
  </div>
</div>

  <!-- Arka plan tıklaması kapat -->
  <div onclick="closeFilePreview()" style="position:absolute;inset:0;z-index:-1"></div>
</div>

<!-- TOAST -->
<div class="toast-container" id="toastContainer"></div>
</div><!-- /appRoot -->

<!-- DOSYA ÖNİZLEME OVERLAY — appRoot dışında, position:fixed doğru çalışsın -->
<div id="filePreviewOverlay" style="
  display:none; position:fixed; inset:0; z-index:99999;
  background:rgba(0,0,0,0.94);
  flex-direction:column; align-items:center; justify-content:center;
">
  <!-- Toolbar -->
  <div style="
    position:absolute; top:0; left:0; right:0;
    display:flex; align-items:center; gap:12px;
    padding:14px 20px;
    background:rgba(0,0,0,0.55);
    border-bottom:1px solid rgba(255,255,255,0.08);
    z-index:2;
  ">
    <span id="fpFileName" style="flex:1;font-size:13px;color:rgba(255,255,255,0.8);white-space:nowrap;overflow:hidden;text-overflow:ellipsis"></span>
    <button id="fpNewTabBtn" onclick="fpOpenNewTab()" style="
      background:rgba(255,255,255,0.12); color:#fff; border:1px solid rgba(255,255,255,0.2);
      border-radius:6px; padding:6px 14px; font-size:12px; font-weight:600; cursor:pointer;
      font-family:inherit; white-space:nowrap; display:none;
    ">↗ Yeni Sekmede Aç</button>
    <button onclick="fpDownload()" style="
      background:#c9a84c; color:#000; border:none; border-radius:6px;
      padding:6px 16px; font-size:12px; font-weight:700; cursor:pointer;
      font-family:inherit; white-space:nowrap;
    ">⬇ İndir</button>
    <button onclick="closeFilePreview()" style="
      background:rgba(255,255,255,0.12); color:#fff; border:1px solid rgba(255,255,255,0.2);
      width:36px; height:36px; border-radius:50%; font-size:18px; line-height:1;
      cursor:pointer; display:flex; align-items:center; justify-content:center; flex-shrink:0;
    ">✕</button>
  </div>

  <!-- Resim görüntüleyici (canvas + img çift katman) -->
  <div id="fpImgWrap" style="display:none; margin-top:60px; text-align:center;">
    <canvas id="fpCanvas" onclick="event.stopPropagation()" style="
      display:none; max-width:90vw; max-height:calc(90vh - 72px);
      border-radius:6px; box-shadow:0 8px 48px rgba(0,0,0,0.8);
    "></canvas>
    <img id="fpImg" src="" alt="" onclick="event.stopPropagation()" style="
      display:none; max-width:90vw; max-height:calc(90vh - 72px);
      object-fit:contain; border-radius:6px;
      box-shadow:0 8px 48px rgba(0,0,0,0.8);
    ">
  </div>

  <!-- PDF görüntüleyici: PDF.js ile canvas render (file:// dahil her ortam) -->
  <div id="fpPdfWrap" style="
    display:none; width:92vw; height:calc(90vh - 60px); margin-top:60px;
    border-radius:8px; overflow:hidden; background:#525659; position:relative;
  ">
    <!-- Sayfa navigasyon toolbar -->
    <div id="fpPdfToolbar" style="
      position:absolute; bottom:0; left:0; right:0; z-index:3;
      background:rgba(0,0,0,0.7); display:flex; align-items:center;
      justify-content:center; gap:16px; padding:8px 16px;
    ">
      <button onclick="fpPdfPrev()" style="background:rgba(255,255,255,0.15);color:#fff;border:none;border-radius:6px;padding:5px 14px;cursor:pointer;font-size:13px">◀ Önceki</button>
      <span id="fpPdfPageInfo" style="color:#fff;font-size:12px;min-width:80px;text-align:center">1 / 1</span>
      <button onclick="fpPdfNext()" style="background:rgba(255,255,255,0.15);color:#fff;border:none;border-radius:6px;padding:5px 14px;cursor:pointer;font-size:13px">Sonraki ▶</button>
    </div>
    <!-- Canvas scroll wrap -->
    <div id="fpPdfScrollWrap" style="width:100%;height:100%;overflow-y:auto;overflow-x:auto;display:flex;justify-content:center;padding:12px 0 44px;">
      <canvas id="fpPdfCanvas" style="display:block;border-radius:4px;box-shadow:0 2px 16px rgba(0,0,0,0.5)"></canvas>
    </div>
    <!-- Yükleniyor göstergesi -->
    <div id="fpPdfLoading" style="position:absolute;inset:0;display:flex;align-items:center;justify-content:center;background:#525659;z-index:2">
      <div style="color:#fff;font-size:14px;text-align:center">
        <div style="font-size:32px;margin-bottom:12px">⏳</div>
        PDF yükleniyor…
      </div>
    </div>
  </div>

  <!-- Genel / desteklenmeyen dosya -->
  <div id="fpGeneric" style="
    display:none; text-align:center; color:#fff; margin-top:60px; padding:40px;
  ">
    <div id="fpGenericIcon" style="font-size:72px;margin-bottom:16px">📄</div>
    <div id="fpGenericName" style="font-size:15px;font-weight:600;margin-bottom:8px;color:#eee"></div>
    <div id="fpGenericDesc" style="font-size:13px;color:#aaa;margin-bottom:28px">Bu dosya türü tarayıcıda görüntülenemiyor.</div>
    <button onclick="fpDownload()" style="
      background:#c9a84c; color:#000; border:none; border-radius:8px;
      padding:12px 28px; font-size:14px; font-weight:700; cursor:pointer; font-family:inherit;
    ">⬇ Dosyayı İndir</button>
  </div>

  <!-- Arka plan tıkla → kapat -->
  <div onclick="closeFilePreview()" style="position:absolute;inset:0;z-index:-1"></div>
</div>

<script>const APP_TEXTS_DEFAULT = {
  // ─── Sayfa Başlıkları ───────────────────────────────
  'page.dashboard':     'Gösterge Paneli',
  'page.followup':      'Takipler',
  'page.clients':       'Müşteriler & Adaylar',
  'page.properties':    'Portföy',
  'page.showings':      'Tur Gösterimleri',
  'page.pipeline':      'Satış Hunisi',
  'page.transactions':  'İşlemler',
  'page.accounting':    'Muhasebe',
  'page.alerts':        'Hatırlatıcılar',
  'page.contracts':     'Kira Kontratları',
  'page.owners':        'Mülk Sahipleri',

  // ─── Ekle Butonları ─────────────────────────────────
  'btn.add.clients':      '+ Müşteri Ekle',
  'btn.add.properties':   '+ İlan Ekle',
  'btn.add.showings':     '+ Gösterim Ekle',
  'btn.add.transactions': '+ İşlem Ekle',
  'btn.add.accounting':   '+ Kayıt Ekle',
  'btn.add.dashboard':    '+ Hızlı Ekle',
  'btn.add.contracts':    '+ Kontrat Ekle',
  'btn.add.owners':       '+ Mülk Sahibi Ekle',

  // ─── Tablo Başlıkları (Müşteriler) ──────────────────
  'col.name':           'Ad Soyad',
  'col.phone':          'Telefon',
  'col.demand':         'Talep',
  'col.location':       'Lokasyon',
  'col.budget':         'Bütçe',
  'col.rooms':          'Oda',
  'col.source':         'Kaynak',
  'col.status':         'Durum',
  'col.birthday':       'Doğum Günü',
  'col.score':          'Puan',
  'col.actions':        'İşlemler',
  'col.date':           'Tarih',
  'col.type':           'Tip',
  'col.property':       'İlan',
  'col.client':         'Müşteri',
  'col.commission':     'Komisyon',
  'col.amount':         'Tutar',
  'col.description':    'Açıklama',
  'col.agent':          'Danışman',
  'col.price':          'Fiyat',
  'col.sqm':            'M²',
  'col.title':          'Başlık',

  // ─── Modüllerin Tekil İsimleri ───────────────────────
  'entity.client':      'Müşteri',
  'entity.property':    'İlan',
  'entity.showing':     'Gösterim',
  'entity.transaction': 'İşlem',
  'entity.contract':    'Kontrat',
  'entity.owner':       'Mülk Sahibi',

  // ─── Form Etiketleri ─────────────────────────────────
  'form.name':            'Ad Soyad',
  'form.phone':           'Telefon',
  'form.demand':          'Talep Türü',
  'form.location':        'Tercih Edilen Lokasyon',
  'form.budget':          'Bütçe (₺)',
  'form.rooms':           'Oda Sayısı',
  'form.source':          'Müşteri Kaynağı',
  'form.status':          'Durum',
  'form.birthday':        'Doğum Tarihi',
  'form.notes':           'Notlar',
  'form.title':           'İlan Başlığı',
  'form.prop_type':       'Gayrimenkul Tipi',
  'form.listing_type':    'İlan Türü',
  'form.sqm':             'Metrekare',
  'form.price':           'Fiyat (₺)',
  'form.owner_name':      'Mal Sahibi Adı',
  'form.owner_phone':     'Mal Sahibi Telefonu',
  'form.owner_birthday':  'Mal Sahibi Doğum Tarihi',
  'form.contract_end':    'Yetkilendirme Bitiş Tarihi',
  'form.agent':           'Sorumlu Danışman',
  'form.rent_amount':     'Kira Tutarı (₺)',
  'form.deposit':         'Depozito (₺)',
  'form.start_date':      'Kontrat Başlangıç Tarihi',
  'form.end_date':        'Kontrat Bitiş Tarihi',
  'form.tenant_name':     'Kiracı Adı',
  'form.tenant_phone':    'Kiracı Telefonu',
  'form.door_number':     'Kapı No',

  // ─── Durum Etiketleri ────────────────────────────────
  'status.new':            'Yeni',
  'status.contacted':      'İletişim Kuruldu',
  'status.shown':          'İlan Gösterildi',
  'status.negotiation':    'Müzakere',
  'status.closed':         'Kapandı',
  'status.active':         'Aktif',
  'status.sold':           'Satıldı',
  'status.rented':         'Kiralandı',
  'status.vacated':        'Kiracı Çıktı',
  'status.renewed':        'Yenilendi',

  // ─── Bölüm Başlıkları ────────────────────────────────
  'nav.section.overview':  'Genel Bakış',
  'nav.section.modules':   'Ana Modüller',
  'nav.section.finance':   'Finans',

  // ─── Dashboard İstatistik Kartları ───────────────────
  'stat.clients':          'Toplam Müşteri',
  'stat.listings':         'Aktif İlanlar',
  'stat.showings':         'Toplam Gösterim',
  'stat.contracts':        'Aktif Kontrat',
  'stat.monthly_income':   'Bu Ay Gelir',
  'stat.monthly_expense':  'Bu Ay Gider',
  'stat.net_balance':      'Bu Ay Net Bakiye',

  // ─── Boş Durum Mesajları ─────────────────────────────
  'empty.clients':         'Müşteri bulunamadı. İlk müşteriyi ekleyin!',
  'empty.properties':      'İlan bulunamadı.',
  'empty.showings':        'Henüz gösterim kaydı yok.',
  'empty.transactions':    'Henüz işlem yok.',
  'empty.accounting':      'Henüz muhasebe kaydı yok.',
  'empty.contracts':       'Henüz kira kontratı eklenmedi.',
  'empty.owners':          'Henüz mülk sahibi eklenmedi.',
  'empty.followup':        'Bugün takip yapılacak müşteri yok.',
  'empty.alerts':          'Hatırlatma bulunmuyor.',
  'empty.pipeline':        'Bu aşamada müşteri yok.',


  // ─── İlan Tipleri ────────────────────────────────────
  'type.apartment':  'Daire',
  'type.villa':      'Villa',
  'type.land':       'Arsa',
  'type.commercial': 'Ticari',
  'type.A1': 'A1', 'type.A2': 'A2', 'type.A3': 'A3', 'type.A4': 'A4',
  'type.B1': 'B1', 'type.B2': 'B2', 'type.B3': 'B3', 'type.B4': 'B4',
  'type.G1': 'G1', 'type.G2': 'G2',
  'type.ara-blok':  'Ara Blok',
  'type.GD1': 'GD1', 'type.GD2': 'GD2', 'type.GD3': 'GD3',
  'type.is-hani':   'İş Hanı Bloğu',
  'type.carsi':     'Çarşı Bloğu',

  // ─── İlan Türleri ─────────────────────────────────────
  'listing.sale':   'Satılık',
  'listing.rent':   'Kiralık',

  // ─── Müşteri Durumları ────────────────────────────────
  'client.status.new':            'Yeni',
  'client.status.contacted':      'İletişim Kuruldu',
  'client.status.property shown': 'İlan Gösterildi',
  'client.status.negotiation':    'Müzakere',
  'client.status.closed':         'Kapandı',

  // ─── Gösterim Sonuçları ───────────────────────────────
  'showing.interested': 'İlgili',
  'showing.thinking':   'Düşünüyor',
  'showing.rejected':   'Reddetti',

  // ─── Talep Türleri ────────────────────────────────────
  'demand.buy':  'Satın Almak İstiyor',
  'demand.rent': 'Kiralamak İstiyor',

  // ─── Kaynak Etiketleri ────────────────────────────────
  'source.Sahibinden': 'Sahibinden',
  'source.Instagram':  'Instagram',
  'source.referral':   'Tavsiye',
  'source.signboard':  'Tabela',
  'source.other':      'Diğer',

  // ─── Genel UI ────────────────────────────────────────
  'ui.save':               'Kaydet',
  'ui.update':             'Güncelle',
  'ui.cancel':             'İptal',
  'ui.delete':             'Sil',
  'ui.edit':               'Düzenle',
  'ui.add':                'Ekle',
  'ui.search':             'Ara…',
  'ui.all':                'Tümü',
  'ui.filter':             'Filtrele',
  'ui.import':             'Excel İçe Aktar',
  'ui.today':              'Bugün',
  'ui.upcoming':           'Yaklaşan',
  'ui.income':             'Gelir',
  'ui.expense':            'Gider',
  'ui.total':              'Toplam',
  'ui.monthly_total':      'Aylık Toplam',
  'ui.ok':                 'Tamam',
  'ui.back':               'Geri',

  // ─── İlan Durumu Etiketleri ──────────────────────────────
  'prop.status.active':  'Aktif',
  'prop.status.sold':    'Satıldı',
  'prop.status.rented':  'Kiralandı',

  // ─── Gösterim Sonuçları ───────────────────────────────────
  'show.result.interested': 'İlgili',
  'show.result.thinking':   'Düşünüyor',
  'show.result.rejected':   'Reddetti',

  // ─── Müşteri Talep Türleri ────────────────────────────────
  'client.demand.buy':  'Satın Al',
  'client.demand.rent': 'Kiralık',

  // ─── Müşteri Durum Etiketleri ─────────────────────────────
  'client.status.new':            'Yeni',
  'client.status.contacted':      'İletişim Kuruldu',
  'client.status.property_shown': 'İlan Gösterildi',
  'client.status.negotiation':    'Takip Edilecek',
  'client.status.closed':         'Kapandı',

  // ─── Kontrat Durumu ───────────────────────────────────────
  'contract.status.active':   'Aktif',
  'contract.status.vacated':  'Kiracı Çıktı',
  'contract.status.renewed':  'Yenilendi',

  // ─── İşlem Türleri ────────────────────────────────────────
  'tx.type.sale':   'Satış',
  'tx.type.rental': 'Kiralık',

  // ─── Talep Durumu ─────────────────────────────────────────
  'demand.status.open':    'Açık',
  'demand.status.matched': 'Eşleşme Var',
  'demand.status.closed':  'Kapatıldı',

  // ─── Gelir/Gider ──────────────────────────────────────────
  'acc.type.income':  'Gelir',
  'acc.type.expense': 'Gider',

};


// ============ DATA STORE ============
function loadTextOverrides() {
  try { return JSON.parse(localStorage.getItem('ef_texts') || '{}'); }
  catch { return {}; }
}

var _textOverrides = {};
var APP_TEXTS = null; // lazy-loaded

// T() — safe text lookup, lazy-initializes APP_TEXTS
function T(key) {
  if (!APP_TEXTS) APP_TEXTS = (typeof APP_TEXTS_DEFAULT !== 'undefined') ? APP_TEXTS_DEFAULT : {};
  var ov = _textOverrides && _textOverrides[key];
  return (ov !== undefined && ov !== null) ? ov : (APP_TEXTS[key] || key);
}

function saveTextOverrides() {
  localStorage.setItem('ef_texts', JSON.stringify(_textOverrides));
}

function applyAllTexts() {
  // Re-render the current page to pick up new text values
  // and update any static DOM elements
  _textOverrides = loadTextOverrides(); // refresh

  // Update page title
  const titles = {
    dashboard: 'Gösterge Paneli', followup: 'Takipler',
    clients: 'Müşteriler & Adaylar', properties: 'Portföy',
    showings: 'Tur Gösterimleri', pipeline: 'Satış Hunisi',
    transactions: 'İşlemler', accounting: 'Muhasebe',
    alerts: 'Hatırlatıcılar', contracts: 'Kira Kontratları', owners: 'Mülk Sahipleri'
  };
  const titleEl = document.getElementById('pageTitle');
  if (titleEl && titles[currentPage]) titleEl.textContent = titles[currentPage];

  // Re-render current page
  renderPage(currentPage);
}

const EF_IDB_NAME = 'estateflow-crm';
const EF_IDB_VERSION = 1;
const EF_IDB_STORE = 'kv';
const EF_DATA_KEYS = ['clients','properties','showings','transactions','accounting','alerts','contracts','owners','demands'];
let EF_IDB = null;
let EF_DB_READY = false;
const EF_KV_CACHE = {};

function openEfIndexedDb() {
  if (EF_IDB) return Promise.resolve(EF_IDB);
  if (!window.indexedDB) return Promise.reject(new Error('IndexedDB desteklenmiyor'));
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(EF_IDB_NAME, EF_IDB_VERSION);
    req.onupgradeneeded = function(e) {
      const db = e.target.result;
      if (!db.objectStoreNames.contains(EF_IDB_STORE)) db.createObjectStore(EF_IDB_STORE);
    };
    req.onsuccess = function() { EF_IDB = req.result; resolve(EF_IDB); };
    req.onerror = function() { reject(req.error || new Error('IndexedDB açılamadı')); };
  });
}

function idbGetAllKv(db) {
  return new Promise((resolve, reject) => {
    const tx = db.transaction(EF_IDB_STORE, 'readonly');
    const store = tx.objectStore(EF_IDB_STORE);
    const out = {};
    const req = store.openCursor();
    req.onsuccess = function(e) {
      const c = e.target.result;
      if (!c) { resolve(out); return; }
      out[c.key] = c.value;
      c.continue();
    };
    req.onerror = function() { reject(req.error || new Error('IndexedDB okuma hatası')); };
  });
}

function idbPutKv(key, val) {
  if (!EF_IDB) return;
  try {
    const tx = EF_IDB.transaction(EF_IDB_STORE, 'readwrite');
    tx.objectStore(EF_IDB_STORE).put(val, key);
  } catch (e) {
    console.error('IndexedDB yazma hatası:', e);
  }
}

async function initDataStore() {
  try {
    const db = await openEfIndexedDb();
    const all = await idbGetAllKv(db);
    Object.keys(all).forEach(k => EF_KV_CACHE[k] = all[k]);

    // one-time migration for main data keys
    EF_DATA_KEYS.forEach(function(key) {
      if (EF_KV_CACHE[key] !== undefined) return;
      const raw = localStorage.getItem('ef_' + key);
      if (!raw) return;
      try {
        EF_KV_CACHE[key] = JSON.parse(raw);
        idbPutKv(key, EF_KV_CACHE[key]);
      } catch(_) {}
    });

    EF_DB_READY = true;
  } catch(e) {
    console.warn('IndexedDB devreye alınamadı, localStorage fallback:', e);
    EF_DB_READY = false;
  }
}

function moneyDigits(v) {
  const digits = String(v == null ? '' : v).replace(/[^\d]/g, '');
  return digits.replace(/^0+(?=\d)/, '');
}
function formatMoneyInput(v) {
  const d = moneyDigits(v);
  if (!d) return '';
  return d.replace(/\B(?=(\d{3})+(?!\d))/g, '.');
}
function getMoneyRawById(id) {
  const el = document.getElementById(id);
  return el ? moneyDigits(el.value) : '';
}
function toMoneyNumber(v) {
  const n = parseInt(moneyDigits(v), 10);
  return Number.isFinite(n) ? n : 0;
}
function bindMoneyInputMask(el) {
  if (!el || el.dataset.moneyBound === '1') return;
  el.dataset.moneyBound = '1';
  el.inputMode = 'numeric';
  el.value = formatMoneyInput(el.value);
  el.addEventListener('input', function(){ el.value = formatMoneyInput(el.value); });
  el.addEventListener('blur', function(){ el.value = formatMoneyInput(el.value); });
}
function bindMoneyInputsById(ids) {
  ids.forEach(function(id){ bindMoneyInputMask(document.getElementById(id)); });
}

function isImageFile(fileOrType, maybeName) {
  const f = (fileOrType && typeof fileOrType === 'object') ? fileOrType : { type: fileOrType || '', name: maybeName || '' };
  const t = String(f.type || '').toLowerCase();
  const n = String(f.name || '').toLowerCase();
  return t.startsWith('image/') || /\.(jpe?g|png|gif|webp|bmp|svg)$/i.test(n);
}
function isPdfFile(fileOrType, maybeName) {
  const f = (fileOrType && typeof fileOrType === 'object') ? fileOrType : { type: fileOrType || '', name: maybeName || '' };
  const t = String(f.type || '').toLowerCase();
  const n = String(f.name || '').toLowerCase();
  return t === 'application/pdf' || /\.pdf$/i.test(n);
}

const DB = {
  get(key) {
    if (EF_KV_CACHE[key] !== undefined) return EF_KV_CACHE[key];
    try {
      const legacy = JSON.parse(localStorage.getItem('ef_' + key) || '[]');
      EF_KV_CACHE[key] = legacy;
      return legacy;
    } catch {
      EF_KV_CACHE[key] = [];
      return [];
    }
  },
  // Mevcut kullanıcıya göre filtrelenmiş kayıtları döndürür
  getFiltered(key) {
    const all = this.get(key);
    const cu = getCurrentUser();
    if (!cu || cu.role === 'admin') return all;
    const visibleIds = getVisibleUserIds();
    return all.filter(function(rec) {
      // ownerId yoksa (eski/migrate edilmemiş kayıt) admin_default'a aitmiş gibi davran
      const owner = rec.ownerId || 'admin_default';
      return visibleIds.indexOf(owner) !== -1;
    });
  },
  set(key, val) {
    EF_KV_CACHE[key] = val;
    if (EF_DB_READY) {
      idbPutKv(key, val);
      return;
    }
    try {
      localStorage.setItem('ef_' + key, JSON.stringify(val));
    } catch(e) {
      if (e.name === 'QuotaExceededError' || e.code === 22) {
        const slim = Array.isArray(val) ? val.map(r => {
          if (!r.files || !r.files.length) return r;
          return {...r, files: r.files.map(f => ({id:f.id, name:f.name, type:f.type, size:f.size}))};
        }) : val;
        try {
          localStorage.setItem('ef_' + key, JSON.stringify(slim));
          console.warn('Depolama doldu: dosya verileri olmadan kaydedildi.');
        } catch(e2) {
          console.error('Kaydetme hatası:', e2);
        }
      }
    }
  },
  // setFiltered: sadece mevcut kullanıcının verisini günceller, diğerlerini korur.
  // newFilteredList: mevcut kullanıcının görebildiği güncel liste
  setFiltered(key, newFilteredList) {
    const cu = getCurrentUser();
    if (!cu || cu.role === 'admin') {
      // Admin: doğrudan tüm listeyi yaz
      this.set(key, newFilteredList);
      return;
    }
    const visibleIds = getVisibleUserIds();
    const allRecords = this.get(key);
    // Görünmeyen kayıtları koru
    const othersRecords = allRecords.filter(function(rec) {
      const owner = rec.ownerId || 'admin_default';
      return visibleIds.indexOf(owner) === -1;
    });
    // Mevcut kullanıcının güncellenmiş listesiyle birleştir
    const merged = othersRecords.concat(newFilteredList);
    this.set(key, merged);
  },
  genId() { return Date.now().toString(36) + Math.random().toString(36).slice(2, 5); }
};

// ============ STATE ============
let currentPage = localStorage.getItem('ef_last_page') || 'dashboard';
let currentFilter = { clients: '', properties: '', showings: '', transactions: '', accounting: '' };
let clientStatusFilter = '', clientDemandFilter = '', propStatusFilter = '', propTypeFilter = '', showingResultFilter = '', txTypeFilter = '', accTypeFilter = '';
let followupTab = 'tasks';

// ============ NAVIGATION ============
function navigate(page) {
  document.querySelectorAll('.nav-item').forEach(el => {
    el.classList.toggle('active', el.dataset.page === page);
  });
  document.querySelectorAll('.page').forEach(p => p.classList.remove('active'));
  document.getElementById('page-' + page).classList.add('active');
  currentPage = page;
  localStorage.setItem('ef_last_page', page);

  const titles = {
    dashboard: 'Gösterge Paneli', followup: 'Takipler', clients: 'Müşteriler & Adaylar',
    properties: 'Portföy', showings: 'Tur Gösterimleri', pipeline: 'Satış Hunisi',
    transactions: 'İşlemler', accounting: 'Muhasebe', alerts: 'Hatırlatıcılar',
    contracts: 'Kira Kontratları', owners: 'Mülk Sahipleri', demands: 'Talepler',
    performance: 'Danışman Performansı', fsbo: 'FSBO Arama Defteri'
  };
  document.getElementById('pageTitle').textContent = titles[page] || page;

  const addLabels = {
    clients: '+ Müşteri Ekle', properties: '+ İlan Ekle', showings: '+ Gösterim Ekle',
    transactions: '+ İşlem Ekle', accounting: '+ Kayıt Ekle', dashboard: '+ Hızlı Ekle',
    followup: '', pipeline: '', alerts: '', contracts: '+ Kontrat Ekle', owners: '+ Mülk Sahibi Ekle',
    fsbo: '+ Yeni Arama Kaydı'
  };
  document.getElementById('addBtn').textContent = addLabels[page] ?? '+ Ekle';
  document.getElementById('addBtn').style.display = (page === 'pipeline' || page === 'followup' || page === 'alerts' || page === 'performance') ? 'none' : 'flex';

  // Excel İçe Aktar: sadece müşteriler ve mülk sahipleri sayfasında
  const importBtn = document.getElementById('importBtn');
  if (importBtn) importBtn.style.display = (page === 'clients' || page === 'owners') ? 'flex' : 'none';

  renderPage(page);
  closeSidebar();
  updateAlertsBadge();
  updateFollowupBadge();
}

document.querySelectorAll('.nav-item[data-page]').forEach(el => {
  el.addEventListener('click', () => navigate(el.dataset.page));
});

// ============ SIDEBAR MOBILE ============
function toggleSidebar() {
  document.getElementById('sidebar').classList.toggle('open');
  document.getElementById('sidebarOverlay').classList.toggle('open');
}

function closeSidebar() {
  document.getElementById('sidebar').classList.remove('open');
  document.getElementById('sidebarOverlay').classList.remove('open');
}

// ============ MODAL ============
function openModal(title, content) {
  document.getElementById('modalTitle').textContent = title;
  document.getElementById('modalBody').innerHTML = content;
  var _mo = document.getElementById('modalOverlay'); if (_mo) _mo.classList.add('open');
}

function closeModal() {
  var _mc = document.getElementById('modalOverlay'); if (_mc) _mc.classList.remove('open');
  document.querySelector('.modal')?.classList.remove('modal-wide');
  _modalLinks = []; _modalFiles = []; _modalOwnerPhones = []; _contractFiles = []; _ownerModalFiles = []; _ownerModalPhones = [];
}

(function() {
  var _mdown = null;
  var ov = document.getElementById('modalOverlay');
  if (!ov) return;
  ov.addEventListener('mousedown', function(e) { _mdown = e.target; });
  ov.addEventListener('mouseup',   function(e) {
    if (_mdown === ov && e.target === ov) closeModal();
    _mdown = null;
  });
})();
document.addEventListener('keydown', e => {
  if (e.key === 'Escape') {
    closeModal();
    closeImportModal();
  }
});

// ============ TOAST ============
function toast(msg, type = 'success') {
  const icons = { success: '✅', error: '❌', info: '💡' };
  const container = document.getElementById('toastContainer');
  // Limit to 3 toasts at once
  while (container.children.length >= 3) container.firstChild.remove();
  const el = document.createElement('div');
  el.className = 'toast ' + type;
  el.innerHTML = '<span>' + icons[type] + '</span><span>' + msg + '</span>';
  container.appendChild(el);
  setTimeout(() => el.remove(), 3200);
}

// ============ HANDLE ADD BTN ============
function handleAddBtn() {
  const modals = {
    clients: showClientModal,
    properties: showPropertyModal,
    showings: () => showShowingModal(),
    transactions: showTransactionModal,
    accounting: showAccountingModal,
    contracts: showContractModal,
    owners: showOwnerModal,
    demands: showDemandModal,
    dashboard: showClientModal,
    fsbo: openFSBONewCall,
  };
  if (modals[currentPage]) modals[currentPage]();
}

// ============ BADGES ============
function updateAlertsBadge() {
  const total = getAlertCount();
  const badge = document.getElementById('alertsBadge');
  if (!badge) return;
  badge.textContent = total;
  badge.style.display = total ? 'inline' : 'none';
}

function getAlertCount() {
  return getAllAlerts().filter(function(a) { return !isAlertDismissed(a); }).length;
}

function updateFollowupBadge() {
  // Takipler badge'i gizli — sadece görevler sekmesi kaldı
  const badge = document.getElementById('followupBadge');
  if (badge) badge.style.display = 'none';
}

// ============ INTEREST SCORE ============
function calcScore(client) {
  let score = 0;
  const showings = DB.getFiltered('showings').filter(s => s.clientId === client.id);
  score += showings.length * 10;
  showings.forEach(s => {
    if (s.result === 'interested') score += 25;
    else if (s.result === 'thinking') score += 10;
    else if (s.result === 'rejected') score -= 5;
  });
  const statusMap = { new: 5, contacted: 15, 'property shown': 30, negotiation: 55, closed: 80 };
  score += statusMap[client.status] || 0;
  if (client.notes && client.notes.length > 20) score += 5;
  return Math.min(100, Math.max(0, score));
}

// ============ FOLLOW-UP LOGIC ============
function getLastShowingDate(clientId) {
  const showings = DB.getFiltered('showings').filter(s => s.clientId === clientId);
  if (!showings.length) return null;
  return showings.reduce((a, b) => new Date(a.date) > new Date(b.date) ? a : b).date;
}

function getNextFollowup(client) {
  const last = getLastShowingDate(client.id) || client.createdAt;
  if (!last) return null;
  const intervals = [2, 5, 10];
  const followupsDone = client.followupsDone || [];
  const base = new Date(last);
  for (const days of intervals) {
    const target = new Date(base);
    target.setDate(target.getDate() + days);
    const key = `${client.id}_${days}`;
    if (!followupsDone.includes(key)) return target.toISOString().split('T')[0];
  }
  return null;
}

function markFollowupDone(clientId, days) {
  const clients = DB.getFiltered('clients');
  const idx = clients.findIndex(c => c.id === clientId);
  if (idx === -1) return;
  const last = getLastShowingDate(clientId) || clients[idx].createdAt;
  const key = `${clientId}_${days}`;
  if (!clients[idx].followupsDone) clients[idx].followupsDone = [];
  if (!clients[idx].followupsDone.includes(key)) clients[idx].followupsDone.push(key);
  DB.setFiltered('clients', clients);
  renderPage('followup');
  updateFollowupBadge();
  toast('Takip tamamlandı olarak işaretlendi!');
}

// ============ RENDER PAGE ============
function renderPage(page) {
  switch(page) {
    case 'dashboard': renderDashboard(); break;
    case 'followup': renderFollowup(); break;
    case 'clients': renderClients(); break;
    case 'properties': renderProperties(); break;
    case 'showings': renderShowings(); break;
    case 'pipeline': renderPipeline(); break;
    case 'transactions': renderTransactions(); break;
    case 'accounting': renderAccounting(); break;
    case 'alerts': renderAlerts(); break;
    case 'contracts': renderContracts(); break;
    case 'owners': renderOwners(); break;
    case 'tapular': renderTapularPage(); break;
    case 'demands': renderDemands(); break;
    case 'performance': renderPerformancePage(); break;
    case 'fsbo': renderFSBOPage(); break;
  }
}

function renderTapularPage() {
  // Switch to owners page and show tapular tab
  switchOwnersTab('tapular');
}

// ============ DASHBOARD ============
function renderDashboard() {
  const clients = DB.getFiltered('clients');
  const properties = DB.getFiltered('properties');
  const showings = DB.getFiltered('showings');
  const transactions = DB.getFiltered('transactions');
  const accounting = DB.getFiltered('accounting');

  const now = new Date();
  const thisMonth = `${now.getFullYear()}-${String(now.getMonth()+1).padStart(2,'0')}`;

  const activeListings = properties.filter(p => p.status === 'active').length;
  const activeContracts = DB.getFiltered('contracts').filter(ct => { if (ct.contractStatus === 'vacated') return false; const d = getDaysUntil(ct.endDate); return d === null || d >= 0; }).length;
  const monthlyComm = transactions
    .filter(t => t.date && t.date.startsWith(thisMonth))
    .reduce((s, t) => s + parseFloat(t.commission || 0), 0);
  const monthlyExpenses = accounting
    .filter(a => a.type === 'expense' && a.date && a.date.startsWith(thisMonth))
    .reduce((s, a) => s + parseFloat(a.amount || 0), 0);
  const monthlyIncome = accounting
    .filter(a => a.type === 'income' && a.date && a.date.startsWith(thisMonth))
    .reduce((s, a) => s + parseFloat(a.amount || 0), 0);

  document.getElementById('dashboardStats').innerHTML = `
    <div class="stat-card gold" style="cursor:pointer" onclick="navigate('properties')" title="Portföye Git">
      <div class="stat-icon">🏠</div>
      <div class="stat-value">${activeListings}</div>
      <div class="stat-label">Aktif İlanlar</div>
    </div>
    <div class="stat-card blue" style="cursor:pointer" onclick="navigate('clients')" title="Müşterilere Git">
      <div class="stat-icon">👥</div>
      <div class="stat-value">${clients.length}</div>
      <div class="stat-label">Toplam Müşteri</div>
    </div>
    <div class="stat-card green">
      <div class="stat-icon">💰</div>
      <div class="stat-value">${fmtCurrency(monthlyComm + monthlyIncome)}</div>
      <div class="stat-label">Aylık Gelir</div>
    </div>
    <div class="stat-card red">
      <div class="stat-icon">📉</div>
      <div class="stat-value">${fmtCurrency(monthlyExpenses)}</div>
      <div class="stat-label">Aylık Gider</div>
    </div>
    <div class="stat-card purple" style="cursor:pointer" onclick="navigate('showings')" title="Gösterimlere Git">
      <div class="stat-icon">🔑</div>
      <div class="stat-value">${showings.length}</div>
      <div class="stat-label">Toplam Gösterim</div>
    </div>
    <div class="stat-card gold" style="cursor:pointer" onclick="navigate('contracts')" title="Kira Kontratlarına Git">
      <div class="stat-icon">📄</div>
      <div class="stat-value">${activeContracts}</div>
      <div class="stat-label">Aktif Kontrat</div>
    </div>
  `;

  // Today's followups
  const today = new Date().toDateString();
  const todayFU = clients.filter(c => {
    const next = getNextFollowup(c);
    return next && new Date(next).toDateString() === today;
  }).slice(0, 4);

  document.getElementById('dashFollowups').innerHTML = todayFU.length
    ? todayFU.map(c => `
        <div style="display:flex;align-items:center;justify-content:space-between;padding:10px 0;border-bottom:1px solid var(--border);">
          <div>
            <div style="font-size:13px;font-weight:600;color:var(--text)">${c.name}</div>
            <div style="font-size:11px;color:var(--text3)">${c.phone} · Puan: ${calcScore(c)}</div>
          </div>
          <span class="badge badge-gold">Bugün</span>
        </div>`).join('')
    : '<div style="color:var(--text3);font-size:13px;padding:12px 0">Bugün takip yok 🎉</div>';

  // Mini chart (last 6 months)
  const months = [];
  for (let i = 5; i >= 0; i--) {
    const d = new Date(now.getFullYear(), now.getMonth() - i, 1);
    const key = `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}`;
    const label = d.toLocaleString('default', {month: 'short'});
    const val = accounting
      .filter(a => a.type === 'income' && a.date && a.date.startsWith(key))
      .reduce((s, a) => s + parseFloat(a.amount || 0), 0)
      + transactions.filter(t => t.date && t.date.startsWith(key))
        .reduce((s, t) => s + parseFloat(t.commission || 0), 0);
    months.push({ label, val });
  }
  const max = Math.max(...months.map(m => m.val), 1);
  document.getElementById('miniChart').innerHTML = months.map(m => `
    <div class="chart-bar-wrap">
      <div class="chart-bar" style="height:${Math.max(4, (m.val/max)*64)}px" title="${fmtCurrency(m.val)}"></div>
      <div class="chart-bar-label">${m.label}</div>
    </div>`).join('');

  // Recent properties
  const recentProps = [...properties].sort((a,b) => b.createdAt - a.createdAt).slice(0, 5);
  document.getElementById('recentProperties').innerHTML = recentProps.length
    ? `<table style="width:100%;border-collapse:collapse">
        <thead><tr>
          ${['Başlık','Tip','Lokasyon','Fiyat','Durum'].map(h => `<th style="padding:8px 12px;font-size:11px;color:var(--text3);font-weight:600;text-transform:uppercase;letter-spacing:.8px;text-align:left;border-bottom:1px solid var(--border);background:var(--surface2)">${h}</th>`).join('')}
        </tr></thead>
        <tbody>${recentProps.map(p => `<tr>
          <td style="padding:10px 12px;font-size:13px;color:var(--text);border-bottom:1px solid var(--border)">${p.title}</td>
          <td style="padding:10px 12px;font-size:13px;color:var(--text2);border-bottom:1px solid var(--border)">${translateType(p.type)}</td>
          <td style="padding:10px 12px;font-size:13px;color:var(--text2);border-bottom:1px solid var(--border)">${p.location}</td>
          <td style="padding:10px 12px;font-size:13px;color:var(--gold);border-bottom:1px solid var(--border)">${fmtCurrency(p.price)}</td>
          <td style="padding:10px 12px;border-bottom:1px solid var(--border)">${statusBadge(p.status, 'prop')}</td>
        </tr>`).join('')}</tbody>
      </table>`
    : '<div class="empty-state"><div class="empty-icon">🏠</div><div class="empty-text">Henüz ilan yok</div></div>';

  // Lead sources
  const sources = {};
  clients.forEach(c => { sources[c.source] = (sources[c.source] || 0) + 1; });
  const totalC = clients.length || 1;
  const colors = { Sahibinden: 'var(--gold)', Instagram: 'var(--purple)', referral: 'var(--green)', signboard: 'var(--blue)', other: 'var(--text3)' };
  document.getElementById('leadSourceChart').innerHTML = Object.entries(sources).length
    ? Object.entries(sources).map(([src, cnt]) => `
        <div class="progress-item">
          <div class="progress-label">${src}</div>
          <div class="progress-track">
            <div class="progress-fill" style="width:${(cnt/totalC*100).toFixed(0)}%;background:${colors[src]||'var(--text2)'}"></div>
          </div>
          <div class="progress-val">${cnt}</div>
        </div>`).join('')
    : '<div style="color:var(--text3);font-size:13px">No client data yet</div>';

  renderDashboardAlerts();

  // Recent showings
  const recentShowings = [...showings].sort((a,b) => new Date(b.date) - new Date(a.date)).slice(0, 4);
  document.getElementById('recentShowings').innerHTML = recentShowings.length
    ? recentShowings.map(s => {
        const c = DB.getFiltered('clients').find(x => x.id === s.clientId);
        const p = DB.getFiltered('properties').find(x => x.id === s.propertyId);
        return `<div onclick="navigate('showings')" style="display:flex;align-items:center;justify-content:space-between;padding:10px 0;border-bottom:1px solid var(--border);cursor:pointer">
          <div>
            <div style="font-size:13px;font-weight:500;color:var(--text)">${c?.name || 'Bilinmiyor'}</div>
            <div style="font-size:11px;color:var(--text3)">${p?.title || 'Bilinmiyor'} · ${s.date}</div>
          </div>
          ${statusBadge(s.result, 'showing')}
        </div>`;
      }).join('')
    : '<div style="color:var(--text3);font-size:13px;padding:12px 0">No showings yet</div>';
}


// ============ FOLLOW-UPS ============
function switchFollowupTab(tab, el) {
  followupTab = tab;
  renderFollowup();
}

// ── Task storage helpers ──
function getTasks() {
  try { return JSON.parse(localStorage.getItem('ef_tasks') || '{"daily":[],"weekly":[]}'); }
  catch { return {daily:[], weekly:[]}; }
}
function saveTasks(tasks) {
  localStorage.setItem('ef_tasks', JSON.stringify(tasks));
}

function formatDisplayDate(dateStr) {
  if (!dateStr) return '';
  const parts = String(dateStr).split('-');
  if (parts.length !== 3) return dateStr;
  return `${parts[2]}.${parts[1]}.${parts[0]}`;
}

function getCurrentWeekDateOptions() {
  const today = new Date();
  const day = today.getDay();
  const diffToMonday = day === 0 ? -6 : 1 - day;
  const monday = new Date(today.getFullYear(), today.getMonth(), today.getDate() + diffToMonday);
  return Array.from({ length: 7 }, (_, idx) => {
    const d = new Date(monday.getFullYear(), monday.getMonth(), monday.getDate() + idx);
    const iso = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`;
    const label = d.toLocaleDateString('tr-TR', { day: '2-digit', month: '2-digit', year: 'numeric', weekday: 'long' });
    return { value: iso, label: label.charAt(0).toUpperCase() + label.slice(1) };
  });
}

function renderFollowup() {
  renderTaskNotebook();
}

function renderTaskNotebook() {
  const tasks = getTasks();
  const weekOptions = getCurrentWeekDateOptions();
  const cols = [
    { key: 'daily',  label: 'Günlük Görevler',  icon: '☀️', placeholder: 'Bugün yapılacak…',  color: 'var(--gold)' },
    { key: 'weekly', label: 'Haftalık Görevler', icon: '📅', placeholder: 'Bu hafta yapılacak…', color: 'var(--blue)' },
  ];

  const html = '<div class="task-board">' + cols.map(col => {
    const items = tasks[col.key] || [];
    const doneCount = items.filter(t => t.done).length;
    const itemsHtml = items.map((t,i) => `
      <div class="task-item${t.done ? ' done' : ''}">
        <div style="width:4px;border-radius:4px;flex-shrink:0;align-self:stretch;background:${t.done ? 'var(--surface3)' : col.color}"></div>
        <div class="task-check${t.done ? ' checked' : ''}" onclick="toggleTask('${col.key}',${i})"></div>
        <div style="flex:1;min-width:0">
          <div class="task-text">${t.text.replace(/</g,'&lt;')}</div>
          <div class="task-meta">
            ${col.key === 'weekly' && t.taskDate ? `Hafta Tarihi: ${formatDisplayDate(t.taskDate)}${t.createdAt ? ' · ' : ''}` : ''}${t.createdAt ? new Date(t.createdAt).toLocaleDateString('tr-TR',{day:'numeric',month:'short',hour:'2-digit',minute:'2-digit'}) : ''}
          </div>
        </div>
        <button class="task-del" onclick="deleteTask('${col.key}',${i})" title="Sil">✕</button>
      </div>`).join('') || '<div style="text-align:center;padding:24px 12px;color:var(--text3);font-size:13px">Henüz görev yok</div>';

    return `<div class="task-col">
      <div class="task-col-header">
        <div class="task-col-title">${col.icon} ${col.label}</div>
        <div style="display:flex;gap:8px;align-items:center">
          ${items.length ? `<span class="task-col-count">${doneCount}/${items.length}</span>` : ''}
          ${doneCount > 0 ? `<button class="btn-sm" style="background:var(--red-dim);color:var(--red);font-size:10px;padding:2px 8px" onclick="clearDoneTasks('${col.key}')">Tamamlananları Temizle</button>` : ''}
        </div>
      </div>
      <div class="task-list" id="task-list-${col.key}">${itemsHtml}</div>
      <div class="task-add-row">
        <input class="task-input" id="task-input-${col.key}" placeholder="${col.placeholder}"
          onkeydown="if(event.key==='Enter')addTask('${col.key}')">
        ${col.key === 'weekly' ? `<select class="filter-select" id="task-date-weekly" style="max-width:220px">
          ${weekOptions.map(opt => `<option value="${opt.value}">${opt.label}</option>`).join('')}
        </select>` : ''}
        <button class="task-add-btn" onclick="addTask('${col.key}')">+</button>
      </div>
    </div>`;
  }).join('') + '</div>';

  document.getElementById('followupContent').innerHTML = html;
}

function addTask(colKey) {
  const input = document.getElementById('task-input-' + colKey);
  if (!input) return;
  const text = input.value.trim();
  if (!text) return;
  const tasks = getTasks();
  const rec = { id: Date.now().toString(36), text, done: false, createdAt: Date.now() };
  if (colKey === 'weekly') {
    const dateEl = document.getElementById('task-date-weekly');
    rec.taskDate = dateEl && dateEl.value ? dateEl.value : getCurrentWeekDateOptions()[0].value;
  }
  tasks[colKey].unshift(rec);
  saveTasks(tasks);
  input.value = '';
  renderTaskNotebook();
  setTimeout(() => { const el = document.getElementById('task-input-' + colKey); if(el) el.focus(); }, 40);
}

function toggleTask(colKey, idx) {
  const tasks = getTasks();
  if (!tasks[colKey][idx]) return;
  tasks[colKey][idx].done = !tasks[colKey][idx].done;
  saveTasks(tasks);
  renderTaskNotebook();
}

function deleteTask(colKey, idx) {
  const tasks = getTasks();
  tasks[colKey].splice(idx, 1);
  saveTasks(tasks);
  renderTaskNotebook();
}

function clearDoneTasks(colKey) {
  const tasks = getTasks();
  tasks[colKey] = tasks[colKey].filter(t => !t.done);
  saveTasks(tasks);
  renderTaskNotebook();
}

function renderClientFollowups() {
  const clients = DB.getFiltered('clients');
  const owners = DB.getFiltered('owners') || [];
  const today = new Date(); today.setHours(0,0,0,0);

  // ── Client follow-ups ──
  const withNext = clients
    .map(c => ({ c, next: getNextFollowup(c) }))
    .filter(x => x.next)
    .sort((a,b) => new Date(a.next) - new Date(b.next));

  // ── Owner follow-ups (based on property authorization end dates) ──
  const properties = DB.getFiltered('properties') || [];
  const ownerFollowups = [];
  properties.filter(p => p.ownerName && p.status === 'active').forEach(p => {
    const contractEnd = p.contractEnd ? new Date(p.contractEnd) : null;
    if (contractEnd) {
      const diffDays = Math.round((contractEnd - today) / (1000*60*60*24));
      if (diffDays <= 30) {
        ownerFollowups.push({ prop: p, diffDays });
      }
    }
  });

  // Tracking type labels based on interval/status
  function getTrackingType(c, interval) {
    if (!interval) return { label: 'Takip Tamamlandı', icon: '✅', color: 'var(--green)' };
    const status = c.status || 'new';
    if (interval === 2) return { label: 'İlk Geri Dönüş', icon: '📞', color: 'var(--gold)', desc: 'İlk temas sonrası hızlı takip — arama veya WhatsApp' };
    if (interval === 5) return { label: 'Durum Güncelleme', icon: '💬', color: 'var(--blue)', desc: 'Müşterinin kararını netleştir, yeni ilanlar sun' };
    if (interval === 10) return { label: 'Uzun Vadeli Takip', icon: '🔄', color: 'var(--purple)', desc: 'İlişkiyi canlı tut, güncel portföyü paylaş' };
    return { label: 'Takip', icon: '🔔', color: 'var(--text2)', desc: '' };
  }

  // ── Render client rows ──
  function renderClientRow({c, next}) {
    const d = new Date(next); d.setHours(0,0,0,0);
    const diff = Math.round((d - today) / (1000*60*60*24));
    const urgency = diff < 0 ? 'urgent' : diff === 0 ? 'today' : 'soon';
    const dayLabel = diff < 0 ? `${Math.abs(diff)}g gecikmiş` : diff === 0 ? 'Bugün' : `${diff}g sonra`;
    const score = calcScore(c);

    let interval = null;
    for (const d2 of [2,5,10]) {
      const key = c.id + '_' + d2;
      if (!(c.followupsDone||[]).includes(key)) { interval = d2; break; }
    }
    const trackType = getTrackingType(c, interval);
    const statusLabels = { new:'Yeni', contacted:'İletişim Kuruldu', 'property shown':'İlan Gösterildi', negotiation:'Müzakere', closed:'Kapandı' };

    return `<div class="fu-client-alert ${urgency}" style="flex-direction:column;gap:10px;padding:14px 16px">
      <div style="display:flex;align-items:flex-start;gap:10px">
        <div style="width:38px;height:38px;border-radius:10px;background:var(--surface3);display:flex;align-items:center;justify-content:center;font-size:18px;flex-shrink:0">👤</div>
        <div style="flex:1;min-width:0">
          <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:4px">
            <span style="font-size:14px;font-weight:700;color:var(--text)">${c.name}</span>
            <span class="badge ${urgency==='urgent'?'badge-red':urgency==='today'?'badge-gold':'badge-blue'}" style="font-size:10px">${dayLabel}</span>
            <span class="badge badge-gray" style="font-size:10px">${statusLabels[c.status]||c.status||'—'}</span>
          </div>
          <div style="font-size:12px;color:var(--text3);display:flex;align-items:center;gap:6px;flex-wrap:wrap">
            ${c.phone ? `<span>${c.phone}</span>${waBtn(c.phone)}` : ''}
            ${c.location ? `<span>· 📍 ${c.location}</span>` : ''}
            <span>· Puan: <strong style="color:var(--gold)">${score}</strong>/100</span>
          </div>
        </div>
        <div style="display:flex;gap:6px;flex-shrink:0;flex-wrap:wrap;justify-content:flex-end">
          ${interval ? `<button class="btn-sm btn-sm-green" onclick="markFollowupDone('${c.id}',${interval})" style="font-size:11px">✓ Tamamlandı</button>` : ''}
          <button class="btn-sm btn-sm-gold" onclick="editClient('${c.id}')" style="font-size:11px">Düzenle</button>
        </div>
      </div>
      <!-- Tracking type card -->
      <div style="background:var(--surface2);border:1px solid var(--border);border-radius:8px;padding:10px 14px;display:flex;align-items:flex-start;gap:10px">
        <div style="font-size:20px;flex-shrink:0">${trackType.icon}</div>
        <div style="flex:1;min-width:0">
          <div style="font-size:12px;font-weight:700;color:${trackType.color};margin-bottom:2px">${trackType.label}</div>
          ${trackType.desc ? `<div style="font-size:11px;color:var(--text3);line-height:1.4">${trackType.desc}</div>` : ''}
          ${c.demand ? `<div style="font-size:11px;color:var(--text2);margin-top:4px">Talep: <strong>${c.demand==='buy'?'Satın Alma':'Kiralama'}</strong>${c.budget?' · Bütçe: ₺'+Number(c.budget).toLocaleString('tr-TR'):''}</div>` : ''}
        </div>
      </div>
    </div>`;
  }

  // ── Render owner rows ──
  function renderOwnerRow({prop, diffDays}) {
    const urgency = diffDays < 0 ? 'urgent' : diffDays <= 7 ? 'today' : 'soon';
    const dayLabel = diffDays < 0 ? `${Math.abs(diffDays)}g geçti` : diffDays === 0 ? 'Bugün bitiyor' : `${diffDays}g kaldı`;
    const phone = prop.ownerPhone || (prop.ownerPhones && prop.ownerPhones[0] && prop.ownerPhones[0].number) || '';
    return `<div class="fu-client-alert ${urgency}" style="flex-direction:column;gap:10px;padding:14px 16px">
      <div style="display:flex;align-items:flex-start;gap:10px">
        <div style="width:38px;height:38px;border-radius:10px;background:var(--gold-dim);display:flex;align-items:center;justify-content:center;font-size:18px;flex-shrink:0">🏠</div>
        <div style="flex:1;min-width:0">
          <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:4px">
            <span style="font-size:14px;font-weight:700;color:var(--text)">${prop.ownerName}</span>
            <span class="badge ${urgency==='urgent'?'badge-red':urgency==='today'?'badge-red':'badge-amber'}" style="font-size:10px">Yetki Belgesi: ${dayLabel}</span>
          </div>
          <div style="font-size:12px;color:var(--text3);display:flex;align-items:center;gap:6px;flex-wrap:wrap">
            ${phone ? `<span>${phone}</span>${waBtn(phone)}` : ''}
            <span>· 🏠 ${prop.title}</span>
          </div>
        </div>
        <button class="btn-sm btn-sm-gold" onclick="editProperty('${prop.id}')" style="font-size:11px;flex-shrink:0">Düzenle</button>
      </div>
      <div style="background:var(--surface2);border:1px solid var(--border);border-radius:8px;padding:10px 14px;display:flex;align-items:flex-start;gap:10px">
        <div style="font-size:20px;flex-shrink:0">📑</div>
        <div style="flex:1;min-width:0">
          <div style="font-size:12px;font-weight:700;color:var(--amber);margin-bottom:2px">Yetkilendirme Yenileme Takibi</div>
          <div style="font-size:11px;color:var(--text3);line-height:1.4">Yetki belgesi bitiyor — mal sahibiyle iletişime geçin ve sözleşme yenileme sürecini başlatın.</div>
          ${prop.location ? `<div style="font-size:11px;color:var(--text2);margin-top:4px">📍 ${prop.location}${prop.listingType ? ' · ' + (prop.listingType==='sale'?'Satış':'Kiralık') : ''}</div>` : ''}
        </div>
      </div>
    </div>`;
  }

  let html = '';

  // Section: Client follow-ups
  if (withNext.length) {
    html += `<div style="margin-bottom:8px">
      <div style="font-size:11px;font-weight:700;color:var(--text3);text-transform:uppercase;letter-spacing:1.5px;margin-bottom:12px;display:flex;align-items:center;gap:8px">
        <span style="width:24px;height:24px;background:var(--blue-dim);color:var(--blue);border-radius:6px;display:inline-flex;align-items:center;justify-content:center;font-size:13px">👥</span>
        Müşteri Takibi
        <span style="background:var(--surface3);color:var(--text2);font-size:10px;font-weight:600;padding:1px 8px;border-radius:10px">${withNext.length} müşteri</span>
      </div>
      <div style="display:flex;flex-direction:column;gap:10px">
        ${withNext.map(renderClientRow).join('')}
      </div>
    </div>`;
  }

  // Section: Owner follow-ups
  if (ownerFollowups.length) {
    html += `<div style="margin-top:${withNext.length ? '28px' : '0'}">
      <div style="font-size:11px;font-weight:700;color:var(--text3);text-transform:uppercase;letter-spacing:1.5px;margin-bottom:12px;display:flex;align-items:center;gap:8px">
        <span style="width:24px;height:24px;background:var(--gold-dim);color:var(--gold);border-radius:6px;display:inline-flex;align-items:center;justify-content:center;font-size:13px">🏠</span>
        Mülk Sahibi Takibi
        <span style="background:var(--surface3);color:var(--text2);font-size:10px;font-weight:600;padding:1px 8px;border-radius:10px">${ownerFollowups.length} mülk sahibi</span>
      </div>
      <div style="display:flex;flex-direction:column;gap:10px">
        ${ownerFollowups.map(renderOwnerRow).join('')}
      </div>
    </div>`;
  }

  if (!html) {
    html = '<div class="empty-state"><div class="empty-icon">🎉</div><div class="empty-text">Bekleyen müşteri veya mülk sahibi takibi yok.</div></div>';
  }

  document.getElementById('followupContent').innerHTML = html;
}

function callClient(phone) { toast(`📞 Araniyor: ${phone}…`, 'info'); }

// WhatsApp button helper
function waBtn(phone) {
  if (!phone) return '';
  var clean = phone.replace(/[^0-9]/g, '');
  // Turkish numbers: if starts with 0, replace with country code 90
  if (clean.startsWith('0')) clean = '90' + clean.slice(1);
  else if (!clean.startsWith('90')) clean = '90' + clean;
  return '<a href="https://wa.me/' + clean + '" target="_blank" rel="noopener" class="btn-wa" title="WhatsApp ile mesaj gönder" onclick="event.stopPropagation()">' +
    '<svg width="14" height="14" viewBox="0 0 24 24" fill="currentColor"><path d="M17.472 14.382c-.297-.149-1.758-.867-2.03-.967-.273-.099-.471-.148-.67.15-.197.297-.767.966-.94 1.164-.173.199-.347.223-.644.075-.297-.15-1.255-.463-2.39-1.475-.883-.788-1.48-1.761-1.653-2.059-.173-.297-.018-.458.13-.606.134-.133.298-.347.446-.52.149-.174.198-.298.298-.497.099-.198.05-.371-.025-.52-.075-.149-.669-1.612-.916-2.207-.242-.579-.487-.5-.669-.51-.173-.008-.371-.01-.57-.01-.198 0-.52.074-.792.372-.272.297-1.04 1.016-1.04 2.479 0 1.462 1.065 2.875 1.213 3.074.149.198 2.096 3.2 5.077 4.487.709.306 1.262.489 1.694.625.712.227 1.36.195 1.871.118.571-.085 1.758-.719 2.006-1.413.248-.694.248-1.289.173-1.413-.074-.124-.272-.198-.57-.347m-5.421 7.403h-.004a9.87 9.87 0 01-5.031-1.378l-.361-.214-3.741.982.998-3.648-.235-.374a9.86 9.86 0 01-1.51-5.26c.001-5.45 4.436-9.884 9.888-9.884 2.64 0 5.122 1.03 6.988 2.898a9.825 9.825 0 012.893 6.994c-.003 5.45-4.437 9.884-9.885 9.884m8.413-18.297A11.815 11.815 0 0012.05 0C5.495 0 .16 5.335.157 11.892c0 2.096.547 4.142 1.588 5.945L.057 24l6.305-1.654a11.882 11.882 0 005.683 1.448h.005c6.554 0 11.89-5.335 11.893-11.893a11.821 11.821 0 00-3.48-8.413z"/></svg>' +
  '</a>';
}

function phoneCell(phone) {
  if (!phone) return '—';
  return '<span class="phone-with-wa">' + phone + waBtn(phone) + '</span>';
}

function wrapPhoneWithWA(phone) {
  return phoneCell(phone);
}


// ============ CLIENTS ============
function renderClients() {
  // Sync sort select
  var sortSel = document.getElementById('clientSortSelect');
  if (sortSel && sortSel.value !== _clientSort) sortSel.value = _clientSort;

  const clients = DB.getFiltered('clients');
  let filtered = clients.filter(c => {
    const q = currentFilter.clients.toLowerCase();
    const matchQ = !q || c.name.toLowerCase().includes(q) || (c.phone||'').includes(q) || (c.location||'').toLowerCase().includes(q);
    const matchStatus = !clientStatusFilter || c.status === clientStatusFilter;
    const matchDemand = !clientDemandFilter || c.demand === clientDemandFilter;
    return matchQ && matchStatus && matchDemand;
  });

  // Apply sort
  filtered = sortClients(filtered);

  // Card view
  if (_clientView === 'card') {
    renderClientCards(filtered);
    return;
  }

  const tbody = document.getElementById('clientsTable');
  if (!filtered.length) {
    tbody.innerHTML = `<tr><td colspan="13"><div class="empty-state"><div class="empty-icon">👥</div><div class="empty-text">Müşteri bulunamadı. İlk müşteriyi ekleyin!</div></div></td></tr>`;
    return;
  }

  const _selClients = getSelected('clients');
  tbody.innerHTML = filtered.map(c => {
    const score = calcScore(c);
    const meetingBadge = c.lastMeeting ? '<div style="font-size:10px;color:var(--text3);margin-top:2px">📅 ' + c.lastMeeting + '</div>' : '';
  return `<tr class='${_selClients.has(c.id)?"selected-row":""}'>
      <td><input type='checkbox' class='row-check' data-id='${c.id}' ${_selClients.has(c.id)?'checked':''} onchange="toggleSelect('clients','${c.id}')"></td>
      <td><strong>${c.name}</strong>${meetingBadge}</td>
      <td>${phoneCell(c.phone)}</td>
      <td>${demandBadge(c.demand)}</td>
      <td>${c.location || '—'}</td>
      <td style="color:var(--gold)">${c.budget ? fmtCurrency(c.budget) : '—'}</td>
      <td>${c.rooms || '—'}</td>
      <td style="color:var(--text3);font-size:12px">${c.sqm ? c.sqm+' m²' : '—'}</td>
      <td><span class="badge badge-gray">${c.source || '—'}</span></td>
      <td>${clientStatusBadge(c.status)}</td>
      <td style="color:var(--text2);font-size:12px">${c.birthday ? (() => { const d = getDaysUntilNextBirthday(c.birthday); return d === 0 ? '🎂 Bugün!' : c.birthday; })() : '—'}</td>
      <td>
        <div class="score-bar">
          <div class="score-track"><div class="score-fill" style="width:${score}%"></div></div>
          <div class="score-num">${score}</div>
        </div>
      </td>
      <td><div class="action-cell">
        <button class="btn-icon" onclick="editClient('${c.id}')" title="Edit">✏️</button>
        <button class="btn-danger" onclick="deleteRecord('clients', '${c.id}')">✕</button>
      </div></td>
    </tr>`;
  }).join('');
}

function filterTable(type, val) { currentFilter[type] = val; renderPage(type === 'accounting' ? 'accounting' : type); }
function filterClientStatus(v) { clientStatusFilter = v; renderClients(); }
function filterClientDemand(v) { clientDemandFilter = v; renderClients(); }
function filterPropStatus(v) { propStatusFilter = v; renderProperties(); }
function filterPropType(v) { propTypeFilter = v; renderProperties(); }
function filterShowingResult(v) { showingResultFilter = v; renderShowings(); }
function filterTxType(v) { txTypeFilter = v; renderTransactions(); }
function filterAccType(v) { accTypeFilter = v; renderAccounting(); }

// ============ PROPERTIES ============

function contractEndCell(contractEnd) {
  if (!contractEnd) return '—';
  const d = getDaysUntil(contractEnd);
  if (d === null) return contractEnd;
  if (d < 0)    return '<span style="color:var(--red)">'   + contractEnd + ' (geçti)</span>';
  if (d <= 14)  return '<span style="color:var(--red)">'   + contractEnd + ' (' + d + 'g)</span>';
  if (d <= 30)  return '<span style="color:var(--gold)">'  + contractEnd + ' (' + d + 'g)</span>';
  return contractEnd;
}

function renderProperties() {
  const properties = DB.getFiltered('properties');
  let filtered = properties.filter(p => {
    const q = currentFilter.properties.toLowerCase();
    const matchQ = !q || p.title.toLowerCase().includes(q) || (p.location||'').toLowerCase().includes(q) || (p.agent||'').toLowerCase().includes(q);
    const matchStatus = !propStatusFilter || p.status === propStatusFilter;
    const matchType = !propTypeFilter || p.type === propTypeFilter;
    return matchQ && matchStatus && matchType;
  });

  const tbody = document.getElementById('propertiesTable');
  if (!filtered.length) {
    tbody.innerHTML = `<tr><td colspan="12"><div class="empty-state"><div class="empty-icon">🏠</div><div class="empty-text">İlan bulunamadı.</div></div></td></tr>`;
    return;
  }

  const _selProps = getSelected('properties');
  tbody.innerHTML = filtered.map(p => {
    const links = (p.links||[]).filter(l=>l.url);
    const linkCount = links.length;
    const fileCount = (p.files||[]).length;
    const badges = (linkCount ? `<span class="link-badge">🔗 ${linkCount}</span>` : '') +
                   (fileCount ? `<span class="file-badge">📎 ${fileCount}</span>` : '');
    // Başlık: link varsa tıklanabilir, yoksa düz metin
    const titleEl = linkCount
      ? `<a href="${links[0].url}" target="_blank" rel="noopener" style="color:var(--gold);text-decoration:none;font-weight:700" title="${links[0].url}" onclick="event.stopPropagation()">${p.title}</a>`
      : `<strong>${p.title}</strong>`;
    return `<tr class="${_selProps.has(p.id)?'selected-row':''}">
    <td style="width:36px"><input type="checkbox" class="row-check" data-id="${p.id}" ${_selProps.has(p.id)?'checked':''} onclick="event.stopPropagation();toggleSelect('properties','${p.id}')"></td>
    <td><div style="display:flex;align-items:center;gap:6px;flex-wrap:wrap">
      ${titleEl}${p.doorNumber ? '<span style="background:var(--surface3);color:var(--text2);font-size:10px;font-weight:700;padding:1px 7px;border-radius:8px;border:1px solid var(--border2)">No: ' + p.doorNumber + '</span>' : ''}${badges}
    </div></td>
    <td>${translateType(p.type) || '—'}</td>
    <td>${listingBadge(p.listingType)}</td>
    <td>${p.location || '—'}</td>
    <td>${p.sqm ? p.sqm + ' m²' : '—'}</td>
    <td>${p.rooms || '—'}</td>
    <td style="color:var(--gold)">${fmtCurrency(p.price)}</td>
    <td>${p.agent || '—'}</td>
    <td style="font-size:12px">${contractEndCell(p.contractEnd)}</td>
    <td>${statusBadge(p.status, 'prop')}</td>
    <td><div class="action-cell">
      <button class="btn-icon" onclick="openDetailDrawer('${p.id}')" title="Detay">🔍</button>
      <button class="btn-icon" onclick="editProperty('${p.id}')" title="Düzenle">✏️</button>
      <button class="btn-danger" onclick="deleteRecord('properties', '${p.id}')">✕</button>
    </div></td>
  </tr>`;
  }).join('');
}

// ============ SHOWINGS ============
function renderShowings() {
  const showings = DB.getFiltered('showings');
  const clients = DB.getFiltered('clients');
  const properties = DB.getFiltered('properties');

  let filtered = showings.filter(s => {
    const c = clients.find(x => x.id === s.clientId);
    const p = properties.find(x => x.id === s.propertyId);
    const q = currentFilter.showings.toLowerCase();
    const matchQ = !q || (c?.name||'').toLowerCase().includes(q) || (p?.title||'').toLowerCase().includes(q) || (s.clientPhone||'').includes(q);
    const matchResult = !showingResultFilter || s.result === showingResultFilter;
    return matchQ && matchResult;
  });

  const tbody = document.getElementById('showingsTable');
  if (!filtered.length) {
    tbody.innerHTML = `<tr><td colspan="8"><div class="empty-state"><div class="empty-icon">🔑</div><div class="empty-text">Henüz gösterim kaydı yok.</div></div></td></tr>`;
    return;
  }

  const _selShowings = getSelected('showings');
  updateBulkBar('showings');
  tbody.innerHTML = filtered.sort((a,b) => new Date(b.date) - new Date(a.date)).map(s => {
    const c = clients.find(x => x.id === s.clientId);
    const p = properties.find(x => x.id === s.propertyId);
    // phone: prefer stored on showing (manual), fall back to client record
    const phone = s.clientPhone || c?.phone || '—';
    return `<tr class="${_selShowings.has(s.id)?'selected-row':''}">
      <td style="width:36px"><input type="checkbox" class="row-check" data-id="${s.id}" ${_selShowings.has(s.id)?'checked':''} onclick="event.stopPropagation();toggleSelect('showings','${s.id}')"></td>
      <td style="font-weight:500">${c?.name || '—'}</td>
      <td>${phoneCell(phone)}</td>
      <td>${s.date || '—'}</td>
      <td>${p?.title || '—'}</td>
      <td>${statusBadge(s.result, 'showing')}</td>
      <td style="max-width:160px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;font-size:12px;color:var(--text2)">${s.notes || '—'}</td>
      <td><div class="action-cell">
        <button class="btn-sm btn-sm-gold" onclick="editShowing('${s.id}')">✏️</button>
        <button class="btn-danger" onclick="deleteRecord('showings', '${s.id}')">✕</button>
      </div></td>
    </tr>`;
  }).join('');
}

// ============ PIPELINE ============
const PIPELINE_STAGES = [
  { key: 'new',            label: 'Yeni Aday',        color: '#5b8dee', icon: '🆕' },
  { key: 'contacted',      label: 'İletişim Kuruldu', color: '#c9a84c', icon: '📞' },
  { key: 'property shown', label: 'İlan Gösterildi',  color: '#9b6fd4', icon: '🏠' },
  { key: 'negotiation',    label: 'Müzakere',          color: '#e0a84a', icon: '🤝' },
  { key: 'closed',         label: 'Kapandı',           color: '#4caf82', icon: '✅' },
];

function moveClientStage(clientId, direction) {
  const clients = DB.getFiltered('clients');
  const idx = clients.findIndex(c => c.id === clientId);
  if (idx === -1) return;
  const stageIdx = PIPELINE_STAGES.findIndex(s => s.key === clients[idx].status);
  const newIdx = stageIdx + direction;
  if (newIdx < 0 || newIdx >= PIPELINE_STAGES.length) return;
  clients[idx].status = PIPELINE_STAGES[newIdx].key;
  DB.setFiltered('clients', clients);
  renderPipeline();
  updateFollowupBadge();
  toast(clients[idx].name + ' → ' + PIPELINE_STAGES[newIdx].label);
}

function renderPipeline() {
  const clients = DB.getFiltered('clients');

  document.getElementById('pipelineBoard').innerHTML = PIPELINE_STAGES.map((stage, si) => {
    const stageClients = clients.filter(c => c.status === stage.key);
    const totalBudget = stageClients.reduce((s,c) => s + parseFloat(c.budget||0), 0);
    return `
      <div class="pipeline-col" data-stage="${stage.key}">
        <div class="pipeline-col-header">
          <div class="pipeline-col-title">
            <div class="pipeline-dot" style="background:${stage.color}"></div>
            ${stage.icon} ${stage.label}
          </div>
          <div style="display:flex;align-items:center;gap:6px">
            <span class="pipeline-count">${stageClients.length}</span>
          </div>
        </div>
        ${totalBudget > 0 ? `<div style="padding:6px 14px;font-size:11px;color:var(--text3);border-bottom:1px solid var(--border)">Toplam bütçe: <span style="color:var(--gold);font-weight:600">${fmtCurrency(totalBudget)}</span></div>` : ''}
        <div class="pipeline-col-body" data-stage="${stage.key}"
          ondragover="event.preventDefault();this.classList.add('drag-over')"
          ondragleave="this.classList.remove('drag-over')"
          ondrop="onPipelineDrop(event,'${stage.key}')">
          ${stageClients.length
            ? stageClients.map(c => {
                const score = calcScore(c);
                const scoreColor = score >= 60 ? 'var(--green)' : score >= 30 ? 'var(--gold)' : 'var(--red)';
                return `<div class="pipeline-card" draggable="true"
                    ondragstart="onPipelineDragStart(event,'${c.id}')"
                    ondragend="document.querySelectorAll('.pipeline-col-body').forEach(el=>el.classList.remove('drag-over'))">
                  <div style="display:flex;align-items:flex-start;justify-content:space-between;gap:6px">
                    <div class="pipeline-card-name" style="flex:1;cursor:pointer" onclick="editClient('${c.id}')">${c.name}</div>
                    <div class="pipeline-stage-actions">
                      ${si > 0 ? `<button class="pipeline-move-btn" onclick="event.stopPropagation();moveClientStage('${c.id}',-1)" title="Geri al">◀</button>` : ''}
                      ${si < PIPELINE_STAGES.length-1 ? `<button class="pipeline-move-btn" onclick="event.stopPropagation();moveClientStage('${c.id}',1)" title="İlerlet">▶</button>` : ''}
                    </div>
                  </div>
                  <div class="pipeline-card-meta">${c.demand==='buy'?'Satın Al':'Kira'} · ${c.location||'—'}</div>
                  <div class="pipeline-card-meta" style="margin-top:2px">Bütçe: <strong style="color:var(--text)">${c.budget ? fmtCurrency(c.budget) : '—'}</strong></div>
                  ${c.phone ? `<div class="pipeline-card-phone">${c.phone}${waBtn(c.phone)}</div>` : ''}
                  <div style="margin-top:8px;display:flex;align-items:center;gap:6px">
                    <div class="score-track" style="flex:1"><div class="score-fill" style="width:${score}%;background:${scoreColor}"></div></div>
                    <div class="score-num" style="color:${scoreColor}">${score}</div>
                  </div>
                </div>`;
              }).join('')
            : `<div style="text-align:center;padding:28px 12px;color:var(--text3);font-size:12px">Bu aşamada müşteri yok</div>`}
        </div>
      </div>`;
  }).join('');
}

var _dragClientId = null;
function onPipelineDragStart(e, clientId) {
  _dragClientId = clientId;
  e.dataTransfer.effectAllowed = 'move';
  e.currentTarget.classList.add('dragging');
}
function onPipelineDrop(e, stageKey) {
  e.preventDefault();
  document.querySelectorAll('.pipeline-col-body').forEach(el => el.classList.remove('drag-over'));
  if (!_dragClientId) return;
  const clients = DB.getFiltered('clients');
  const idx = clients.findIndex(c => c.id === _dragClientId);
  if (idx === -1) return;
  if (clients[idx].status === stageKey) return;
  const oldStage = clients[idx].status;
  clients[idx].status = stageKey;
  DB.setFiltered('clients', clients);
  renderPipeline();
  updateFollowupBadge();
  const stage = PIPELINE_STAGES.find(s => s.key === stageKey);
  toast(clients[idx].name + ' → ' + (stage ? stage.label : stageKey));
  _dragClientId = null;
}

// ============ TRANSACTIONS ============
var txAgentFilter = '';

function filterTxAgent(val) {
  txAgentFilter = val;
  renderTransactions();
}

function renderTransactions() {
  const transactions = DB.getFiltered('transactions');
  const clients = DB.getFiltered('clients');
  const properties = DB.getFiltered('properties');

  // Build agent list for filter dropdown
  const agents = [...new Set(transactions.map(t => {
    const p = properties.find(x => x.id === t.propertyId);
    return t.agent || p?.agent || '';
  }).filter(Boolean))];
  const agentSel = document.getElementById('txAgentFilter');
  if (agentSel) {
    const curVal = agentSel.value;
    agentSel.innerHTML = '<option value="">Tüm Danışmanlar</option>' +
      agents.map(a => `<option value="${a}"${curVal===a?' selected':''}>${a}</option>`).join('');
  }

  // Agent summary cards
  const agentStats = {};
  transactions.forEach(t => {
    const p = properties.find(x => x.id === t.propertyId);
    const agent = t.agent || (p?.agent) || 'Belirtilmemiş';
    if (!agentStats[agent]) agentStats[agent] = { count: 0, commission: 0, saleCount: 0, rentCount: 0 };
    agentStats[agent].count++;
    agentStats[agent].commission += parseFloat(t.commission || 0);
    if (t.type === 'sale') agentStats[agent].saleCount++;
    else agentStats[agent].rentCount++;
  });
  const summaryEl = document.getElementById('agentSummaryCards');
  if (summaryEl) {
    const sorted = Object.entries(agentStats).sort((a, b) => b[1].commission - a[1].commission);
    summaryEl.innerHTML = sorted.map(([name, s], i) => `
      <div class="stat-card ${i===0?'gold':i===1?'green':'blue'}" style="cursor:pointer" onclick="filterTxAgent('${name}');document.getElementById('txAgentFilter').value='${name}'">
        <div class="stat-icon">${i===0?'🥇':i===1?'🥈':'🥉'}</div>
        <div style="font-size:14px;font-weight:700;color:var(--text);margin-bottom:4px;white-space:normal;word-break:break-word">${name}</div>
        <div style="font-size:11px;color:var(--text3)">${s.count} işlem · ${s.saleCount} satış · ${s.rentCount} kira</div>
        <div style="font-size:18px;font-weight:700;color:var(--gold);margin-top:6px">${fmtCurrency(s.commission)}</div>
        <div style="font-size:10px;color:var(--text3);margin-top:2px">toplam komisyon</div>
      </div>
    `).join('') || '<div style="color:var(--text3);font-size:13px;padding:8px 0">Henüz işlem yok.</div>';
  }

  let filtered = transactions.filter(t => {
    const c = clients.find(x => x.id === t.clientId);
    const p = properties.find(x => x.id === t.propertyId);
    const q = currentFilter.transactions.toLowerCase();
    const agent = t.agent || p?.agent || '';
    const matchQ = !q || (c?.name||'').toLowerCase().includes(q) || (p?.title||'').toLowerCase().includes(q) || agent.toLowerCase().includes(q);
    const matchType = !txTypeFilter || t.type === txTypeFilter;
    const matchAgent = !txAgentFilter || agent === txAgentFilter;
    return matchQ && matchType && matchAgent;
  });

  const tbody = document.getElementById('transactionsTable');
  if (!filtered.length) {
    tbody.innerHTML = `<tr><td colspan="8"><div class="empty-state"><div class="empty-icon">💼</div><div class="empty-text">Henüz işlem yok.</div></div></td></tr>`;
    return;
  }

  tbody.innerHTML = filtered.sort((a,b) => new Date(b.date) - new Date(a.date)).map(t => {
    const c = clients.find(x => x.id === t.clientId);
    const p = properties.find(x => x.id === t.propertyId);
    const agent = t.agent || p?.agent || '—';
    const propPrice = p ? fmtCurrency(p.price) : '—';
    const txTypeLbl = t.type === 'sale' ? '🏠 Satış' : '🔑 Kiralık';
    return `<tr>
      <td>${t.date || '—'}</td>
      <td>${listingBadge(t.type)}</td>
      <td style="max-width:180px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis" title="${p?.title||''}">${p?.title || '—'}</td>
      <td style="color:var(--gold);font-weight:600">${propPrice}</td>
      <td><span style="background:var(--blue-dim);color:var(--blue);padding:2px 9px;border-radius:10px;font-size:11px;font-weight:600">${agent}</span></td>
      <td>${c?.name || '—'}</td>
      <td>${c?.phone ? phoneCell(c.phone) : '—'}</td>
      <td style="color:var(--green);font-weight:700">${fmtCurrency(t.commission)}</td>
      <td><div class="action-cell">
        <button class="btn-danger" onclick="deleteRecord('transactions', '${t.id}')">✕</button>
      </div></td>
    </tr>`;
  }).join('');
}

// ============ ACCOUNTING ============
var catBreakdown = function(records, color) {
  const map = {};
  records.forEach(a => {
    const cat = (a.description||'Diğer').split(' ')[0] || 'Diğer';
    map[cat] = (map[cat]||0) + parseFloat(a.amount||0);
  });
  const sorted = Object.entries(map).sort((a,b)=>b[1]-a[1]).slice(0,5);
  const maxCat = (sorted[0] && sorted[0][1]) ? sorted[0][1] : 1;
  if (!sorted.length) return '<div style="font-size:12px;color:var(--text3);padding:8px 0">Kayıt yok.</div>';
  return sorted.map(([cat, amt]) =>
    '<div class="acc-category-row">' +
      '<div>' +
        '<div class="acc-category-name">' + cat + '</div>' +
        '<div class="acc-category-bar-bg"><div class="acc-category-bar-fill" style="width:' + Math.round(amt/maxCat*100) + '%;background:' + color + '"></div></div>' +
      '</div>' +
      '<div class="acc-category-amount" style="color:' + color + '">' + fmtCurrency(amt) + '</div>' +
    '</div>'
  ).join('');
}
// ============ MUHASEBE RAPORLAMA ============
let accTab = 'monthly';       // 'monthly' | 'yearly' | 'all'
let accYear  = new Date().getFullYear();
let accMonth = new Date().getMonth(); // 0-based

const TR_MONTHS = ['Ocak','Şubat','Mart','Nisan','Mayıs','Haziran','Temmuz','Ağustos','Eylül','Ekim','Kasım','Aralık'];

function switchAccTab(tab, el) {
  accTab = tab;
  document.querySelectorAll('.acc-report-tab').forEach(t => t.classList.remove('active'));
  if (el) el.classList.add('active');
  renderAccounting();
}

function accPeriodShift(dir) {
  if (accTab === 'monthly') {
    accMonth += dir;
    if (accMonth < 0)  { accMonth = 11; accYear--; }
    if (accMonth > 11) { accMonth = 0;  accYear++; }
  } else if (accTab === 'yearly') {
    accYear += dir;
  }
  renderAccounting();
}

function accGoToday() {
  accYear  = new Date().getFullYear();
  accMonth = new Date().getMonth();
  renderAccounting();
}

function renderAccounting() {
  const all = DB.getFiltered('accounting');
  const periodNav = document.getElementById('accPeriodNav');
  const chartWrap  = document.getElementById('accChartWrap');
  const catGrid    = document.getElementById('accCategoryGrid');

  // ── Period label + nav visibility ──────────────────────────────────────────
  if (accTab === 'monthly') {
    if (periodNav) periodNav.style.display = 'flex';
    document.getElementById('accPeriodLabel').textContent = TR_MONTHS[accMonth] + ' ' + accYear;
    if (chartWrap) chartWrap.style.display = 'block';
    if (catGrid)   catGrid.style.display   = 'grid';
    document.getElementById('accChartTitle').textContent = accYear + ' Yılı Aylık Dağılım';
  } else if (accTab === 'yearly') {
    if (periodNav) periodNav.style.display = 'flex';
    document.getElementById('accPeriodLabel').textContent = accYear + ' Yılı';
    if (chartWrap) chartWrap.style.display = 'block';
    if (catGrid)   catGrid.style.display   = 'grid';
    document.getElementById('accChartTitle').textContent = accYear + ' Yılı Aylık Dağılım';
  } else {
    if (periodNav) periodNav.style.display = 'none';
    if (chartWrap) chartWrap.style.display = 'none';
    if (catGrid)   catGrid.style.display   = 'none';
  }

  // ── Filter records for current period ──────────────────────────────────────
  const prefix = accTab === 'monthly'
    ? (accYear + '-' + String(accMonth + 1).padStart(2, '0'))
    : accTab === 'yearly'
    ? String(accYear)
    : '';

  const periodRecords = prefix
    ? all.filter(a => a.date && a.date.startsWith(prefix))
    : all;

  // ── Summary cards ──────────────────────────────────────────────────────────
  const pIncome  = periodRecords.filter(a => a.type === 'income') .reduce((s,a) => s + parseFloat(a.amount||0), 0);
  const pExpense = periodRecords.filter(a => a.type === 'expense').reduce((s,a) => s + parseFloat(a.amount||0), 0);
  const pNet = pIncome - pExpense;

  const allIncome  = all.filter(a => a.type === 'income') .reduce((s,a) => s + parseFloat(a.amount||0), 0);
  const allExpense = all.filter(a => a.type === 'expense').reduce((s,a) => s + parseFloat(a.amount||0), 0);
  const allNet = allIncome - allExpense;

  const periodLabel = accTab === 'monthly' ? TR_MONTHS[accMonth] + ' ' + accYear
                    : accTab === 'yearly'  ? accYear + ' Yılı'
                    : 'Toplam';

  const summaryEl = document.getElementById('accountingSummary');
  if (summaryEl) summaryEl.innerHTML =
    '<div class="acc-summary-card income">' +
      '<div class="acc-summary-val green">' + fmtCurrency(pIncome) + '</div>' +
      '<div class="acc-summary-lbl">Gelir</div>' +
      '<div class="acc-summary-sub">' + periodLabel + ' · ' + periodRecords.filter(a=>a.type==='income').length + ' kayıt</div>' +
    '</div>' +
    '<div class="acc-summary-card expense">' +
      '<div class="acc-summary-val red">' + fmtCurrency(pExpense) + '</div>' +
      '<div class="acc-summary-lbl">Gider</div>' +
      '<div class="acc-summary-sub">' + periodLabel + ' · ' + periodRecords.filter(a=>a.type==='expense').length + ' kayıt</div>' +
    '</div>' +
    '<div class="acc-summary-card ' + (pNet >= 0 ? 'net-pos' : 'net-neg') + '">' +
      '<div class="acc-summary-val ' + (pNet >= 0 ? 'blue' : 'red') + '">' + (pNet >= 0 ? '+' : '') + fmtCurrency(pNet) + '</div>' +
      '<div class="acc-summary-lbl">Net Bakiye</div>' +
      '<div class="acc-summary-sub">Tüm Dönem: ' + (allNet >= 0 ? '+' : '') + fmtCurrency(allNet) + '</div>' +
    '</div>' +
    '<div class="acc-summary-card">' +
      '<div class="acc-summary-val">' + periodRecords.length + '</div>' +
      '<div class="acc-summary-lbl">Toplam Kayıt</div>' +
      '<div class="acc-summary-sub">Tüm dönem: ' + all.length + '</div>' +
    '</div>';

  // ── Bar Chart (12 months of selected year) ─────────────────────────────────
  if (accTab !== 'all' && chartWrap) {
    const chartData = TR_MONTHS.map((name, mi) => {
      const pfx = accYear + '-' + String(mi + 1).padStart(2, '0');
      const inc = all.filter(a => a.type === 'income'  && a.date && a.date.startsWith(pfx)).reduce((s,a) => s + parseFloat(a.amount||0), 0);
      const exp = all.filter(a => a.type === 'expense' && a.date && a.date.startsWith(pfx)).reduce((s,a) => s + parseFloat(a.amount||0), 0);
      return { name: name.slice(0,3), inc, exp };
    });
    const maxVal = Math.max(...chartData.map(d => Math.max(d.inc, d.exp)), 1);
    const barHTML = chartData.map((d, mi) => {
      const hInc = Math.round((d.inc / maxVal) * 100);
      const hExp = Math.round((d.exp / maxVal) * 100);
      const isActive = (accTab === 'monthly' && mi === accMonth) ? 'style="outline:2px solid var(--gold);outline-offset:2px;border-radius:3px"' : '';
      return '<div class="acc-bar-group" ' + isActive + ' onclick="accMonth=' + mi + ';if(accTab===\'yearly\')switchAccTab(\'monthly\',null);renderAccounting()" style="cursor:pointer">' +
        '<div class="acc-bar-wrap">' +
          '<div class="acc-bar income-bar" style="height:' + hInc + 'px" title="Gelir: ' + fmtCurrency(d.inc) + '"></div>' +
          '<div class="acc-bar expense-bar" style="height:' + hExp + 'px" title="Gider: ' + fmtCurrency(d.exp) + '"></div>' +
        '</div>' +
        '<div class="acc-bar-label">' + d.name + '</div>' +
      '</div>';
    }).join('');
    document.getElementById('accBarChart').innerHTML = barHTML;
  }

  // ── Category breakdown ─────────────────────────────────────────────────────
  if (accTab !== 'all' && catGrid) {
    const incRecords = periodRecords.filter(a => a.type === 'income');
    const expRecords = periodRecords.filter(a => a.type === 'expense');
    catGrid.innerHTML =
      '<div class="acc-category-card">' +
        '<div class="acc-category-title" style="color:var(--green)">💵 Gelir Kategorileri</div>' +
        catBreakdown(incRecords, 'var(--green)') +
      '</div>' +
      '<div class="acc-category-card">' +
        '<div class="acc-category-title" style="color:var(--red)">📤 Gider Kategorileri</div>' +
        catBreakdown(expRecords, 'var(--red)') +
      '</div>';
  }

  // ── Table ─────────────────────────────────────────────────────────────────
  const q = currentFilter.accounting ? currentFilter.accounting.toLowerCase() : '';
  let filtered = periodRecords.filter(a => {
    const matchQ = !q || (a.description||'').toLowerCase().includes(q) || (a.agent||'').toLowerCase().includes(q);
    const matchType = !accTypeFilter || a.type === accTypeFilter;
    return matchQ && matchType;
  });

  const tbody = document.getElementById('accountingTable');
  if (!filtered.length) {
    tbody.innerHTML = '<tr><td colspan="6"><div class="empty-state"><div class="empty-icon">💰</div><div class="empty-text">Bu dönemde kayıt bulunamadı.</div></div></td></tr>';
    return;
  }

  const sorted = filtered.sort((a,b) => new Date(b.date) - new Date(a.date));
  const fIncome  = sorted.filter(a=>a.type==='income') .reduce((s,a)=>s+parseFloat(a.amount||0),0);
  const fExpense = sorted.filter(a=>a.type==='expense').reduce((s,a)=>s+parseFloat(a.amount||0),0);
  const fNet = fIncome - fExpense;

  tbody.innerHTML = sorted.map(a =>
    '<tr>' +
    '<td>' + (a.date||'—') + '</td>' +
    '<td>' + (a.type==='income' ? '<span class="badge badge-green">Gelir</span>' : '<span class="badge badge-red">Gider</span>') + '</td>' +
    '<td>' + (a.description||'—') + '</td>' +
    '<td>' + (a.agent ? '<span style="background:var(--blue-dim);color:var(--blue);padding:2px 9px;border-radius:10px;font-size:11px;font-weight:600">' + a.agent + '</span>' : '—') + '</td>' +
    '<td style="font-weight:600;color:' + (a.type==='income'?'var(--green)':'var(--red)') + '">' + (a.type==='income'?'+':'-') + fmtCurrency(a.amount) + '</td>' +
    '<td><button type="button" class="btn-danger" onclick="deleteRecord(\'accounting\',\'' + a.id + '\')">✕</button></td>' +
    '</tr>'
  ).join('') +
  '<tr style="background:var(--surface2);border-top:2px solid var(--border2)">' +
    '<td colspan="2" style="font-size:11px;font-weight:600;color:var(--text3);text-transform:uppercase;letter-spacing:.5px">Dönem Toplamı</td>' +
    '<td style="font-size:12px;color:var(--text2)">' + sorted.length + ' kayıt</td>' +
    '<td></td>' +
    '<td style="font-weight:700;color:' + (fNet>=0?'var(--green)':'var(--red)') + '">' + (fNet>=0?'+':'-') + fmtCurrency(Math.abs(fNet)) + '</td>' +
    '<td></td>' +
  '</tr>';
}

// ── Export functions ──────────────────────────────────────────────────────────
function exportAccountingCSV() {
  const all = DB.getFiltered('accounting');
  const rows = [['Tarih','Tip','Açıklama','Danışman','Tutar']];
  all.sort((a,b)=>new Date(a.date)-new Date(b.date)).forEach(a => {
    rows.push([a.date||'', a.type==='income'?'Gelir':'Gider', a.description||'', a.agent||'', (a.type==='income'?'':'-')+(a.amount||0)]);
  });
  const csv = rows.map(r => r.map(v => '"'+String(v).replace(/"/g,'""')+'"').join(',')).join('\n');
  const blob = new Blob(['\ufeff'+csv], {type:'text/csv;charset=utf-8'});
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = 'muhasebe_raporu.csv';
  a.click();
}

function exportAccountingXLSX() {
  if (typeof XLSX === 'undefined') { toast('Excel kütüphanesi yüklenmedi', 'error'); return; }
  const all = DB.getFiltered('accounting').sort((a,b)=>new Date(a.date)-new Date(b.date));
  const rows = [['Tarih','Tip','Açıklama','Danışman','Tutar (₺)']];
  all.forEach(a => rows.push([a.date||'', a.type==='income'?'Gelir':'Gider', a.description||'', a.agent||'', parseFloat(a.amount||0)*(a.type==='income'?1:-1)]));
  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws['!cols'] = [{wch:12},{wch:8},{wch:30},{wch:20},{wch:14}];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Muhasebe');
  XLSX.writeFile(wb, 'muhasebe_raporu.xlsx');
  toast('Excel raporu indirildi!', 'info');
}

function exportFullBackup() {
  const payload = getFullBackupPayload ? getFullBackupPayload() : { exportedAt: new Date().toISOString(), version: 'estateflow-crm-v6', data: {} };

  const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json;charset=utf-8' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = 'estateflow_yedek_' + new Date().toISOString().slice(0,10) + '.json';
  a.click();
  URL.revokeObjectURL(a.href);
  if (typeof logBackupHistory === 'function') logBackupHistory('local');
  toast('Tüm verilerin yedeği indirildi.', 'success');
}

function handleBackupRestore(file) {
  const input = document.getElementById('backupRestoreInput');
  if (!file) return;
  const reader = new FileReader();
  reader.onload = function(e) {
    try {
      const payload = JSON.parse(e.target.result);
      if (!payload || !payload.data || typeof payload.data !== 'object') throw new Error('Geçersiz yedek dosyası');
      if (!confirm('Bu yedek yüklendiğinde mevcut kayıtların üzerine yazılacaktır. Devam edilsin mi?')) {
        if (input) input.value = '';
        return;
      }

      Object.keys(payload.data).forEach(function(key) {
        if (key.indexOf('ef_data_') === 0) {
          const dbKey = key.replace('ef_data_', '');
          if (EF_DATA_KEYS.indexOf(dbKey) > -1) {
            try { DB.set(dbKey, JSON.parse(payload.data[key] || '[]')); }
            catch (_) { DB.set(dbKey, []); }
          }
          return;
        }
        localStorage.setItem(key, payload.data[key]);
      });

      if (input) input.value = '';
      clearStaleDismissals();
      updateFollowupBadge();
      updateAlertsBadge();
      updateDemandsBadge();
      renderPage(currentPage);
      toast('Yedek başarıyla geri yüklendi.', 'success');
    } catch (err) {
      if (input) input.value = '';
      toast('Yedek yüklenemedi: ' + err.message, 'error');
    }
  };
  reader.readAsText(file, 'utf-8');
}

// ============ MODALS ============
function showClientModal(existingId) {
  const existing = existingId ? DB.getFiltered('clients').find(c => c.id === existingId) : null;
  const v = existing || {};
  openModal(existing ? 'Müşteriyi Düzenle' : 'Yeni Müşteri Ekle', `
    <div class="form-grid">
      <div class="form-group"><label>Ad Soyad *</label><input id="f_name" value="${v.name||''}" placeholder="Ad Soyad"></div>
      <div class="form-group"><label>Telefon</label><input id="f_phone" value="${v.phone||''}" placeholder="+90 555 123 4567"></div>
      <div class="form-group"><label>Talep Türü</label>
        <select id="f_demand">${[['buy','Satın Al'],['rent','Kira']].map(([val,lbl])=>`<option value="${val}"${v.demand===val?' selected':''}>${lbl}</option>`).join('')}</select></div>
      <div class="form-group"><label>Tercih Edilen Lokasyon</label><input id="f_location" value="${v.location||''}" placeholder="İlçe, Şehir"></div>
      <div class="form-group"><label>Bütçe (₺)</label><input id="f_budget" type="text" inputmode="numeric" value="${formatMoneyInput(v.budget||'')}" placeholder="0"></div>
      <div class="form-group"><label>Oda Sayısı</label><input id="f_rooms" value="${v.rooms||''}" placeholder="örn. 3+1"></div>
      <div class="form-group"><label>Metrekare (m²)</label><input id="f_sqm" type="number" value="${v.sqm||''}" placeholder="örn. 120"></div>
      <div class="form-group"><label>Müşteri Kaynağı</label>
        <select id="f_source">${[['Sahibinden','Sahibinden'],['Instagram','Instagram'],['referral','Tavsiye'],['signboard','Tabela'],['other','Diğer']].map(([val,lbl])=>`<option value="${val}"${v.source===val?' selected':''}>${lbl}</option>`).join('')}</select></div>
      <div class="form-group"><label>Durum</label>
        <select id="f_status">${[['new','Yeni'],['contacted','İletişim Kuruldu'],['property shown','İlan Gösterildi'],['negotiation','Müzakere'],['closed','Kapandı']].map(([val,lbl])=>`<option value="${val}"${v.status===val?' selected':''}>${lbl}</option>`).join('')}</select></div>
      <div class="form-group"><label>Doğum Tarihi</label><input id="f_birthday" type="date" value="${v.birthday||''}"></div>
      <div class="form-group"><label>İlk Görüşme Tarihi</label><input id="f_firstMeeting" type="date" value="${v.firstMeeting||''}"></div>
      <div class="form-group"><label>Son Görüşme Tarihi</label><input id="f_lastMeeting" type="date" value="${v.lastMeeting||''}"></div>
      <div class="form-group full"><label>Notlar</label><textarea id="f_notes" placeholder="Notlar…">${v.notes||''}</textarea></div>
    </div>

    <!-- Görüşme Geçmişi -->
    <div class="section-divider">📅 Görüşme Geçmişi</div>
    <div id="meetingLogContainer"></div>
    <div style="display:flex;gap:8px;margin-top:8px">
      <input type="date" id="f_newMeetingDate" style="flex:0.35;background:var(--surface2);border:1px solid var(--border2);color:var(--text);border-radius:6px;padding:6px 8px;font-family:inherit;font-size:12px">
      <input type="text" id="f_newMeetingNote" placeholder="Görüşme notu…" style="flex:0.65;background:var(--surface2);border:1px solid var(--border2);color:var(--text);border-radius:6px;padding:6px 10px;font-family:inherit;font-size:12px">
      <button type="button" class="btn-add-phone" onclick="addMeetingEntry()" style="white-space:nowrap">+ Ekle</button>
    </div>

    <div class="form-actions">
      <button type="button" class="btn-secondary" onclick="closeModal()">İptal</button>
      <button type="button" class="btn-primary" onclick="saveClient('${existingId||''}')">${existing ? 'Güncelle' : 'Müşteri Ekle'}</button>
    </div>`);
}

function editClient(id) { showClientModal(id); }

// Initialize meeting log after client modal opens
const _origShowClientModal = showClientModal;
showClientModal = function(existingId) {
  const existing = existingId ? DB.getFiltered('clients').find(c => c.id === existingId) : null;
  initMeetingLog(existing ? existing.meetingLog : []);
  _origShowClientModal(existingId);
  setTimeout(function() { renderMeetingLog(); bindMoneyInputsById(['f_budget']); }, 40);
};

function saveClient(existingId) {
  const name = document.getElementById('f_name').value.trim();
  if (!name) { toast('Ad alanı zorunludur', 'error'); return; }
  const clients = DB.getFiltered('clients');
  const rec = {
    id: existingId || DB.genId(),
    name,
    phone: document.getElementById('f_phone').value.trim(),
    demand: document.getElementById('f_demand').value,
    location: document.getElementById('f_location').value.trim(),
    budget: getMoneyRawById('f_budget'),
    rooms: document.getElementById('f_rooms').value.trim(),
    sqm:   document.getElementById('f_sqm') ? document.getElementById('f_sqm').value : '',
    source: document.getElementById('f_source').value,
    status: document.getElementById('f_status').value,
    notes: document.getElementById('f_notes').value.trim(),
    birthday: document.getElementById('f_birthday') ? document.getElementById('f_birthday').value : '',
    firstMeeting: document.getElementById('f_firstMeeting') ? document.getElementById('f_firstMeeting').value : '',
    lastMeeting:  document.getElementById('f_lastMeeting')  ? document.getElementById('f_lastMeeting').value  : '',
    meetingLog:   _meetingLog.slice(),
    createdAt: existingId ? (clients.find(c=>c.id===existingId)?.createdAt || Date.now()) : Date.now(),
    followupsDone: existingId ? (clients.find(c=>c.id===existingId)?.followupsDone || []) : [],
  };
  if (!existingId && !rec.ownerId) { var _cu = getCurrentUser(); if (_cu) rec.ownerId = _cu.id; }
  const idx = clients.findIndex(c => c.id === existingId);
  if (idx > -1) clients[idx] = rec; else clients.push(rec);
  DB.setFiltered('clients', clients);
  closeModal();
  renderPage(currentPage);
  updateFollowupBadge();
  updateAlertsBadge();
  toast(existingId ? 'Müşteri güncellendi!' : 'Müşteri eklendi!');
}

// Temp storage for links/files being edited in modal
let _modalLinks = [];
let _modalFiles = [];
let _modalOwnerPhones = [];  // multiple owner phones

function showPropertyModal(existingId) {
  const existing = existingId ? DB.getFiltered('properties').find(p => p.id === existingId) : null;
  const v = existing || {};
  const agents = [...new Set(DB.getFiltered('properties').map(p => p.agent).filter(Boolean))];

  // Init temp link/file/phone state from existing data
  _modalLinks = (v.links || []).map(l => ({...l}));
  _modalFiles = (v.files || []).map(f => ({...f}));
  // ownerPhones: prefer array, fall back to legacy ownerPhone string
  const existingPhones = v.ownerPhones && v.ownerPhones.length
    ? v.ownerPhones.map(p => ({...p}))
    : (v.ownerPhone ? [{ label: '', number: v.ownerPhone }] : []);
  _modalOwnerPhones = existingPhones;

  // Make modal wide
  document.querySelector('.modal')?.classList.add('modal-wide');

  openModal(existing ? 'İlanı Düzenle' : 'Yeni İlan Ekle', `
    <div class="form-grid">
      <div class="form-group full"><label>İlan Başlığı *</label><input id="f_title" value="${v.title||''}" placeholder="Kadıköy'de 3+1 Daire"></div>
      <div class="form-group"><label>Gayrimenkul Tipi</label>
        <select id="f_type">${[['apartment','Daire'],['villa','Villa'],['land','Arsa'],['commercial','Ticari'],['A1','A1'],['A2','A2'],['A3','A3'],['A4','A4'],['B1','B1'],['B2','B2'],['B3','B3'],['B4','B4'],['G1','G1'],['G2','G2'],['ara-blok','Ara Blok'],['GD1','GD1'],['GD2','GD2'],['GD3','GD3'],['is-hani','İş Hanı Bloğu'],['carsi','Çarşı Bloğu']].map(([val,lbl])=>`<option value="${val}"${v.type===val?' selected':''}>${lbl}</option>`).join('')}</select></div>
      <div class="form-group" id="doorNumberGroup" style="display:flex">
        <label>Kapı No</label>
        <input id="f_doorNumber" value="${v.doorNumber||''}" placeholder="örn. 12" list="doorNumList">
        <datalist id="doorNumList">${Array.from({length:100},(_,i)=>`<option value="${i+1}">`).join('')}</datalist>
      </div>
      <div class="form-group"><label>İlan Türü</label>
        <select id="f_listingType">${[['sale','Satış'],['rent','Kiralık']].map(([val,lbl])=>`<option value="${val}"${v.listingType===val?' selected':''}>${lbl}</option>`).join('')}</select></div>
      <div class="form-group"><label>Lokasyon</label><input id="f_location" value="${v.location||''}" placeholder="Kadıköy, İstanbul"></div>
      <div class="form-group"><label>Metrekare</label><input id="f_sqm" type="number" value="${v.sqm||''}" placeholder="120"></div>
      <div class="form-group"><label>Oda Sayısı</label><input id="f_rooms" value="${v.rooms||''}" placeholder="3+1"></div>
      <div class="form-group"><label>Fiyat (₺)</label><input id="f_price" type="text" inputmode="numeric" value="${formatMoneyInput(v.price||'')}" placeholder="0"></div>
      <div class="form-group"><label>Mal Sahibi Adı</label><input id="f_ownerName" value="${v.ownerName||''}" placeholder="Mal Sahibi"></div>
      <div class="form-group full">
        <label>Mal Sahibi Telefon Numaraları</label>
        <div id="ownerPhonesContainer"></div>
        <button type="button" class="btn-add-phone" onclick="addOwnerPhone()">+ Numara Ekle</button>
      </div>
      <div class="form-group"><label>Sorumlu Danışman</label><input id="f_agent" value="${v.agent||''}" placeholder="Danışman adı" list="agentList">
        <datalist id="agentList">${agents.map(a=>`<option value="${a}">`).join('')}</datalist></div>
      <div class="form-group"><label>Mal Sahibi Doğum Tarihi</label><input id="f_ownerBirthday" type="date" value="${v.ownerBirthday||''}"></div>
      <div class="form-group"><label>Yetkilendirme Bitiş Tarihi</label><input id="f_contractEnd" type="date" value="${v.contractEnd||''}"></div>
      <div class="form-group"><label>İlan Durumu</label>
        <select id="f_status">${[['active','Aktif'],['sold','Satıldı'],['rented','Kiralandı']].map(([val,lbl])=>`<option value="${val}"${v.status===val?' selected':''}>${lbl}</option>`).join('')}</select></div>
    </div>

    <!-- LINKS SECTION -->
    <div class="section-divider">🔗 Bağlantılar / Linkler</div>
    <div id="linksContainer"></div>
    <button type="button" class="btn-add-link" onclick="addModalLink()">+ Bağlantı Ekle</button>

    <!-- FILES SECTION -->
    <div class="section-divider">📎 Dosyalar &amp; Fotoğraflar (Tapu, Kontrat, vb.)</div>
    <div class="file-drop-zone" id="fileDropZone">
      <input type="file" id="fileInput" accept="image/*,.pdf,.doc,.docx" multiple>
      <div class="file-drop-zone-text">📎 Fotoğraf, PDF veya belge yükleyin (sürükle-bırak veya tıkla) · maks 4MB/dosya</div>
    </div>
    <div class="file-chips" id="filesContainer"></div>

    <div class="form-actions">
      <button type="button" class="btn-secondary" onclick="closeModal()">İptal</button>
      <button type="button" class="btn-primary" onclick="saveProperty('${existingId||''}')">${existing ? 'Güncelle' : 'İlan Ekle'}</button>
    </div>`);

  // Render existing links & files after modal opens
  setTimeout(() => {
    renderModalLinks();
    renderModalFiles();
    renderOwnerPhones();
    // File drop zone DnD
    const dz = document.getElementById('fileDropZone');
    const fileInput = document.getElementById('fileInput');
    if (dz) {
      dz.addEventListener('dragover', e => { e.preventDefault(); dz.classList.add('drag-over'); });
      dz.addEventListener('dragleave', () => dz.classList.remove('drag-over'));
      dz.addEventListener('drop', e => {
        e.preventDefault(); dz.classList.remove('drag-over');
        handleModalFiles(e.dataTransfer.files);
      });
      // Click to upload
      dz.addEventListener('click', e => {
        if (e.target !== fileInput) {
          fileInput.click();
        }
      });
    }
    // Ensure file input change event works
    if (fileInput) {
      fileInput.addEventListener('change', e => {
        handleModalFiles(e.target.files);
        e.target.value = ''; // Reset to allow same file selection
      });
    }
    bindMoneyInputsById(['f_price']);
  }, 40);
}

// ── Link helpers ──────────────────────────────────────────
function renderModalLinks() {
  const container = document.getElementById('linksContainer');
  if (!container) return;
  if (!_modalLinks.length) {
    container.innerHTML = '<div style="font-size:12px;color:var(--text3);padding:4px 0 8px">Henüz bağlantı eklenmedi.</div>';
    return;
  }
  container.innerHTML = _modalLinks.map((l, i) => `
    <div class="link-row">
      <input placeholder="Başlık (örn: Sahibinden İlanı)" value="${l.title||''}"
        oninput="_modalLinks[${i}].title=this.value" style="flex:0.4">
      <input placeholder="https://…" value="${l.url||''}"
        oninput="_modalLinks[${i}].url=this.value" style="flex:0.6">
      <button class="btn-rm" onclick="removeModalLink(${i})">✕</button>
    </div>`).join('');
}

function addModalLink() {
  _modalLinks.push({ title: '', url: '' });
  renderModalLinks();
  // Focus last url input
  setTimeout(() => {
    const inputs = document.querySelectorAll('#linksContainer .link-row input');
    if (inputs.length) inputs[inputs.length - 2].focus();
  }, 30);
}

function removeModalLink(i) {
  _modalLinks.splice(i, 1);
  renderModalLinks();
}

// ── Owner phone helpers ───────────────────────────────────
function renderOwnerPhones() {
  const container = document.getElementById('ownerPhonesContainer');
  if (!container) return;
  if (!_modalOwnerPhones.length) {
    container.innerHTML = '<div style="font-size:12px;color:var(--text3);padding:4px 0 6px">Henüz numara eklenmedi.</div>';
    return;
  }
  container.innerHTML = _modalOwnerPhones.map((p, i) => `
    <div class="phone-row">
      <input placeholder="Etiket (örn: Cep, İş, Ev)" value="${p.label||''}"
        oninput="_modalOwnerPhones[${i}].label=this.value" style="flex:0.35;min-width:80px">
      <input placeholder="+90 555 123 4567" value="${p.number||''}" type="tel"
        oninput="_modalOwnerPhones[${i}].number=this.value" style="flex:0.65">
      <button class="btn-rm" onclick="removeOwnerPhone(${i})">✕</button>
    </div>`).join('');
}

function addOwnerPhone() {
  _modalOwnerPhones.push({ label: '', number: '' });
  renderOwnerPhones();
  setTimeout(() => {
    const rows = document.querySelectorAll('#ownerPhonesContainer .phone-row input[type="tel"]');
    if (rows.length) rows[rows.length - 1].focus();
  }, 30);
}

function removeOwnerPhone(i) {
  _modalOwnerPhones.splice(i, 1);
  renderOwnerPhones();
}


// ── File helpers ──────────────────────────────────────────
function handleModalFiles(fileList) {
  if (!fileList || !fileList.length) return;
  const MAX_FILE_SIZE = 4 * 1024 * 1024; // 4MB per file
  let processedCount = 0;
  const totalFiles = fileList.length;

  Array.from(fileList).forEach(file => {
    if (file.size > MAX_FILE_SIZE) {
      toast(`${file.name} çok büyük (maks 4MB)`, 'error');
      processedCount++;
      return;
    }
    const reader = new FileReader();
    reader.onload = (e) => {
      const alreadyExists = _modalFiles.some(function(x){ return x.name === file.name && x.size === file.size && x.data === e.target.result; });
      if (alreadyExists) { processedCount++; if (processedCount === totalFiles) renderModalFiles(); return; }
      _modalFiles.push({
        id: Date.now().toString(36) + Math.random().toString(36).slice(2,5),
        name: file.name,
        type: file.type || 'application/octet-stream',
        size: file.size,
        data: e.target.result,   // base64 data URL
      });
      processedCount++;
      renderModalFiles();
      if (processedCount === totalFiles) {
        toast(`${_modalFiles.length} dosya yüklendi`, 'success');
      }
    };
    reader.onerror = () => {
      toast(`${file.name} okunurken hata oluştu`, 'error');
      processedCount++;
    };
    reader.readAsDataURL(file);
  });
}

function renderModalFiles() {
  const container = document.getElementById('filesContainer');
  if (!container) return;
  if (!_modalFiles.length) {
    container.innerHTML = '';
    return;
  }
  container.innerHTML = _modalFiles.map((f, i) => {
    const isImg = isImageFile(f);
    const thumb = isImg
      ? `<img class="file-chip-thumb" src="${f.data}" alt="${f.name}">`
      : `<div class="file-chip-doc">${fileIcon(f.type)}</div>`;
    const kb = (f.size / 1024).toFixed(0);
    return `<div class="file-chip">
      ${thumb}
      <div class="file-chip-info">
        <div class="file-chip-name" title="${f.name}">${f.name}</div>
        <div class="file-chip-size">${kb} KB</div>
      </div>
      <button class="file-chip-rm" onclick="removeModalFile(${i})" title="Kaldır">✕</button>
    </div>`;
  }).join('');
}

function removeModalFile(i) {
  _modalFiles.splice(i, 1);
  renderModalFiles();
}

function fileIcon(type) {
  if (!type) return '📄';
  if (type.includes('pdf'))  return '📋';
  if (type.includes('word') || type.includes('doc')) return '📝';
  if (type.includes('sheet') || type.includes('excel')) return '📊';
  if (type.includes('image')) return '🖼️';
  return '📄';
}


// Show/hide door number field based on property type



function editProperty(id) { showPropertyModal(id); }

function saveProperty(existingId) {
  const title = document.getElementById('f_title').value.trim();
  if (!title) { toast('Başlık alanı zorunludur', 'error'); return; }
  const properties = DB.getFiltered('properties');

  // Collect & validate links
  const links = _modalLinks
    .map(l => ({ title: l.title.trim(), url: l.url.trim() }))
    .filter(l => l.url);

  const rec = {
    id: existingId || DB.genId(),
    title,
    type: document.getElementById('f_type').value,
    doorNumber: document.getElementById('f_doorNumber') ? document.getElementById('f_doorNumber').value.trim() : '',
    listingType: document.getElementById('f_listingType').value,
    location: document.getElementById('f_location').value.trim(),
    sqm: document.getElementById('f_sqm').value,
    rooms: document.getElementById('f_rooms').value.trim(),
    price: getMoneyRawById('f_price'),
    ownerName: document.getElementById('f_ownerName').value.trim(),
    ownerPhones: _modalOwnerPhones.filter(p => p.number.trim()),
    ownerPhone: (_modalOwnerPhones.find(p => p.number.trim()) || {}).number || '',  // legacy compat
    agent: document.getElementById('f_agent').value.trim(),
    status: document.getElementById('f_status').value,
    ownerBirthday: document.getElementById('f_ownerBirthday') ? document.getElementById('f_ownerBirthday').value : '',
    contractEnd: document.getElementById('f_contractEnd') ? document.getElementById('f_contractEnd').value : '',
    links,
    files: _modalFiles,
    createdAt: existingId ? (properties.find(p=>p.id===existingId)?.createdAt || Date.now()) : Date.now(),
  };
  if (!existingId && !rec.ownerId) { var _cu=getCurrentUser(); if(_cu) rec.ownerId=_cu.id; }
  const idx = properties.findIndex(p => p.id === existingId);
  if (idx > -1) properties[idx] = rec; else properties.push(rec);
  DB.setFiltered('properties', properties);

  // Reset modal wide class
  document.querySelector('.modal')?.classList.remove('modal-wide');
  closeModal();
  renderPage(currentPage);
  // Yeni ilan veya güncellenen aktif ilan için eşleşme kontrolü
  if (rec.status === 'active') checkDemandMatches(rec);
  updateAlertsBadge();
  updateDemandsBadge();
  toast(existingId ? 'İlan güncellendi!' : 'İlan eklendi!');
}

function showShowingModal(existingId) {
  const existing = existingId ? DB.getFiltered('showings').find(s => s.id === existingId) : null;
  const v = existing || {};
  const clients = DB.getFiltered('clients');
  const properties = DB.getFiltered('properties').filter(p => p.status === 'active' || (existing && p.id === existing.propertyId));

  // Pre-fill phone if editing
  const prePhone = v.clientPhone || (v.clientId ? (clients.find(c=>c.id===v.clientId)?.phone||'') : '');

  openModal(existing ? 'Gösterimi Düzenle' : 'Gösterim Ekle', `
    <div class="form-grid">
      <div class="form-group"><label>Müşteri *</label>
        <select id="f_clientId" onchange="onShowingClientChange(this.value)">
          <option value="">Müşteri seçin…</option>
          ${clients.map(c=>`<option value="${c.id}" ${v.clientId===c.id?'selected':''}>${c.name}${c.phone?' · '+c.phone:''}</option>`).join('')}
        </select>
      </div>
      <div class="form-group"><label>Müşteri Telefonu</label>
        <input id="f_clientPhone" placeholder="Otomatik veya manuel girin" value="${prePhone}">
      </div>
      <div class="form-group"><label>İlan *</label>
        <select id="f_propertyId"><option value="">İlan seçin…</option>${properties.map(p=>`<option value="${p.id}" ${v.propertyId===p.id?'selected':''}>${p.title}</option>`).join('')}</select>
      </div>
      <div class="form-group"><label>Tarih *</label>
        <input id="f_date" type="date" value="${v.date || new Date().toISOString().split('T')[0]}">
      </div>
      <div class="form-group"><label>Sonuç</label>
        <select id="f_result">
          ${[['interested','İlgili'],['thinking','Düşünüyor'],['rejected','Reddetti']].map(([val,lbl])=>`<option value="${val}" ${v.result===val?'selected':''}>${lbl}</option>`).join('')}
        </select>
      </div>
      <div class="form-group"><label>Notlar</label>
        <input id="f_notes" placeholder="Gösterim notları…" value="${v.notes||''}">
      </div>
    </div>
    <div class="form-actions">
      <button type="button" class="btn-secondary" onclick="closeModal()">İptal</button>
      <button type="button" class="btn-primary" onclick="saveShowing('${existingId||''}')">${existing ? 'Güncelle' : 'Gösterim Ekle'}</button>
    </div>`);
}

function onShowingClientChange(clientId) {
  const phoneEl = document.getElementById('f_clientPhone');
  if (!phoneEl) return;
  if (!clientId) { phoneEl.value = ''; return; }
  const c = DB.getFiltered('clients').find(x => x.id === clientId);
  if (c && c.phone) phoneEl.value = c.phone;
}

function editShowing(id) { showShowingModal(id); }

function saveShowing(existingId) {
  const clientId = document.getElementById('f_clientId').value;
  const propertyId = document.getElementById('f_propertyId').value;
  if (!clientId || !propertyId) { toast('Müşteri ve ilan seçilmesi zorunludur', 'error'); return; }

  const showings = DB.getFiltered('showings');
  const rec = {
    id: existingId || DB.genId(),
    clientId,
    propertyId,
    clientPhone: document.getElementById('f_clientPhone')?.value.trim() || '',
    date: document.getElementById('f_date').value,
    result: document.getElementById('f_result').value,
    notes: document.getElementById('f_notes')?.value.trim() || '',
  };

  if (!rec.ownerId) { var _cu=getCurrentUser(); if(_cu) rec.ownerId=_cu.id; }
  if (existingId) {
    const idx = showings.findIndex(s => s.id === existingId);
    if (idx > -1) showings[idx] = rec; else showings.push(rec);
  } else {
    showings.push(rec);
  }
  DB.setFiltered('showings', showings);

  // Auto-reset followup tracking for this client (only on new showing)
  if (!existingId) {
    const clients = DB.getFiltered('clients');
    const idx = clients.findIndex(c => c.id === clientId);
    if (idx > -1) {
      clients[idx].followupsDone = [];
      clients[idx].status = 'property shown';
      DB.setFiltered('clients', clients);
    }
  }

  closeModal();
  renderPage(currentPage);
  updateFollowupBadge();
  toast(existingId ? 'Gösterim güncellendi!' : 'Gösterim kaydedildi! Takip hatırlatıcıları ayarlandı (2., 5., 10. gün).');
}

function showTransactionModal() {
  const clients = DB.getFiltered('clients');
  const properties = DB.getFiltered('properties');
  // Build unique agent list from properties
  const agents = [...new Set(properties.map(p => p.agent).filter(Boolean))];
  openModal('İşlem Ekle', `
    <div class="form-grid">
      <div class="form-group"><label>Tarih *</label><input id="f_date" type="date" value="${new Date().toISOString().split('T')[0]}"></div>
      <div class="form-group"><label>İşlem Türü</label>
        <select id="f_type"><option value="sale">Satış</option><option value="rental">Kiralık</option></select></div>
      <div class="form-group"><label>İlan</label>
        <select id="f_propertyId" onchange="onTxPropertyChange(this.value)"><option value="">İlan seçin…</option>${properties.map(p=>`<option value="${p.id}">${p.title}</option>`).join('')}</select></div>
      <div class="form-group"><label>Müşteri</label>
        <select id="f_clientId"><option value="">Müşteri seçin…</option>${clients.map(c=>`<option value="${c.id}">${c.name}</option>`).join('')}</select></div>
      <div class="form-group"><label>Sorumlu Danışman</label>
        <select id="f_txAgent">
          <option value="">— Listeden seç —</option>
          ${getAdvisors().map(a=>`<option value="${a.name}">${a.name}${a.phone?' · '+a.phone:''}</option>`).join('')}
          ${agents.filter(ag => !getAdvisors().find(a=>a.name===ag)).map(a=>`<option value="${a}">${a} (geçmiş)</option>`).join('')}
        </select>
      </div>
      <div class="form-group"><label>veya Manuel Giriş</label>
        <input id="f_txAgentManual" placeholder="Listede yoksa yaz…" list="txAgentListManual">
        <datalist id="txAgentListManual">${agents.map(a=>`<option value="${a}">`).join('')}</datalist>
      </div>
      <div class="form-group"><label>Komisyon Tutarı (₺)</label><input id="f_commission" type="number" placeholder="0"></div>
    </div>
    <div class="form-actions">
      <button type="button" class="btn-secondary" onclick="closeModal()">İptal</button>
      <button type="button" class="btn-primary" onclick="saveTransaction()">İşlem Ekle</button>
    </div>`);
}

function onTxPropertyChange(propId) {
  if (!propId) return;
  const p = DB.getFiltered('properties').find(x => x.id === propId);
  if (p && p.agent) {
    const agentEl = document.getElementById('f_txAgent');
    if (agentEl && !agentEl.value) agentEl.value = p.agent;
  }
}

function saveTransaction() {
  const date = document.getElementById('f_date').value;
  if (!date) { toast('Tarih alanı zorunludur', 'error'); return; }
  const transactions = DB.getFiltered('transactions');
  const commission   = document.getElementById('f_commission').value;
  const txType       = document.getElementById('f_type').value;
  const propertyId   = document.getElementById('f_propertyId').value;
  const clientId     = document.getElementById('f_clientId').value;
  const txAgentSel   = document.getElementById('f_txAgent') ? document.getElementById('f_txAgent').value.trim() : '';
  const txAgentMan   = document.getElementById('f_txAgentManual') ? document.getElementById('f_txAgentManual').value.trim() : '';
  const txAgent      = txAgentMan || txAgentSel;

  const rec = {
    id: DB.genId(), date, type: txType,
    propertyId, clientId, commission,
    agent: txAgent,
  };
  if (!rec.ownerId) { var _cu=getCurrentUser(); if(_cu) rec.ownerId=_cu.id; }
  transactions.push(rec);
  DB.setFiltered('transactions', transactions);

  // Muhasebe entegrasyonu — komisyon tutarı otomatik gelir olarak ekle
  if (commission && parseFloat(commission) > 0) {
    const property = DB.getFiltered('properties').find(p => p.id === propertyId);
    const client   = DB.getFiltered('clients').find(c => c.id === clientId);
    const typeLabel = txType === 'sale' ? 'Satış' : 'Kiralık';
    const propName  = property ? property.title : 'İlan';
    const clientName = client ? client.name : '';
    const desc = typeLabel + ' komisyonu — ' + propName + (clientName ? ' (' + clientName + ')' : '');

    const accounting = DB.getFiltered('accounting');
    const _cuTx = getCurrentUser();
    accounting.push({
      id: DB.genId(), date, type: 'income',
      agent: txAgent,
      description: desc,
      amount: commission,
      sourceType: 'transaction',
      sourceId: rec.id,
      ownerId: _cuTx ? _cuTx.id : null,
    });
    DB.setFiltered('accounting', accounting);
    toast('İşlem kaydedildi ve muhasebe\'ye gelir olarak eklendi!', 'success');
  } else {
    toast('İşlem kaydedildi!');
  }

  closeModal();
  renderPage(currentPage);
}

function showAccountingModal() {
  const advisors = getAdvisors();
  openModal('Muhasebe Kaydı Ekle', `
    <div class="form-grid">
      <div class="form-group"><label>Tarih *</label><input id="f_date" type="date" value="${new Date().toISOString().split('T')[0]}"></div>
      <div class="form-group"><label>Tip</label>
        <select id="f_type"><option value="income">Gelir</option><option value="expense">Gider</option></select></div>
      <div class="form-group full"><label>İşlemi Yapan Danışman</label><input id="f_accountAgent" list="accountAgentList" placeholder="Danışman adı"></div>
      <datalist id="accountAgentList">${advisors.map(a => `<option value="${a.name}">`).join('')}</datalist>
      <div class="form-group full"><label>Açıklama *</label><input id="f_desc" placeholder="Açıklama…"></div>
      <div class="form-group full"><label>Tutar (₺) *</label><input id="f_amount" type="number" placeholder="0"></div>
    </div>
    <div class="form-actions">
      <button type="button" class="btn-secondary" onclick="closeModal()">İptal</button>
      <button type="button" class="btn-primary" onclick="saveAccounting()">Kayıt Ekle</button>
    </div>`);
}

function saveAccounting() {
  const desc = document.getElementById('f_desc').value.trim();
  const amount = document.getElementById('f_amount').value;
  if (!desc || !amount) { toast('Açıklama ve tutar zorunludur', 'error'); return; }
  const accounting = DB.getFiltered('accounting');
  const _cuAcc = getCurrentUser();
  accounting.push({
    id: DB.genId(),
    date: document.getElementById('f_date').value,
    type: document.getElementById('f_type').value,
    agent: document.getElementById('f_accountAgent').value.trim(),
    description: desc,
    amount,
    ownerId: _cuAcc ? _cuAcc.id : null,
  });
  DB.setFiltered('accounting', accounting);
  closeModal();
  renderPage(currentPage);
  toast('Kayıt eklendi!');
}

// ============ DELETE ============
function deleteRecord(type, id) {
  if (!confirm('Bu kaydı kalıcı olarak silmek istediğinizden emin misiniz?')) return;
  // Yetki kontrolü: admin olmayan kullanıcı sadece kendi kaydını silebilir
  var _cu = getCurrentUser();
  if (_cu && _cu.role !== 'admin') {
    var _rec = DB.getFiltered(type).find(function(r){ return r.id === id; });
    if (_rec && _rec.ownerId && _rec.ownerId !== _cu.id) {
      // Supervisor kendi altındaki kullanıcıların kayıtlarını silebilir
      if (_cu.role === 'supervisor') {
        var _visIds = getVisibleUserIds();
        if (_visIds.indexOf(_rec.ownerId) === -1) { toast('Bu kaydı silme yetkiniz yok.', 'error'); return; }
      } else {
        toast('Bu kaydı silme yetkiniz yok.', 'error'); return;
      }
    }
  }
  const data = DB.getFiltered(type).filter(r => r.id !== id);
  DB.setFiltered(type, data);
  // Silme sonrası doğrula — kayıt hala varsa hata ver
  const check = DB.getFiltered(type).find(r => r.id === id);
  if (check) {
    toast('Silme başarısız! Depolama hatası.', 'error');
    return;
  }
  renderPage(currentPage);
  updateFollowupBadge();
  updateAlertsBadge();
  if (type === 'demands') updateDemandsBadge();
  toast('Kayıt silindi.', 'info');
}

// ============ HELPERS ============
function fmtCurrency(val) {
  const raw = parseFloat(val) || 0;
  const n = Math.abs(raw);
  const sign = raw < 0 ? '-' : '';
  return sign + '₺' + n.toLocaleString('tr-TR', { maximumFractionDigits: 0 });
}

function statusBadge(status, context) {
  if (context === 'prop') {
    const map = { active: 'badge-green', sold: 'badge-red', rented: 'badge-blue' };
    const labelMap = { active: T('prop.status.active'), sold: T('prop.status.sold'), rented: T('prop.status.rented') };
    return `<span class="badge ${map[status]||'badge-gray'}">${labelMap[status]||status||'—'}</span>`;
  }
  if (context === 'showing') {
    const map2 = { interested: 'badge-green', thinking: 'badge-amber', rejected: 'badge-red' };
    const lMap2 = { interested: T('show.result.interested'), thinking: T('show.result.thinking'), rejected: T('show.result.rejected') };
    return `<span class="badge ${map2[status]||'badge-gray'}">${lMap2[status]||status||'—'}</span>`;
  }
  return `<span class="badge badge-gray">${status||'—'}</span>`;
}

function clientStatusBadge(s) {
  const mapCS = { new: 'badge-blue', contacted: 'badge-amber', 'property shown': 'badge-purple', negotiation: 'badge-gold', closed: 'badge-green' };
  const labelCS = { new: T('client.status.new'), contacted: T('client.status.contacted'), 'property shown': T('client.status.property_shown'), negotiation: T('client.status.negotiation'), closed: T('client.status.closed') };
  return `<span class="badge ${mapCS[s]||'badge-gray'}">${labelCS[s]||s||'—'}</span>`;
}

function demandBadge(d) {
  return d === 'buy' ? '<span class="badge badge-green">' + T('client.demand.buy') + '</span>' : '<span class="badge badge-blue">' + T('client.demand.rent') + '</span>';
}
function translateType(t) {
  if (!t) return '—';
  var map = {
    apartment:'Daire', villa:'Villa', land:'Arsa', commercial:'Ticari',
    A1:'A1',A2:'A2',A3:'A3',A4:'A4',B1:'B1',B2:'B2',B3:'B3',B4:'B4',
    G1:'G1',G2:'G2','ara-blok':'Ara Blok',GD1:'GD1',GD2:'GD2',GD3:'GD3',
    'is-hani':'İş Hanı Bloğu', carsi:'Çarşı Bloğu'
  };
  return map[t] || t;
}

function listingBadge(t) {
  if (t === 'sale')  return '<span class="badge badge-gold">' + T('listing.sale') + '</span>';
  if (t === 'rent')  return '<span class="badge badge-blue">' + T('listing.rent') + '</span>';
  return '<span class="badge badge-gray">' + (t||'—') + '</span>';
}

// ============ SEED DATA ============
function seedData() {
  // Seed verisi sadece ilk kurulumda çalışır.
  // localStorage'da 'ef_seeded' anahtarı varsa bir daha çalışma.
  if (localStorage.getItem('ef_seeded')) return;
  // Herhangi bir veri varsa da çalışma (kullanıcı temizlemiş olabilir)
  if (DB.getFiltered('clients').length > 0 || DB.getFiltered('properties').length > 0) {
  
  // Seed edilen kayıtlara ownerId: 'admin_default' ekle (retroactive)
  ['clients','properties','showings','transactions','accounting'].forEach(function(key) {
    var arr = DB.get(key);
    var changed = false;
    arr.forEach(function(r) { if (!r.ownerId) { r.ownerId = 'admin_default'; changed = true; } });
    if (changed) DB.set(key, arr);
  });
  localStorage.setItem('ef_seeded', '1');
    return;
  }

  // Seed verileri admin_default'a ait
  const SEED_OWNER = 'admin_default';
  const clientIds = [DB.genId(), DB.genId(), DB.genId(), DB.genId(), DB.genId()];
  const propIds = [DB.genId(), DB.genId(), DB.genId()];

  DB.setFiltered('clients', [
    { id: clientIds[0], name: 'Ayşe Kaya', phone: '0532 111 2233', demand: 'buy', location: 'Kadıköy', budget: 4500000, rooms: '3+1', source: 'Instagram', status: 'property shown', notes: 'Deniz manzarası istiyor, yeni bina tercih eder', birthday: '1990-03-22', createdAt: Date.now() - 12*24*3600*1000, followupsDone: [] },
    { id: clientIds[1], name: 'Mehmet Demir', phone: '0545 222 3344', demand: 'rent', location: 'Beşiktaş', budget: 35000, rooms: '2+1', source: 'Sahibinden', status: 'contacted', notes: '', createdAt: Date.now() - 7*24*3600*1000, followupsDone: [] },
    { id: clientIds[2], name: 'Zeynep Arslan', phone: '0555 333 4455', demand: 'buy', location: 'Ataşehir', budget: 7000000, rooms: '4+1', source: 'referral', status: 'negotiation', notes: 'Bahçeli villa arıyor', birthday: '1985-04-08', createdAt: Date.now() - 20*24*3600*1000, followupsDone: [] },
    { id: clientIds[3], name: 'Ali Yıldız', phone: '0543 444 5566', demand: 'buy', location: 'Üsküdar', budget: 3200000, rooms: '2+1', source: 'signboard', status: 'new', notes: '', createdAt: Date.now() - 2*24*3600*1000, followupsDone: [] },
    { id: clientIds[4], name: 'Fatma Çelik', phone: '0532 555 6677', demand: 'rent', location: 'Şişli', budget: 28000, rooms: '1+1', source: 'Instagram', status: 'closed', notes: 'Geçen hafta kira sözleşmesi imzalandı', createdAt: Date.now() - 30*24*3600*1000, followupsDone: [] },
  ]);

  DB.setFiltered('properties', [
    { id: propIds[0], title: 'Modern 3+1 Apartment', type: 'apartment', listingType: 'sale', location: 'Kadıköy, İstanbul', sqm: 130, rooms: '3+1', price: 4800000, ownerName: 'Hasan Bey', ownerPhone: '0533 100 2020', agent: 'Selin K.', status: 'active', createdAt: Date.now() - 15*24*3600*1000 },
    { id: propIds[1], title: 'Sea View Villa Bodrum', type: 'villa', listingType: 'sale', location: 'Bodrum, Muğla', sqm: 320, rooms: '5+2', price: 12500000, ownerName: 'Zeynep Hanım', ownerPhone: '0532 200 3030', agent: 'Can T.', status: 'active', contractEnd: '2026-05-01', createdAt: Date.now() - 5*24*3600*1000 },
    { id: propIds[2], title: 'Office Space Levent', type: 'commercial', listingType: 'rent', location: 'Levent, İstanbul', sqm: 250, rooms: 'open plan', price: 95000, ownerName: 'ABC Holdings', ownerPhone: '0212 400 5050', agent: 'Selin K.', status: 'rented', contractEnd: '2026-03-29', ownerBirthday: '1972-03-25', createdAt: Date.now() - 45*24*3600*1000 },
  ]);

  const showDate1 = new Date(Date.now() - 3*24*3600*1000).toISOString().split('T')[0];
  const showDate2 = new Date(Date.now() - 8*24*3600*1000).toISOString().split('T')[0];
  DB.setFiltered('showings', [
    { id: DB.genId(), clientId: clientIds[0], propertyId: propIds[0], date: showDate1, result: 'interested' },
    { id: DB.genId(), clientId: clientIds[2], propertyId: propIds[1], date: showDate2, result: 'thinking' },
  ]);

  const now = new Date();
  const lastMonthDate = new Date(now.getFullYear(), now.getMonth() - 1, 1);
  const lastMonth = `${lastMonthDate.getFullYear()}-${String(lastMonthDate.getMonth()+1).padStart(2,'0')}`;
  const thisMonth = `${now.getFullYear()}-${String(now.getMonth()+1).padStart(2,'0')}`;

  DB.setFiltered('transactions', [
    { id: DB.genId(), date: `${thisMonth}-05`, type: 'rental', propertyId: propIds[2], clientId: clientIds[4], commission: 95000 },
  ]);

  DB.setFiltered('accounting', [
    { id: DB.genId(), date: `${thisMonth}-05`, type: 'income', description: 'Ofis kira komisyonu', amount: 95000 },
    { id: DB.genId(), date: `${thisMonth}-10`, type: 'expense', description: 'Ofis kirası', amount: 28000 },
    { id: DB.genId(), date: `${thisMonth}-12`, type: 'expense', description: 'Pazarlama - Instagram Reklamları', amount: 4500 },
    { id: DB.genId(), date: `${lastMonth}-20`, type: 'income', description: 'Daire satış komisyonu', amount: 48000 },
    { id: DB.genId(), date: `${lastMonth}-25`, type: 'expense', description: 'Ofis malzemeleri', amount: 1200 },
  ]);
  // Seed tamamlandı — bir daha çalışmasın

  // Seed edilen kayıtlara ownerId: 'admin_default' ekle (retroactive)
  ['clients','properties','showings','transactions','accounting'].forEach(function(key) {
    var arr = DB.get(key);
    var changed = false;
    arr.forEach(function(r) { if (!r.ownerId) { r.ownerId = 'admin_default'; changed = true; } });
    if (changed) DB.set(key, arr);
  });
  localStorage.setItem('ef_seeded', '1');
}


// ============ ALERTS ENGINE ============
function getDaysUntilNextBirthday(dateStr) {
  if (!dateStr) return null;
  const parts = String(dateStr).split('-');
  if (parts.length !== 3) return null;
  const [, m, d] = parts.map(Number);
  if (!m || !d) return null;
  const today = new Date(); today.setHours(0,0,0,0);
  let next = new Date(today.getFullYear(), m - 1, d);
  if (next < today) next.setFullYear(today.getFullYear() + 1);
  return Math.round((next - today) / (1000*60*60*24));
}

function getDaysUntil(dateStr) {
  if (!dateStr) return null;
  // Parse YYYY-MM-DD as LOCAL date to avoid UTC±offset shifting the day by 1
  const parts = String(dateStr).split('-');
  if (parts.length !== 3) return null;
  const [y, m, d] = parts.map(Number);
  if (!y || !m || !d) return null;
  const today = new Date(); today.setHours(0,0,0,0);
  const target = new Date(y, m - 1, d); // local midnight
  if (isNaN(target)) return null;
  return Math.round((target - today) / (1000*60*60*24));
}


// ============ ALERT DISMISS SYSTEM ============
function alertKey(a) {
  // Kontrat: id + subtype + endDate — endDate değişince (yenileme) yeni key = yeni uyarı
  if (a.type === 'contract') return 'contract:' + a.id + ':' + a.subtype + ':' + (a.contractEnd||'');
  if (a.type === 'authorization') return 'authorization:' + a.id + ':' + a.subtype + ':' + (a.contractEnd||'');
  return a.type + ':' + a.id;
}

function getDismissed() {
  try { return JSON.parse(localStorage.getItem('ef_dismissed_alerts') || '{}'); }
  catch { return {}; }
}

function saveDismissed(obj) {
  try {
    localStorage.setItem('ef_dismissed_alerts', JSON.stringify(obj));
  } catch(e) {
    console.error('Dismiss kaydedilemedi:', e);
  }
}

function dismissAlert(key) {
  // Animate out the card
  const card = document.querySelector('[data-dismiss-key="' + key.replace(/"/g, '\"') + '"]');
  if (card) {
    card.style.transition = 'opacity 0.25s ease, transform 0.25s ease, max-height 0.3s ease';
    card.style.opacity = '0';
    card.style.transform = 'translateX(20px)';
    card.style.overflow = 'hidden';
    setTimeout(function() {
      card.style.maxHeight = '0';
      card.style.padding = '0';
      card.style.margin = '0';
    }, 250);
    setTimeout(function() {
      if (card.parentNode) card.parentNode.removeChild(card);
    }, 550);
  }
  // Save dismiss
  const d = getDismissed();
  d[key] = Date.now();
  saveDismissed(d);
  // Update badge immediately
  updateAlertsBadge();
  // Re-render dashboard alerts
  renderDashboardAlerts();
  // Re-render alerts page after animation
  if (currentPage === 'alerts') {
    setTimeout(function() { renderAlerts(); }, 560);
  }
}

// Delegated dismiss button handler — avoids onclick attribute quoting issues
document.addEventListener('click', function(e) {
  // Handle dismiss / undismiss button
  const btn = e.target.closest('.alert-dismiss-btn');
  if (btn) {
    const card = btn.closest('[data-dismiss-key]');
    if (!card) return;
    const key = card.getAttribute('data-dismiss-key');
    if (key) dismissAlert(key);
    return;
  }
  // Handle contract alert card click (navigate to contracts page)
  const card = e.target.closest('[data-nav]');
  if (card && !e.target.closest('.alert-dismiss-btn')) {
    const page = card.getAttribute('data-nav');
    if (page) navigate(page);
  }
});


function isAlertDismissed(a) {
  const d = getDismissed();
  const key = alertKey(a);
  if (!(key in d)) return false;
  const ts = d[key];
  // Süre bazlı uyarılar: kalıcı dismiss (TTL yok) — tarih değişince key değişir
  if (a.type === 'contract' || a.type === 'authorization') return true;
  // Doğum günleri: 48 saat TTL (bugün geçince zaten d=0 olmaz, otomatik kaybolur)
  const bday_ttl = 48 * 60 * 60 * 1000;
  if (!ts || Date.now() - ts > bday_ttl) {
    const fresh = getDismissed();
    delete fresh[key];
    saveDismissed(fresh);
    return false;
  }
  return true;
}

// Clear ALL stale dismiss entries (handles old 365d entries from previous sessions)
function clearStaleDismissals() {
  const d = getDismissed();
  const now = Date.now();
  let changed = false;
  for (const key of Object.keys(d)) {
    if (key.startsWith('contract:') || key.startsWith('authorization:')) continue; // süre bazlı dismiss'ler kalıcı
    // Doğum günü dismiss'leri 48 saat sonra temizle
    const bday_ttl = 48 * 60 * 60 * 1000;
    if (!d[key] || now - d[key] > bday_ttl) { delete d[key]; changed = true; }
  }
  if (changed) saveDismissed(d);
}

// Contract reminder milestones
const CONTRACT_REMINDER_DAYS = [30, 14];

function getAllAlerts() {
  const alerts = [];
  const clients    = DB.getFiltered('clients');
  const properties = DB.getFiltered('properties');
  const advisors   = getAdvisors();

  function pushBirthdayAlert(type, name, detail, daysLeft, id, phone) {
    if (daysLeft === null || daysLeft !== 0) return;
    alerts.push({ type, name, detail, daysLeft, id, phone: phone || '' });
  }

  clients.forEach(cl => {
    pushBirthdayAlert('client-bday', cl.name, 'Müşteri doğum günü', getDaysUntilNextBirthday(cl.birthday), cl.id, cl.phone);
  });

  properties.forEach(p => {
    const ownerPhoneDisplay = (p.ownerPhones && p.ownerPhones.length)
      ? p.ownerPhones.filter(x=>x.number)[0]?.number || p.ownerPhone || ''
      : p.ownerPhone || '';
    pushBirthdayAlert('owner-bday', p.ownerName, p.title + ' · Mal sahibi doğum günü', getDaysUntilNextBirthday(p.ownerBirthday), p.id, ownerPhoneDisplay);
  });

  DB.getFiltered('owners').forEach(o => {
    const phone = (o.ownerPhones||[]).find(p=>p.number)?.number || o.phone || '';
    pushBirthdayAlert('owner-bday', o.name, 'Mülk sahibi doğum günü', getDaysUntilNextBirthday(o.birthday), o.id, phone);
  });

  advisors.forEach(a => {
    pushBirthdayAlert('advisor-bday', a.name, 'Danışman doğum günü', getDaysUntilNextBirthday(a.birthday), a.id, a.phone);
  });

  function pushTimedAlert(type, id, name, detail, endDate, status, phone) {
    if (status === 'vacated') return;
    const d = getDaysUntil(endDate);
    if (d === null) return;
    if (d < 0) {
      alerts.push({ type, subtype: 'overdue', name, detail, daysLeft: d, id, contractEnd: endDate, phone: phone || '' });
      return;
    }
    if (d === 0) {
      alerts.push({ type, subtype: 'lastday', name, detail, daysLeft: 0, id, contractEnd: endDate, phone: phone || '' });
      return;
    }
    if (d <= 14) {
      alerts.push({ type, subtype: 'week2', name, detail, daysLeft: d, id, contractEnd: endDate, phone: phone || '' });
      return;
    }
    if (d <= 30) {
      alerts.push({ type, subtype: 'month1', name, detail, daysLeft: d, id, contractEnd: endDate, phone: phone || '' });
    }
  }

  properties.forEach(p => {
    if (!p.contractEnd) return;
    const phone = (p.ownerPhones && p.ownerPhones.length)
      ? p.ownerPhones.filter(x=>x.number)[0]?.number || p.ownerPhone || ''
      : p.ownerPhone || '';
    pushTimedAlert(
      'authorization',
      p.id,
      p.title,
      (p.ownerName ? 'Mal Sahibi: ' + p.ownerName + ' · ' : '') + 'Yetki Bitiş: ' + p.contractEnd + (p.location ? ' · ' + p.location : ''),
      p.contractEnd,
      p.contractStatus || 'active',
      phone
    );
  });

  DB.getFiltered('contracts').forEach(ct => {
    if (ct.endDate) {
      const baseDetail = (ct.ownerName ? 'Mal Sahibi: ' + ct.ownerName + (ct.tenantName ? ' · Kiracı: ' + ct.tenantName : '') : (ct.tenantName ? 'Kiracı: ' + ct.tenantName : '')) + (ct.propertyLocation ? ' · ' + ct.propertyLocation : '');
      const alreadyCounted = alerts.some(a =>
        a.type === 'contract' && a.contractEnd === ct.endDate && a.name === ct.propertyTitle
      );
      if (!alreadyCounted) {
        pushTimedAlert('contract', ct.id, ct.propertyTitle || 'Kontrat', baseDetail, ct.endDate, ct.contractStatus || 'active', ct.tenantPhone || ct.ownerPhone || '');
      }
    }
    pushBirthdayAlert('client-bday', ct.tenantName || 'Kiracı', (ct.propertyTitle || 'Kontrat') + ' · Kiracı doğum günü', getDaysUntilNextBirthday(ct.tenantBday), ct.id + ':tenant', ct.tenantPhone || '');
    pushBirthdayAlert('owner-bday', ct.ownerName || 'Mal Sahibi', (ct.propertyTitle || 'Kontrat') + ' · Mal sahibi doğum günü', getDaysUntilNextBirthday(ct.ownerBday), ct.id + ':owner', ct.ownerPhone || '');
  });

  return alerts.sort((a, b) => a.daysLeft - b.daysLeft);
}

function alertCardHTML(a) {
  const d = a.daysLeft;
  let colorClass, iconBg, icon, daysLabel, subtitleTag = '';

  if (a.type === 'contract' || a.type === 'authorization') {
    const isAuthorization = a.type === 'authorization';
    icon = isAuthorization ? '📑' : '📄';
    if (a.subtype === 'overdue') {
      colorClass = 'alert-red'; iconBg = 'red';
      daysLabel   = '<span class="alert-days red">' + Math.abs(d) + ' gün geçti!</span>';
      subtitleTag = '<span style="font-size:10px;font-weight:700;color:var(--red);background:var(--red-dim);padding:1px 7px;border-radius:10px;display:inline-block;margin-top:3px">' + (isAuthorization ? '⛔ Yetki Süresi Doldu' : '⛔ Süresi Doldu') + '</span>';
    } else if (a.subtype === 'lastday') {
      colorClass = 'alert-red'; iconBg = 'red';
      daysLabel   = '<span class="alert-days red">Bugün bitiyor!</span>';
      subtitleTag = '<span style="font-size:10px;font-weight:700;color:var(--red);background:var(--red-dim);padding:1px 7px;border-radius:10px;display:inline-block;margin-top:3px">' + (isAuthorization ? '🚨 Yetki Son Günü' : '🚨 Son Gün Hatırlatması') + '</span>';
    } else if (a.subtype === 'week2') {
      colorClass = 'alert-red'; iconBg = 'red';
      daysLabel   = '<span class="alert-days red">' + d + ' gün kaldı</span>';
      subtitleTag = '<span style="font-size:10px;font-weight:700;color:var(--red);background:var(--red-dim);padding:1px 7px;border-radius:10px;display:inline-block;margin-top:3px">' + (isAuthorization ? '🔴 Yetki İçin 14 Gün' : '🔴 14 Gün Hatırlatması') + '</span>';
    } else if (a.subtype === 'month1') {
      colorClass = 'alert-gold'; iconBg = 'gold';
      daysLabel   = '<span class="alert-days gold">' + d + ' gün kaldı</span>';
      subtitleTag = '<span style="font-size:10px;font-weight:700;color:var(--amber);background:var(--amber-dim);padding:1px 7px;border-radius:10px;display:inline-block;margin-top:3px">' + (isAuthorization ? '🟡 Yetki İçin 30 Gün' : '🟡 30 Gün Hatırlatması') + '</span>';
    } else {
      colorClass = 'alert-gold'; iconBg = 'gold';
      daysLabel   = '<span class="alert-days gold">' + d + ' gün kaldı</span>';
      subtitleTag = '';
    }
  } else {
    icon = a.type === 'advisor-bday' ? '👨‍💼' : '🎂';
    if (d === 0)      { colorClass = 'alert-green'; iconBg = 'green'; }
    else if (d <= 7)  { colorClass = 'alert-gold';  iconBg = 'gold'; }
    else if (d <= 30) { colorClass = 'alert-blue';  iconBg = 'blue'; }
    else              { colorClass = 'alert-blue';   iconBg = 'blue'; }
    if (d === 0)     daysLabel = '<span class="alert-days green">Bugün! 🎉</span>';
    else if (d <= 7) daysLabel = '<span class="alert-days gold">' + d + ' gün kaldı</span>';
    else             daysLabel = '<span class="alert-days blue">' + d + ' gün kaldı</span>';
  }

  const key = alertKey(a);
  const dismissed = isAlertDismissed(a);
  const isContract = (a.type === 'contract' || a.type === 'authorization');
  if (dismissed) {
    return ''; // dismissed — remove from view entirely
  }
  const extraAttrs = isContract ? ' data-nav="' + (a.type === 'authorization' ? 'properties' : 'contracts') + '" title="İlgili sayfaya git" style="cursor:pointer"' : '';
  const contactRow = a.phone
    ? '<div style="margin-top:6px;font-size:12px;color:var(--text2)">' + wrapPhoneWithWA(a.phone) + '</div>'
    : '';
  return '<div class="alert-card ' + colorClass + '"' + extraAttrs + ' data-dismiss-key="' + key + '">' +
    '<div class="alert-icon-wrap ' + iconBg + '">' + icon + '</div>' +
    '<div class="alert-info">' +
      '<div class="alert-name">' + (a.name||'—') + '</div>' +
      '<div class="alert-detail">' + (a.detail||'') + '</div>' +
      subtitleTag +
      contactRow +
    '</div>' +
    '<div style="display:flex;flex-direction:column;align-items:flex-end;gap:6px;flex-shrink:0">' +
      daysLabel +
      '<button class="alert-dismiss-btn" title="Hatırlatmayı Kapat" ' +
        'style="background:none;border:1px solid var(--border2);color:var(--text3);border-radius:5px;' +
        'padding:2px 8px;cursor:pointer;font-size:10px;font-family:inherit;transition:var(--transition)">✓ Tamam</button>' +
    '</div>' +
  '</div>';
}

let alertsTab = 'all';

function switchAlertsTab(tab, el) {
  alertsTab = tab;
  document.querySelectorAll('#alertsTabs .tab').forEach(t => t.classList.remove('active'));
  if (el) el.classList.add('active');
  renderAlerts();
}

function renderAlerts() {
  const el = document.getElementById('alertsUnified');
  if (!el) return;

  const all = getAllAlerts().filter(a => !isAlertDismissed(a));
  function renderGroup(items, gridClass) {
    const cards = items.map(alertCardHTML).filter(h => h);
    if (!cards.length) return '';
    return '<div class="alert-grid' + (gridClass ? ' ' + gridClass : '') + '">' + cards.join('') + '</div>';
  }
  function renderTimedSection(label, items) {
    if (!items.length) return '';
    const overdue = items.filter(a => a.subtype === 'overdue');
    const lastday = items.filter(a => a.subtype === 'lastday');
    const week2   = items.filter(a => a.subtype === 'week2');
    const month1  = items.filter(a => a.subtype === 'month1');
    let html = sectionHeader(label, items.length);
    if (overdue.length) html += tierHeader('⛔ Süresi Dolmuş', 'red') + renderGroup(overdue);
    if (lastday.length) html += tierHeader('🚨 Bugün Son Gün', 'red') + renderGroup(lastday);
    if (week2.length)   html += tierHeader('🔴 14 Gün Kaldı', 'red') + renderGroup(week2);
    if (month1.length)  html += tierHeader('🟡 30 Gün Kaldı', 'amber') + renderGroup(month1);
    return html || renderGroup(items);
  }

  if (alertsTab === 'all') {
    const contracts   = all.filter(a => a.type === 'contract');
    const authDocs    = all.filter(a => a.type === 'authorization');
    const clientBday  = all.filter(a => a.type === 'client-bday');
    const ownerBday   = all.filter(a => a.type === 'owner-bday');
    const advisorBday = all.filter(a => a.type === 'advisor-bday');
    let html = '';
    html += renderTimedSection('📄 Kira Kontrat Hatırlatmaları', contracts);
    html += renderTimedSection('📑 Yetki Belgesi Bitişleri', authDocs);
    if (clientBday.length)  html += sectionHeader('🎂 Müşteri Doğum Günleri', clientBday.length) + renderGroup(clientBday);
    if (ownerBday.length)   html += sectionHeader('🎂 Mal Sahibi Doğum Günleri', ownerBday.length) + renderGroup(ownerBday);
    if (advisorBday.length) html += sectionHeader('🎂 Danışman Doğum Günleri', advisorBday.length) + renderGroup(advisorBday);
    if (!html && all.length) html = renderGroup(all);
    el.innerHTML = html || '<div class="empty-state"><div class="empty-icon">🎉</div><div class="empty-text">Hatırlatma bulunmuyor.</div></div>';

  } else if (alertsTab === 'contract') {
    const contracts = all.filter(a => a.type === 'contract');
    el.innerHTML = contracts.length
      ? (renderTimedSection('📄 Kontrat Hatırlatmaları', contracts) || renderGroup(contracts))
      : '<div class="empty-state"><div class="empty-icon">📄</div><div class="empty-text">Yaklaşan kontrat uyarısı yok.</div></div>';

  } else if (alertsTab === 'authorization') {
    const authDocs = all.filter(a => a.type === 'authorization');
    el.innerHTML = authDocs.length
      ? (renderTimedSection('📑 Yetki Belgesi Hatırlatmaları', authDocs) || renderGroup(authDocs))
      : '<div class="empty-state"><div class="empty-icon">📑</div><div class="empty-text">Yaklaşan yetki belgesi uyarısı yok.</div></div>';

  } else {
    const clientBday = all.filter(a => a.type === 'client-bday');
    const ownerBday  = all.filter(a => a.type === 'owner-bday');
    const advisorBday = all.filter(a => a.type === 'advisor-bday');
    let html = '';
    if (clientBday.length) {
      html += sectionHeader('🎂 Müşteri Doğum Günleri', clientBday.length);
      html += renderGroup(clientBday);
    }
    if (ownerBday.length) {
      html += sectionHeader('🎂 Mal Sahibi Doğum Günleri', ownerBday.length);
      html += renderGroup(ownerBday);
    }
    if (advisorBday.length) {
      html += sectionHeader('🎂 Danışman Doğum Günleri', advisorBday.length);
      html += renderGroup(advisorBday);
    }
    el.innerHTML = html || '<div class="empty-state"><div class="empty-icon">🎂</div><div class="empty-text">Yaklaşan doğum günü bulunamadı.</div></div>';
  }
}

function sectionHeader(label, count) {
  const el = document.createElement('div');
  el.className = 'alert-section-header';
  el.innerHTML = label + '<span class="alert-section-count">' + count + '</span>';
  return el.outerHTML;
}

function tierHeader(label, color) {
  const colorMap = { red: 'var(--red)', amber: 'var(--amber)', green: 'var(--green)' };
  const el = document.createElement('div');
  el.className = 'alert-tier-header';
  el.style.color = colorMap[color] || 'var(--text3)';
  el.textContent = label;
  return el.outerHTML;
}

function renderDashboardAlerts() {
  const all = getAllAlerts().filter(a => !isAlertDismissed(a) &&
    ((a.type === 'contract' || a.type === 'authorization') ? true : a.daysLeft <= 7));
  const el = document.getElementById('dashAlerts');
  if (!el) return;
  if (!all.length) {
    el.innerHTML = '<div style="color:var(--text3);font-size:13px;padding:8px 0">Yaklaşan 30 gün içinde uyarı yok 🎉</div>';
    return;
  }
  // Group: contracts first, then birthdays — each shown separately so neither hides the other
  const contracts = all.filter(a => a.type === 'contract');
  const authDocs  = all.filter(a => a.type === 'authorization');
  const bdays     = all.filter(a => a.type !== 'contract' && a.type !== 'authorization');
  let html = '';
  if (contracts.length) {
    html += '<div style="font-size:10px;font-weight:600;color:var(--text3);text-transform:uppercase;letter-spacing:1px;margin-bottom:6px">📄 Kontrat</div>';
    html += '<div class="alert-grid" style="margin-bottom:12px">' + contracts.slice(0,6).map(alertCardHTML).join('') + '</div>';
  }
  if (authDocs.length) {
    html += '<div style="font-size:10px;font-weight:600;color:var(--text3);text-transform:uppercase;letter-spacing:1px;margin-bottom:6px">📑 Yetki Belgesi</div>';
    html += '<div class="alert-grid" style="margin-bottom:12px">' + authDocs.slice(0,6).map(alertCardHTML).join('') + '</div>';
  }
  if (bdays.length) {
    html += '<div style="font-size:10px;font-weight:600;color:var(--text3);text-transform:uppercase;letter-spacing:1px;margin-bottom:6px">🎂 Doğum Günleri</div>';
    html += '<div class="alert-grid">' + bdays.slice(0,6).map(alertCardHTML).join('') + '</div>';
  }
  el.innerHTML = html;
}



// ============ EXCEL IMPORT ENGINE ============
// State
let importStep = 0;       // 0=type pick, 1=upload, 2=map, 3=preview
let importType  = null;   // 'client' | 'property'
let importRawRows    = [];
let importHeaders    = [];
let importMappings   = {};
let importPreviewRows = [];

// ── CLIENT fields ──────────────────────────────────────────
const CLIENT_FIELDS = [
  { key: 'name',     label: 'Ad Soyad',          required: true  },
  { key: 'phone',    label: 'Telefon',            required: false },
  { key: 'demand',   label: 'Talep (buy/rent)',   required: false },
  { key: 'location', label: 'Lokasyon',           required: false },
  { key: 'budget',   label: 'Bütçe',              required: false },
  { key: 'rooms',    label: 'Oda',                required: false },
  { key: 'source',   label: 'Kaynak',             required: false },
  { key: 'status',   label: 'Durum',              required: false },
  { key: 'birthday', label: 'Doğum Tarihi',       required: false },
  { key: 'notes',    label: 'Notlar',             required: false },
];

// ── PROPERTY fields ────────────────────────────────────────
const PROPERTY_FIELDS = [
  { key: 'title',         label: 'İlan Başlığı',           required: true  },
  { key: 'type',          label: 'Gayrimenkul Tipi',        required: false },
  { key: 'listingType',   label: 'İlan Türü (sale/rent)',   required: false },
  { key: 'location',      label: 'Lokasyon',               required: false },
  { key: 'sqm',           label: 'Metrekare',              required: false },
  { key: 'rooms',         label: 'Oda',                    required: false },
  { key: 'price',         label: 'Fiyat',                  required: false },
  { key: 'ownerName',     label: 'Mal Sahibi Adı',         required: false },
  { key: 'ownerPhone',    label: 'Mal Sahibi Telefonu',    required: false },
  { key: 'ownerBirthday', label: 'Mal Sahibi Doğum Tarihi',required: false },
  { key: 'agent',         label: 'Sorumlu Danışman',       required: false },
  { key: 'status',        label: 'Durum (active/sold…)',   required: false },
  { key: 'contractEnd',   label: 'Sözleşme Bitiş Tarihi',  required: false },
];

// ── Auto-detect aliases ────────────────────────────────────
const CLIENT_ALIASES = {
  name:     ['ad soyad','ad','isim','müşteri','name','full name','müşteri adı','ad-soyad'],
  phone:    ['telefon','tel','cep','gsm','phone','mobile','cep telefonu'],
  demand:   ['talep','istek','demand','tip','type','buy/rent','satın al/kira'],
  location: ['lokasyon','konum','semt','ilçe','şehir','adres','location','bölge'],
  budget:   ['bütçe','fiyat','budget','price','max fiyat','maximum fiyat'],
  rooms:    ['oda','oda sayısı','rooms','oda tipi','daire tipi'],
  source:   ['kaynak','nereden','source','geldiği yer','referans'],
  status:   ['durum','status','aşama','süreç'],
  birthday: ['doğum','doğum tarihi','birthday','doğum günü','d.tarihi'],
  notes:    ['not','notlar','açıklama','notes','yorum','comments','detay'],
};

const PROPERTY_ALIASES = {
  title:         ['başlık','ilan başlığı','title','ilan adı','ad','mülk adı','property'],
  type:          ['tip','tür','gayrimenkul tipi','type','mülk tipi','property type'],
  listingType:   ['ilan türü','listing type','satış/kiralık','listingtype','sale/rent','kira/satış'],
  location:      ['lokasyon','konum','semt','adres','location','şehir','ilçe','bölge'],
  sqm:           ['metrekare','m2','sqm','alan','yüzölçümü','büyüklük','m²'],
  rooms:         ['oda','oda sayısı','rooms','daire tipi'],
  price:         ['fiyat','tutar','price','bedel','değer','kira','satış fiyatı'],
  ownerName:     ['mal sahibi','mal sahibi adı','owner','owner name','sahip','sahibi'],
  ownerPhone:    ['mal sahibi telefon','owner phone','sahibi tel','sahip telefon'],
  ownerBirthday: ['mal sahibi doğum','owner birthday','sahip doğum tarihi'],
  agent:         ['danışman','ajan','agent','sorumlu','broker','yetkili'],
  status:        ['durum','status','listing status','ilan durumu','aktif/satıldı'],
  contractEnd:   ['sözleşme bitiş','contract end','bitiş tarihi','kira bitiş','sözleşme sonu'],
};

function getActiveFields()   { return importType === 'property' ? PROPERTY_FIELDS : importType === 'owner' ? OWNER_FIELDS : CLIENT_FIELDS; }
function getActiveAliases()  { return importType === 'property' ? PROPERTY_ALIASES : importType === 'owner' ? OWNER_ALIASES : CLIENT_ALIASES; }
function getRequiredKey()    { return importType === 'property' ? 'title' : 'name'; }
function getImportLabel()    { return importType === 'property' ? 'Mülk/İlan' : importType === 'owner' ? 'Mülk Sahibi' : 'Müşteri'; }
function getImportIcon()     { return importType === 'property' ? '🏠' : importType === 'owner' ? '👤' : '👥'; }
function getSuccessPage()    { return importType === 'property' ? 'properties' : importType === 'owner' ? 'owners' : 'clients'; }
function getSuccessPageLabel(){ return importType === 'property' ? 'İlanlara Git →' : importType === 'owner' ? 'Mülk Sahiplerine Git →' : 'Müşterilere Git →'; }

function autoDetectMapping(headers) {
  const aliases = getActiveAliases();
  const mapping = {};
  headers.forEach(h => {
    const normalized = h.toLowerCase().trim();
    for (const [fieldKey, list] of Object.entries(aliases)) {
      if (list.includes(normalized) || normalized === fieldKey) {
        mapping[fieldKey] = h;
        break;
      }
    }
  });
  return mapping;
}

// ── Normalize values ───────────────────────────────────────
function parseDateField(v) {
  if (!v) return '';
  const s = String(v).trim();
  const num = parseFloat(s);
  if (!isNaN(num) && num > 1000 && num < 100000) {
    const d = new Date(Math.round((num - 25569) * 86400 * 1000));
    if (!isNaN(d)) return d.toISOString().split('T')[0];
  }
  const d = new Date(s);
  if (!isNaN(d)) return d.toISOString().split('T')[0];
  return s;
}

function normalizeValue(fieldKey, raw) {
  if (raw === undefined || raw === null || raw === '') return '';
  const v = String(raw).trim();

  // Shared date fields
  if (['birthday','ownerBirthday','contractEnd'].includes(fieldKey)) return parseDateField(v);

  // Client-specific
  if (fieldKey === 'demand') {
    const lo = v.toLowerCase();
    if (['buy','satın al','satın','alım','satinalma','sale'].includes(lo)) return 'buy';
    if (['rent','kira','kiralık','kiralama'].includes(lo)) return 'rent';
    return v;
  }
  if (fieldKey === 'source') {
    const lo = v.toLowerCase();
    if (lo.includes('sahibinden')) return 'Sahibinden';
    if (lo.includes('instagram'))  return 'Instagram';
    if (['tavsiye','referral','referans'].includes(lo)) return 'referral';
    if (['tabela','signboard','tabeladan'].includes(lo)) return 'signboard';
    return 'other';
  }
  if (fieldKey === 'status' && importType === 'client') {
    const lo = v.toLowerCase();
    return {'yeni':'new','new':'new','iletişim':'contacted','contacted':'contacted',
      'iletişim kuruldu':'contacted','gösterildi':'property shown',
      'property shown':'property shown','ilan gösterildi':'property shown',
      'müzakere':'negotiation','negotiation':'negotiation','pazarlık':'negotiation',
      'kapandı':'closed','closed':'closed','tamamlandı':'closed'}[lo] || 'new';
  }

  // Property-specific
  if (fieldKey === 'type') {
    const lo = v.toLowerCase();
    if (['daire','apartment','flat'].includes(lo)) return 'apartment';
    if (['villa','müstakil'].includes(lo))         return 'villa';
    if (['arsa','land'].includes(lo))              return 'land';
    if (['ticari','commercial','ofis','office','dükkan'].includes(lo)) return 'commercial';
    if (['a1'].includes(lo)) return 'A1';
    if (['a2'].includes(lo)) return 'A2';
    if (['a3'].includes(lo)) return 'A3';
    if (['a4'].includes(lo)) return 'A4';
    if (['b1'].includes(lo)) return 'B1';
    if (['b2'].includes(lo)) return 'B2';
    if (['b3'].includes(lo)) return 'B3';
    if (['b4'].includes(lo)) return 'B4';
    if (['g1'].includes(lo)) return 'G1';
    if (['g2'].includes(lo)) return 'G2';
    if (['ara blok','ara-blok'].includes(lo)) return 'ara-blok';
    if (['gd1'].includes(lo)) return 'GD1';
    if (['gd2'].includes(lo)) return 'GD2';
    if (['gd3'].includes(lo)) return 'GD3';
    if (['iş hanı bloğu','is hani','iş hanı'].includes(lo)) return 'is-hani';
    if (['çarşı bloğu','carsi','çarşı'].includes(lo)) return 'carsi';
    return v;
  }
  if (fieldKey === 'listingType') {
    const lo = v.toLowerCase();
    if (['satış','sale','satılık','sat'].includes(lo)) return 'sale';
    if (['kira','rent','kiralık','kiralama'].includes(lo)) return 'rent';
    return v;
  }
  if (fieldKey === 'status' && importType === 'property') {
    const lo = v.toLowerCase();
    if (['aktif','active'].includes(lo))           return 'active';
    if (['satıldı','sold'].includes(lo))           return 'sold';
    if (['kiralandı','rented'].includes(lo))       return 'rented';
    return 'active';
  }

  return v;
}

// ── Build preview rows ─────────────────────────────────────
function buildPreviewRow(rawRow) {
  const fields = getActiveFields();
  const req    = getRequiredKey();
  const rec    = { _status: 'ok', _issues: [] };

  fields.forEach(f => {
    const col = importMappings[f.key];
    rec[f.key] = normalizeValue(f.key, col ? rawRow[col] : undefined);
  });

  if (!rec[req]) {
    rec._status = 'skip';
    rec._issues.push(`${fields.find(f=>f.key===req)?.label || req} boş`);
  } else {
    const store = importType === 'property' ? DB.getFiltered('properties') : importType === 'owner' ? DB.getFiltered('owners') : DB.getFiltered('clients');
    const reqVal = rec[req].toLowerCase();
    const dup = importType === 'property'
      ? store.some(p => p.title?.toLowerCase() === reqVal && p.location === rec.location)
      : store.some(cl => cl.name?.toLowerCase() === reqVal && cl.phone === rec.phone);
    if (dup) { rec._status = 'dup'; rec._issues.push('Mevcut kayıt'); }
  }
  return rec;
}

// ── Modal open / close ─────────────────────────────────────
function openImportModal()  { document.getElementById('importModalOverlay').classList.add('open'); }
function closeImportModal() {
  document.getElementById('importModalOverlay').classList.remove('open');
  importStep = 0; importType = null;
  importRawRows = []; importHeaders = []; importMappings = {}; importPreviewRows = [];
}

(function() {
  var _mdown = null;
  var ov = document.getElementById('importModalOverlay');
  ov.addEventListener('mousedown', function(e) { _mdown = e.target; });
  ov.addEventListener('mouseup',   function(e) {
    if (_mdown === ov && e.target === ov) closeImportModal();
    _mdown = null;
  });
})();

function showImportModal() {
  importStep = 0; importType = null;
  importRawRows = []; importHeaders = []; importMappings = {}; importPreviewRows = [];
  document.getElementById('importModalTitle').textContent = '📥 Excel\'den Veri Aktar';
  renderImportStep();
  openImportModal();
}

// ── Step renderer ──────────────────────────────────────────
function renderImportStep() {
  const body = document.getElementById('importModalBody');

  // ── Step 0: type selection ──
  if (importStep === 0) {
    body.innerHTML = `
      <p style="font-size:13px;color:var(--text2);margin-bottom:20px">Hangi veri türünü içe aktarmak istiyorsunuz?</p>
      <div style="display:grid;grid-template-columns:1fr 1fr;gap:14px;margin-bottom:24px">
        <div onclick="selectImportType('client')" style="cursor:pointer;background:var(--surface2);border:2px solid var(--border);border-radius:12px;padding:24px;text-align:center;transition:var(--transition)" onmouseover="this.style.borderColor='var(--gold)'" onmouseout="this.style.borderColor='var(--border)'">
          <div style="font-size:40px;margin-bottom:10px">👥</div>
          <div style="font-size:15px;font-weight:600;color:var(--text);margin-bottom:4px">Müşteriler</div>
          <div style="font-size:12px;color:var(--text3)">Müşteri ve aday listesi</div>
        </div>
        <div onclick="selectImportType('owner')" style="cursor:pointer;background:var(--surface2);border:2px solid var(--border);border-radius:12px;padding:24px;text-align:center;transition:var(--transition)" onmouseover="this.style.borderColor='var(--gold)'" onmouseout="this.style.borderColor='var(--border)'">
          <div style="font-size:40px;margin-bottom:10px">👤</div>
          <div style="font-size:15px;font-weight:600;color:var(--text);margin-bottom:4px">Mülk Sahipleri</div>
          <div style="font-size:12px;color:var(--text3)">Sahip kişi listesi</div>
        </div>
      </div>
      <div class="form-actions">
        <button class="btn-secondary" onclick="closeImportModal()">İptal</button>
      </div>`;
    return;
  }

  // Steps 1–3 share a progress bar
  const label = getImportLabel();
  const icon  = getImportIcon();
  const stepsHTML = `
    <div style="display:flex;align-items:center;gap:8px;margin-bottom:16px;padding:8px 12px;background:var(--surface2);border-radius:8px;font-size:12px">
      <span>${icon}</span>
      <span style="color:var(--text2)">İçe Aktarım Türü:</span>
      <span style="color:var(--gold);font-weight:600">${label}</span>
      <button onclick="importStep=0;importType=null;renderImportStep()" style="margin-left:auto;background:none;border:none;color:var(--text3);cursor:pointer;font-size:11px">✕ Değiştir</button>
    </div>
    <div class="import-steps">
      <div class="import-step ${importStep >= 1 ? (importStep > 1 ? 'done' : 'active') : ''}">
        ${importStep > 1 ? '✓' : '1'} Dosya Yükle
      </div>
      <div class="import-step ${importStep >= 2 ? (importStep > 2 ? 'done' : 'active') : ''}">
        ${importStep > 2 ? '✓' : '2'} Sütun Eşleştir
      </div>
      <div class="import-step ${importStep >= 3 ? (importStep > 3 ? 'done' : 'active') : ''}">
        ${importStep > 3 ? '✓' : '3'} Önizle & Aktar
      </div>
    </div>`;

  // ── Step 1: file upload ──
  if (importStep === 1) {
    body.innerHTML = stepsHTML + `
      <div class="template-hint">
        💡 <span>Excel şablonunu indirerek doğru sütun başlıklarını kullanabilirsiniz.
          <br><a href="#" onclick="downloadTemplate(); return false;" style="color:var(--blue);text-decoration:underline;cursor:pointer">📄 ${label} Şablonunu İndir (.xlsx)</a>
        </span>
      </div>
      <div class="drop-zone" id="dropZone">
        <input type="file" id="importFileInput" accept=".xlsx,.xls,.csv" onchange="handleFileSelect(this.files[0])">
        <div class="drop-icon">📊</div>
        <div class="drop-title">Excel veya CSV dosyasını sürükleyin</div>
        <div class="drop-sub">.xlsx · .xls · .csv formatları desteklenir</div>
      </div>
      <div id="importFileStatus" style="margin-top:12px;font-size:13px;color:var(--text3);text-align:center"></div>
      <div class="form-actions" style="margin-top:16px">
        <button class="btn-secondary" onclick="importStep=0;renderImportStep()">← Geri</button>
      </div>`;
    setTimeout(() => {
      const dz = document.getElementById('dropZone');
      if (!dz) return;
      dz.addEventListener('dragover', e => { e.preventDefault(); dz.classList.add('drag-over'); });
      dz.addEventListener('dragleave', () => dz.classList.remove('drag-over'));
      dz.addEventListener('drop', e => {
        e.preventDefault(); dz.classList.remove('drag-over');
        const f = e.dataTransfer.files[0];
        if (f) handleFileSelect(f);
      });
    }, 50);
    return;
  }

  // ── Step 2: column mapping ──
  if (importStep === 2) {
    const fields = getActiveFields();
    const rows = fields.map(f => {
      const sel = importMappings[f.key] || '';
      return `<div class="col-map-grid">
        <div class="col-map-label ${f.required ? 'required' : ''}">${f.label}</div>
        <div class="arrow">→</div>
        <select style="font-size:12px" onchange="importMappings['${f.key}']=this.value">
          <option value="" ${!sel ? 'selected' : ''}>— Eşleştirme yok —</option>
          ${importHeaders.map(h => `<option value="${h}" ${h === sel ? 'selected' : ''}>${h}</option>`).join('')}
        </select>
      </div>`;
    }).join('');

    body.innerHTML = stepsHTML + `
      <div style="font-size:12px;color:var(--text3);margin-bottom:14px">
        ${importHeaders.length} sütun bulundu · ${importRawRows.length} satır okundu. CRM alanlarıyla Excel sütunlarını eşleştirin.
      </div>
      <div style="max-height:340px;overflow-y:auto;padding-right:4px">${rows}</div>
      <div class="form-actions">
        <button class="btn-secondary" onclick="importStep=1;renderImportStep()">← Geri</button>
        <button class="btn-primary" onclick="goToPreview()">Önizle →</button>
      </div>`;
    return;
  }

  // ── Step 3: preview & import ──
  if (importStep === 3) {
    const fields  = getActiveFields();
    importPreviewRows = importRawRows.map(buildPreviewRow);
    const okCount   = importPreviewRows.filter(r => r._status === 'ok').length;
    const dupCount  = importPreviewRows.filter(r => r._status === 'dup').length;
    const skipCount = importPreviewRows.filter(r => r._status === 'skip').length;

    const theadCols = fields.slice(0, 6);
    const thead = theadCols.map(f => `<th>${f.label}</th>`).join('') + '<th>Durum</th>';
    const tbody = importPreviewRows.map(r => {
      const rowClass = r._status === 'ok' ? 'row-ok' : r._status === 'dup' ? 'row-dup' : 'row-skip';
      const badge = r._status === 'ok'
        ? '<span class="badge badge-green">Eklenecek</span>'
        : r._status === 'dup'
        ? '<span class="badge badge-amber">Mevcut</span>'
        : `<span class="badge badge-red">Atlanacak</span>`;
      return `<tr class="${rowClass}">${theadCols.map(f=>`<td>${r[f.key]||'—'}</td>`).join('')}<td>${badge}</td></tr>`;
    }).join('');

    body.innerHTML = stepsHTML + `
      <div class="import-summary">
        <div class="import-summary-item">📊 Toplam: <b>${importPreviewRows.length}</b></div>
        <div class="import-summary-item" style="color:var(--green)">✅ Eklenecek: <b>${okCount}</b></div>
        ${dupCount  ? `<div class="import-summary-item" style="color:var(--amber)">⚠️ Mevcut: <b>${dupCount}</b></div>`  : ''}
        ${skipCount ? `<div class="import-summary-item" style="color:var(--red)">⛔ Atlanacak: <b>${skipCount}</b></div>` : ''}
      </div>
      <div class="preview-wrap">
        <table><thead><tr>${thead}</tr></thead><tbody>${tbody}</tbody></table>
      </div>
      <div class="form-actions">
        <button class="btn-secondary" onclick="importStep=2;renderImportStep()">← Geri</button>
        <button class="btn-secondary" onclick="importStep=2;importMappings={};renderImportStep()">Yeniden Eşleştir</button>
        <button class="btn-primary" onclick="executeImport()" ${okCount===0?'disabled':''}>
          ${okCount} ${label} Aktar →
        </button>
      </div>`;
  }
}

function selectImportType(type) {
  importType  = type;
  importStep  = 1;
  document.getElementById('importModalTitle').textContent =
    type === 'property' ? '📥 Mülk / İlan Aktarımı' : type === 'owner' ? '📥 Mülk Sahibi Aktarımı' : '📥 Müşteri Aktarımı';
  renderImportStep();
}

function handleFileSelect(file) {
  if (!file) return;
  const status = document.getElementById('importFileStatus');
  if (status) status.textContent = `📂 ${file.name} okunuyor…`;

  const reader = new FileReader();
  reader.onload = (e) => {
    try {
      const data = new Uint8Array(e.target.result);
      const wb   = XLSX.read(data, { type: 'array', cellDates: false });
      const ws   = wb.Sheets[wb.SheetNames[0]];
      const json = XLSX.utils.sheet_to_json(ws, { raw: true, defval: '' });
      if (!json.length) { toast('Dosya boş veya okunamadı', 'error'); return; }
      importRawRows  = json;
      importHeaders  = Object.keys(json[0]);
      importMappings = autoDetectMapping(importHeaders);
      importStep = 2;
      renderImportStep();
      toast(`${file.name} başarıyla okundu — ${json.length} satır`, 'success');
    } catch (err) { toast('Dosya okunamadı: ' + err.message, 'error'); }
  };
  reader.readAsArrayBuffer(file);
}

function goToPreview() {
  const reqKey = getRequiredKey();
  if (!importMappings[reqKey]) {
    const label = getActiveFields().find(f => f.key === reqKey)?.label || reqKey;
    toast(`"${label}" sütununu eşleştirmeniz gerekiyor`, 'error');
    return;
  }
  importStep = 3;
  renderImportStep();
}

function executeImport() {
  const toImport = importPreviewRows.filter(r => r._status === 'ok');
  if (!toImport.length) { toast('İçe aktarılacak kayıt yok', 'error'); return; }

  let added = 0;

  const _cuImport = getCurrentUser();
  if (importType === 'client') {
    const clients = DB.getFiltered('clients');
    toImport.forEach(r => {
      clients.push({
        id: DB.genId(),
        name: r.name, phone: r.phone||'', demand: r.demand||'buy',
        location: r.location||'', budget: r.budget||'', rooms: r.rooms||'',
        source: r.source||'other', status: r.status||'new',
        birthday: r.birthday||'', notes: r.notes||'',
        createdAt: Date.now(), followupsDone: [],
        ownerId: _cuImport ? _cuImport.id : null,
      });
      added++;
    });
    DB.setFiltered('clients', clients);
    updateFollowupBadge();

  } else if (importType === 'owner') {
    const owners = DB.getFiltered('owners');
    toImport.forEach(r => {
      const phones = [];
      if (r.phone)  phones.push({ label: 'Cep', number: r.phone });
      if (r.phone2) phones.push({ label: 'İş',  number: r.phone2 });
      owners.push({
        id: DB.genId(),
        name: r.name, phone: r.phone||'', phone2: r.phone2||'',
        block: r.block||'', doorNo: r.doorNo||'', address: r.address||'',
        birthday: r.birthday||'', notes: r.notes||'',
        createdAt: Date.now(), files: [],
        ownerPhones: phones,
        ownerId: _cuImport ? _cuImport.id : null,
      });
      added++;
    });
    DB.setFiltered('owners', owners);
  } else {
    const properties = DB.getFiltered('properties');
    toImport.forEach(r => {
      properties.push({
        id: DB.genId(),
        title: r.title, type: r.type||'apartment',
        listingType: r.listingType||'sale', location: r.location||'',
        sqm: r.sqm||'', rooms: r.rooms||'', price: r.price||'',
        ownerName: r.ownerName||'', ownerPhone: r.ownerPhone||'',
        ownerBirthday: r.ownerBirthday||'', agent: r.agent||'',
        status: r.status||'active', contractEnd: r.contractEnd||'',
        createdAt: Date.now(),
      });
      added++;
    });
    DB.setFiltered('properties', properties);
  }

  updateAlertsBadge();
  const label     = getImportLabel();
  const page      = getSuccessPage();
  const pageLabel = getSuccessPageLabel();

  document.getElementById('importModalBody').innerHTML = `
    <div style="text-align:center;padding:40px 20px">
      <div style="font-size:56px;margin-bottom:16px">🎉</div>
      <div style="font-family:var(--font-serif);font-size:24px;font-weight:700;color:var(--text);margin-bottom:8px">${added} ${label} Aktarıldı!</div>
      <div style="font-size:13px;color:var(--text3);margin-bottom:28px">Kayıtlar başarıyla sisteme eklendi.</div>
      <div style="display:flex;gap:10px;justify-content:center">
        <button class="btn-secondary" onclick="closeImportModal()">Kapat</button>
        <button class="btn-primary" onclick="closeImportModal();navigate('${page}')">${pageLabel}</button>
      </div>
    </div>`;

  if (['clients','properties','owners','dashboard'].includes(currentPage)) renderPage(currentPage);
  toast(`${added} ${label.toLowerCase()} başarıyla içe aktarıldı!`, 'success');
}

// ── Template download (both types) ────────────────────────
function downloadTemplate() {
  if (importType === 'property') downloadPropertyTemplate();
  else if (importType === 'owner') downloadOwnerTemplate();
  else downloadClientTemplate();
}

function downloadClientTemplate() {
  const headers = ['Ad Soyad','Telefon','Talep (buy/rent)','Lokasyon','Bütçe','Oda','Kaynak','Durum','Doğum Tarihi','Notlar'];
  const rows = [
    ['Ayşe Yılmaz','0532 123 4567','buy','Kadıköy, İstanbul','4500000','3+1','Instagram','new','1990-05-15','Deniz manzarası tercih eder'],
    ['Mehmet Kaya','0545 987 6543','rent','Beşiktaş, İstanbul','30000','2+1','Sahibinden','contacted','1985-11-22',''],
    ['Zeynep Demir','0555 111 2233','buy','Ataşehir, İstanbul','7000000','4+1','referral','new','','Bahçeli villa istiyor'],
  ];
  const ws = XLSX.utils.aoa_to_sheet([headers, ...rows]);
  ws['!cols'] = [{wch:20},{wch:16},{wch:16},{wch:22},{wch:12},{wch:8},{wch:14},{wch:18},{wch:14},{wch:30}];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Müşteriler');
  const hints = [
    ['ALAN','ZORUNLU','GEÇERLİ DEĞERLER'],
    ['Ad Soyad','EVET','Herhangi metin'],
    ['Talep (buy/rent)','hayır','buy = satın almak · rent = kiralamak'],
    ['Kaynak','hayır','Sahibinden · Instagram · referral · signboard · other'],
    ['Durum','hayır','new · contacted · property shown · negotiation · closed'],
    ['Doğum Tarihi','hayır','YYYY-AA-GG (örn: 1990-05-15)'],
  ];
  const ws2 = XLSX.utils.aoa_to_sheet(hints);
  ws2['!cols'] = [{wch:22},{wch:10},{wch:50}];
  XLSX.utils.book_append_sheet(wb, ws2, 'Alan Açıklamaları');
  XLSX.writeFile(wb, 'estateflow_musteri_sablonu.xlsx');
  toast('Müşteri şablonu indirildi!', 'info');
}

function downloadPropertyTemplate() {
  const headers = ['İlan Başlığı','Gayrimenkul Tipi','İlan Türü (sale/rent)','Lokasyon','Metrekare','Oda','Fiyat','Mal Sahibi Adı','Mal Sahibi Telefonu','Mal Sahibi Doğum Tarihi','Sorumlu Danışman','Durum (active/sold…)','Sözleşme Bitiş Tarihi'];
  const rows = [
    ['Kadıköy 3+1 Daire','apartment','sale','Kadıköy, İstanbul','130','3+1','4800000','Hasan Bey','0533 100 2020','1965-03-10','Selin K.','active',''],
    ['Bodrum Deniz Manzaralı Villa','villa','sale','Bodrum, Muğla','320','5+2','12500000','Zeynep Hanım','0532 200 3030','1972-07-22','Can T.','active',''],
    ['Levent Ofis','commercial','rent','Levent, İstanbul','250','açık ofis','95000','ABC Holding','0212 400 5050','','Selin K.','rented','2026-12-31'],
  ];
  const ws = XLSX.utils.aoa_to_sheet([headers, ...rows]);
  ws['!cols'] = [{wch:26},{wch:18},{wch:20},{wch:22},{wch:12},{wch:10},{wch:12},{wch:18},{wch:20},{wch:22},{wch:14},{wch:20},{wch:22}];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Mülkler');
  const hints = [
    ['ALAN','ZORUNLU','GEÇERLİ DEĞERLER'],
    ['İlan Başlığı','EVET','Herhangi metin'],
    ['Gayrimenkul Tipi','hayır','apartment · villa · land · commercial'],
    ['İlan Türü','hayır','sale = satış · rent = kiralık'],
    ['Durum','hayır','active · sold · rented'],
    ['Sözleşme Bitiş Tarihi','hayır','YYYY-AA-GG (örn: 2026-12-31)'],
    ['Mal Sahibi Doğum Tarihi','hayır','YYYY-AA-GG (örn: 1970-06-15)'],
  ];
  const ws2 = XLSX.utils.aoa_to_sheet(hints);
  ws2['!cols'] = [{wch:26},{wch:10},{wch:50}];
  XLSX.utils.book_append_sheet(wb, ws2, 'Alan Açıklamaları');
  XLSX.writeFile(wb, 'estateflow_mulk_sablonu.xlsx');
  toast('Mülk şablonu indirildi!', 'info');
}



// ============ PROPERTY DETAIL DRAWER ============
function openDetailDrawer(propId) {
  const p = DB.getFiltered('properties').find(x => x.id === propId);
  if (!p) return;

  document.getElementById('drawerTitle').textContent = p.title;
  document.getElementById('detailOverlay').classList.add('open');

  const links = p.links || [];
  const files = p.files || [];

  // Meta info
  const metaRows = [
    ['Blok/Tip', translateType(p.type) || '—'],
    ['İlan Türü', p.listingType === 'sale' ? 'Satış' : 'Kiralık'],
    ['Lokasyon', p.location || '—'],
    ['Metrekare', p.sqm ? p.sqm + ' m²' : '—'],
    ['Oda', p.rooms || '—'],
    ['Fiyat', fmtCurrency(p.price)],
    ['Danışman', p.agent || '—'],
    ['Mal Sahibi', p.ownerName || '—'],
    ['Kapı No', p.doorNumber || '—'],
    ['M.S. Telefon', (() => {
      if (p.ownerPhones && p.ownerPhones.length) {
        return p.ownerPhones.filter(x=>x.number).map(x => (x.label ? x.label + ': ' : '') + x.number).join(' · ') || '—';
      }
      return p.ownerPhone || '—';
    })()],
    ['Durum', p.status ? ({active:'Aktif',sold:'Satıldı',rented:'Kiralandı'}[p.status]||p.status) : '—'],
    ['Yetk. Bitiş', p.contractEnd || '—'],
  ];

  const metaHTML = `<div class="drawer-meta-grid">` +
    metaRows.map(([k,v]) => `<div class="drawer-meta-item">
      <div class="drawer-meta-label">${k}</div>
      <div class="drawer-meta-value">${v}</div>
    </div>`).join('') + `</div>`;

  // Links
  let linksHTML = '';
  if (links.length) {
    const items = links.filter(l => l.url).map(l => {
      const display = l.title || l.url;
      const icon = getLinkIcon(l.url);
      return `<a class="link-item" href="${l.url}" target="_blank" rel="noopener">
        <span class="link-item-icon">${icon}</span>
        <div class="link-item-info">
          <div class="link-item-title">${display}</div>
          <div class="link-item-url">${l.url}</div>
        </div>
        <span style="font-size:12px;color:var(--text3)">↗</span>
      </a>`;
    }).join('');
    linksHTML = `<div class="drawer-section">
      <div class="drawer-section-title">🔗 Bağlantılar</div>
      <div class="link-list">${items}</div>
    </div>`;
  }

  // Files
  let filesHTML = '';
  if (files.length) {
    const items = files.map((f, i) => {
      const isImg = isImageFile(f);
      const isPdf = isPdfFile(f);
      if (isImg) {
        return `<div class="file-gallery-item fp-item" data-propid="${propId}" data-idx="${i}" data-action="preview">
          <img src="${f.data}" alt="">
          <div class="file-overlay"><span>🔍</span></div>
        </div>`;
      } else if (isPdf) {
        return `<div class="file-gallery-item fp-item" data-propid="${propId}" data-idx="${i}" data-action="preview">
          <div class="file-doc-thumb">
            <span>📋</span>
            <small>${f.name}</small>
          </div>
          <div class="file-overlay"><span>🔍</span></div>
        </div>`;
      } else {
        return `<div class="file-gallery-item fp-item" data-propid="${propId}" data-idx="${i}" data-action="download">
          <div class="file-doc-thumb">
            <span>${fileIcon(f.type)}</span>
            <small>${f.name}</small>
          </div>
          <div class="file-overlay"><span>⬇️</span></div>
        </div>`;
      }
    }).join('');
    filesHTML = `<div class="drawer-section">
      <div class="drawer-section-title">📎 Dosyalar & Kontrat</div>
      <div class="file-gallery" id="propFileGallery">${items}</div>
    </div>`;
  }

  // Action buttons
  const actionsHTML = `<div style="display:flex;gap:8px;margin-top:8px">
    <button class="btn-primary" onclick="editProperty('${p.id}');closeDetailDrawer()" style="flex:1">✏️ Düzenle</button>
    <button class="btn-secondary" onclick="deleteRecord('properties','${p.id}');closeDetailDrawer()" style="color:var(--red)">🗑 Sil</button>
  </div>`;

  document.getElementById('drawerBody').innerHTML =
    `<div class="drawer-section">
      <div class="drawer-section-title">📋 Genel Bilgiler</div>
      ${metaHTML}
    </div>` +
    (linksHTML || `<div class="drawer-section"><div class="drawer-section-title">🔗 Bağlantılar</div><div style="color:var(--text3);font-size:13px">Bağlantı eklenmemiş.</div></div>`) +
    (filesHTML || `<div class="drawer-section"><div class="drawer-section-title">📎 Dosyalar & Kontrat</div><div style="color:var(--text3);font-size:13px">Dosya yüklenmemiş.</div></div>`) +
    actionsHTML;

  // Dosya galerisi tıklama — event delegation ile
  const gallery = document.getElementById('propFileGallery');
  if (gallery) {
    gallery.addEventListener('click', function(e) {
      const item = e.target.closest('.fp-item');
      if (!item) return;
      const pid = item.dataset.propid;
      const idx = parseInt(item.dataset.idx, 10);
      const action = item.dataset.action;
      if (action === 'preview') openLightbox(pid, idx);
      else downloadFile(pid, idx);
    });
  }
}

function closeDetailDrawer() {
  document.getElementById('detailOverlay').classList.remove('open');
}

(function() {
  var _mdown = null;
  var ov = document.getElementById('detailOverlay');
  ov.addEventListener('mousedown', function(e) { _mdown = e.target; });
  ov.addEventListener('mouseup',   function(e) {
    if (_mdown === ov && e.target === ov) closeDetailDrawer();
    _mdown = null;
  });
})();

function getLinkIcon(url) {
  if (!url) return '🔗';
  const u = url.toLowerCase();
  if (u.includes('sahibinden'))  return '🏠';
  if (u.includes('hepsiemlak'))  return '🏠';
  if (u.includes('emlakjet'))    return '🏠';
  if (u.includes('zingat'))      return '🏠';
  if (u.includes('instagram'))   return '📸';
  if (u.includes('facebook'))    return '👤';
  if (u.includes('youtube'))     return '▶️';
  if (u.includes('maps') || u.includes('google')) return '📍';
  if (u.includes('drive'))       return '☁️';
  if (u.includes('dropbox'))     return '☁️';
  return '🔗';
}

// ════════════════════════════════════════════════════════════════
// DOSYA ÖNİZLEME — PDF.js ile kalıcı çözüm (file:// dahil)
// ════════════════════════════════════════════════════════════════

let _fpCurrentData = null;
let _fpCurrentName = '';
let _fpCurrentType = '';
let _fpBlobUrl     = null;

// PDF.js durum
let _pdfDoc        = null;
let _pdfPage       = 1;
let _pdfRendering  = false;

function dataURLtoBlob(dataURL) {
  try {
    const [head, b64] = dataURL.split(',');
    const mime = head.match(/:(.*?);/)[1];
    const bin  = atob(b64);
    const u8   = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
    return new Blob([u8], { type: mime });
  } catch(e) { return null; }
}

function _clearBlobUrl() {
  if (_fpBlobUrl) { try { URL.revokeObjectURL(_fpBlobUrl); } catch(e){} _fpBlobUrl = null; }
}

// data URL'den Uint8Array al (PDF.js için)
function _dataURLtoUint8Array(dataURL) {
  try {
    const b64  = dataURL.split(',')[1];
    const bin  = atob(b64);
    const u8   = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
    return u8;
  } catch(e) { return null; }
}

// PDF.js: belirtilen sayfayı canvas'a render et
function _pdfRenderPage(pageNum) {
  if (!_pdfDoc || _pdfRendering) return;
  _pdfRendering = true;
  _pdfDoc.getPage(pageNum).then(function(page) {
    const canvas  = document.getElementById('fpPdfCanvas');
    if (!canvas) { _pdfRendering = false; return; }
    const wrap    = document.getElementById('fpPdfScrollWrap');
    const maxW    = wrap ? wrap.clientWidth - 24 : window.innerWidth * 0.88;
    const viewport0 = page.getViewport({ scale: 1 });
    const scale   = Math.min(maxW / viewport0.width, 2.2);
    const viewport = page.getViewport({ scale });
    canvas.width  = viewport.width;
    canvas.height = viewport.height;
    page.render({ canvasContext: canvas.getContext('2d'), viewport }).promise.then(function() {
      _pdfRendering = false;
      // Sayfa bilgisini güncelle
      const info = document.getElementById('fpPdfPageInfo');
      if (info) info.textContent = pageNum + ' / ' + _pdfDoc.numPages;
      // Yükleniyor'u gizle
      const loading = document.getElementById('fpPdfLoading');
      if (loading) loading.style.display = 'none';
      // Scroll en üste
      if (wrap) wrap.scrollTop = 0;
    });
  }).catch(function() { _pdfRendering = false; });
}

function fpPdfPrev() {
  if (!_pdfDoc || _pdfPage <= 1) return;
  _pdfPage--;
  _pdfRenderPage(_pdfPage);
}

function fpPdfNext() {
  if (!_pdfDoc || _pdfPage >= _pdfDoc.numPages) return;
  _pdfPage++;
  _pdfRenderPage(_pdfPage);
}

// PDF.js ile yükle ve render et
function _loadPdfJs(dataURL) {
  // PDF.js worker ayarı — CDN'den
  if (window.pdfjsLib) {
    window.pdfjsLib.GlobalWorkerOptions.workerSrc =
      'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
    const u8 = _dataURLtoUint8Array(dataURL);
    if (!u8) { _showGenericBtn('📋', _fpCurrentName, 'PDF verisi okunamadı.'); return; }
    const loading = document.getElementById('fpPdfLoading');
    if (loading) loading.style.display = 'flex';
    pdfjsLib.getDocument({ data: u8 }).promise.then(function(pdfDoc) {
      _pdfDoc  = pdfDoc;
      _pdfPage = 1;
      // Sayfa navbar
      const nav = document.getElementById('fpPdfToolbar');
      if (nav) nav.style.display = pdfDoc.numPages > 1 ? 'flex' : 'none';
      _pdfRenderPage(1);
    }).catch(function(err) {
      _showGenericBtn('📋', _fpCurrentName, 'PDF açılamadı: ' + err.message);
    });
  } else {
    // PDF.js yüklenmediyse fallback
    _showGenericBtn('📋', _fpCurrentName, 'PDF.js yüklenemedi.');
  }
}

function fpOpenNewTab() {
  if (!_fpCurrentData) return;
  const isImg = (_fpCurrentType||'').startsWith('image/') || /\.(jpe?g|png|gif|webp|bmp)$/i.test(_fpCurrentName||'');
  const isPdf = _fpCurrentType === 'application/pdf' || /\.pdf$/i.test(_fpCurrentName||'');
  // Blob URL dene
  try {
    const blob = dataURLtoBlob(_fpCurrentData);
    if (blob) {
      const burl = URL.createObjectURL(blob);
      const win  = window.open(burl, '_blank');
      if (win) { setTimeout(function(){ URL.revokeObjectURL(burl); }, 10000); return; }
    }
  } catch(e) {}
  // Fallback: document.write
  try {
    const win = window.open('', '_blank');
    if (!win) return;
    if (isImg) {
      win.document.write('<!DOCTYPE html><html><head><title>' + (_fpCurrentName||'Resim') + '</title>' +
        '<style>*{margin:0;padding:0}body{background:#111;display:flex;align-items:center;justify-content:center;min-height:100vh}' +
        'img{max-width:98vw;max-height:98vh;object-fit:contain;border-radius:4px}</style></head>' +
        '<body><img src="' + _fpCurrentData + '"></body></html>');
    } else if (isPdf) {
      win.document.write('<!DOCTYPE html><html><head><title>' + (_fpCurrentName||'PDF') + '</title>' +
        '<style>*{margin:0;padding:0}body,html{height:100%;overflow:hidden}embed{width:100%;height:100%;display:block}</style></head>' +
        '<body><embed src="' + _fpCurrentData + '" type="application/pdf" width="100%" height="100%"></body></html>');
    }
    win.document.close();
  } catch(e) {}
}

function fpDownload() {
  if (!_fpCurrentData) return;
  try {
    const blob = dataURLtoBlob(_fpCurrentData);
    const url  = blob ? URL.createObjectURL(blob) : _fpCurrentData;
    const a    = document.createElement('a');
    a.href = url; a.download = _fpCurrentName || 'dosya';
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
    if (blob) setTimeout(function(){ URL.revokeObjectURL(url); }, 3000);
  } catch(e) { toast('İndirme başlatılamadı.', 'error'); }
}

function openFilePreview(fileData, fileName, fileType) {
  if (!fileData) return;
  _fpCurrentData = fileData;
  _fpCurrentName = fileName || 'dosya';
  _fpCurrentType = fileType || '';
  _pdfDoc = null; _pdfPage = 1; _pdfRendering = false;

  const overlay   = document.getElementById('filePreviewOverlay');
  const imgWrap   = document.getElementById('fpImgWrap');
  const canvasEl  = document.getElementById('fpCanvas');
  const imgEl     = document.getElementById('fpImg');
  const pdfWrap   = document.getElementById('fpPdfWrap');
  const genEl     = document.getElementById('fpGeneric');
  const nameEl    = document.getElementById('fpFileName');
  const newTabBtn = document.getElementById('fpNewTabBtn');
  const pdfLoading = document.getElementById('fpPdfLoading');
  const pdfCanvas  = document.getElementById('fpPdfCanvas');

  // Sıfırla
  imgWrap.style.display  = 'none';
  canvasEl.style.display = 'none';
  imgEl.style.display    = 'none';
  pdfWrap.style.display  = 'none';
  genEl.style.display    = 'none';
  imgEl.src = '';
  if (pdfCanvas) pdfCanvas.width = 0;
  if (pdfLoading) pdfLoading.style.display = 'flex';
  newTabBtn.style.display = 'none';
  _clearBlobUrl();
  nameEl.textContent = fileName || '';

  const t     = (fileType||'').toLowerCase();
  const isImg = t.startsWith('image/') || /\.(jpe?g|png|gif|webp|bmp|svg)$/i.test(fileName||'');
  const isPdf = t === 'application/pdf' || /\.pdf$/i.test(fileName||'');

  // ── Resim ─────────────────────────────────────────
  if (isImg) {
    newTabBtn.style.display = 'inline-flex';
    imgWrap.style.display   = 'block';
    var probe = new Image();
    probe.onload = function() { imgEl.src = fileData; imgEl.style.display = 'block'; };
    probe.onerror = function() {
      var probe2 = new Image();
      probe2.onload = function() {
        var mw = Math.floor(window.innerWidth * 0.88);
        var mh = Math.floor(window.innerHeight * 0.84) - 60;
        var r  = Math.min(mw / probe2.naturalWidth, mh / probe2.naturalHeight, 1);
        canvasEl.width  = Math.round(probe2.naturalWidth  * r);
        canvasEl.height = Math.round(probe2.naturalHeight * r);
        canvasEl.getContext('2d').drawImage(probe2, 0, 0, canvasEl.width, canvasEl.height);
        canvasEl.style.display = 'block';
      };
      probe2.onerror = function() {
        imgWrap.style.display = 'none';
        _showGenericBtn('🖼️', fileName, 'Resim açılamıyor.');
      };
      try { var b = dataURLtoBlob(fileData); probe2.src = b ? URL.createObjectURL(b) : fileData; }
      catch(e) { probe2.src = fileData; }
    };
    probe.src = fileData;

  // ── PDF — PDF.js ile canvas render ────────────────
  } else if (isPdf) {
    newTabBtn.style.display = 'inline-flex';
    pdfWrap.style.display   = 'block';
    _loadPdfJs(fileData);

  // ── Diğer ─────────────────────────────────────────
  } else {
    var icons = {doc:'📝',docx:'📝',xls:'📊',xlsx:'📊',ppt:'📋',pptx:'📋',txt:'📄',zip:'📦',rar:'📦'};
    var ext = (fileName||'').split('.').pop().toLowerCase();
    _showGeneric(icons[ext]||'📄', fileName, 'Bu dosya türü görüntülenemiyor.');
  }

  overlay.style.display = 'flex';
}

function _showGeneric(icon, name, desc) {
  document.getElementById('fpGenericIcon').textContent = icon;
  document.getElementById('fpGenericName').textContent = name || '';
  document.getElementById('fpGenericDesc').textContent = desc || '';
  document.getElementById('fpGeneric').style.display   = 'block';
}

function _showGenericBtn(icon, name, desc) {
  _showGeneric(icon, name, desc);
  document.getElementById('fpGenericDesc').innerHTML = desc +
    '<br><button onclick="fpOpenNewTab()" style="margin-top:14px;display:inline-block;background:#c9a84c;color:#000;border:none;border-radius:8px;padding:10px 24px;font-size:13px;font-weight:700;cursor:pointer;font-family:inherit">↗ Yeni Pencerede Aç</button>';
}

function closeFilePreview() {
  var ov  = document.getElementById('filePreviewOverlay');
  var img = document.getElementById('fpImg');
  var cv  = document.getElementById('fpCanvas');
  var pv  = document.getElementById('fpPdfCanvas');
  if (ov)  ov.style.display  = 'none';
  if (img) img.src = '';
  if (cv)  { cv.style.display = 'none'; cv.width = 0; }
  if (pv)  pv.width = 0;
  _clearBlobUrl();
  _fpCurrentData = null;
  _pdfDoc = null;
}

function openLightbox(propId, fileIdx) {
  var p = DB.getFiltered('properties').find(function(x){ return x.id === propId; });
  if (!p || !p.files || !p.files[fileIdx]) return;
  var f = p.files[fileIdx];
  openFilePreview(f.data, f.name, f.type);
}
function closeLightbox() { closeFilePreview(); }

document.addEventListener('keydown', function(e) {
  if (e.key === 'Escape') { closeFilePreview(); closeDetailDrawer(); }
});

// ── Dosya indirme / önizleme yardımcısı ──────────────────
function _downloadBlob(fileData, fileName, fileType) {
  // Resim ve PDF'leri önizle, diğerlerini indir
  const t     = (fileType || '').toLowerCase();
  const isImg = t.startsWith('image/') || /\.(jpg|jpeg|png|gif|webp)$/i.test(fileName || '');
  const isPdf = t === 'application/pdf' || /\.pdf$/i.test(fileName || '');
  if (isImg || isPdf) {
    openFilePreview(fileData, fileName, fileType);
    return;
  }
  // Diğerleri: blob ile indir
  const blob = dataURLtoBlob(fileData);
  if (blob) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = fileName || 'dosya';
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 2000);
  }
}

function downloadFile(propId, fileIdx) {
  const p = DB.getFiltered('properties').find(x => x.id === propId);
  if (!p || !p.files || !p.files[fileIdx]) return;
  const f = p.files[fileIdx];
  _downloadBlob(f.data, f.name, f.type);
}



// ============ KİRA KONTRATLARI ============
let contractSearchFilter = '';
let contractStatusFilter = '';
let _contractFiles = [];   // temp file state for modal

function filterContracts(val) {
  contractSearchFilter = val.toLowerCase();
  renderContracts();
}
function filterContractStatus(val) {
  contractStatusFilter = val;
  renderContracts();
}

function contractDaysStatus(endDate, contractStatus) {
  const cs = contractStatus || 'active';
  if (cs === 'vacated') return { label: 'Kiracı Çıktı', cls: 'gray',  cardCls: 'vacated' };
  if (cs === 'renewed') return { label: 'Yenilendi',    cls: 'blue',  cardCls: 'renewed' };
  if (!endDate) return { label: '—', cls: 'gray', cardCls: '' };
  const d = getDaysUntil(endDate);
  if (d === null) return { label: '—', cls: 'gray', cardCls: '' };
  if (d < 0)    return { label: Math.abs(d) + ' gün geçti!', cls: 'red',   cardCls: 'expired' };
  if (d === 0)  return { label: 'Bugün bitiyor!',            cls: 'red',   cardCls: 'expired' };
  if (d <= 14)  return { label: d + ' gün kaldı',            cls: 'red',   cardCls: 'expiring-soon' };
  if (d <= 30)  return { label: d + ' gün kaldı',            cls: 'amber', cardCls: 'expiring-soon' };
  return { label: d + ' gün kaldı', cls: 'green', cardCls: 'active-ok' };
}

function renderContracts() {
  try {
  // Sync filter UI elements with current filter state
  const searchEl = document.querySelector('#page-contracts .search-input');
  if (searchEl && contractSearchFilter !== undefined) searchEl.value = contractSearchFilter;
  let contracts = DB.getFiltered('contracts');

  // Apply filters
  contracts = contracts.filter(ct => {
    const q = contractSearchFilter;
    if (q) {
      const searchable = [ct.propertyTitle, ct.ownerName, ct.tenantName, ct.notes].join(' ').toLowerCase();
      if (!searchable.includes(q)) return false;
    }
    if (contractStatusFilter) {
      const cs = ct.contractStatus || 'active';
      const st = contractDaysStatus(ct.endDate, cs);
      if (contractStatusFilter === 'active'   && st.cardCls !== 'active-ok')     return false;
      if (contractStatusFilter === 'expiring' && st.cardCls !== 'expiring-soon') return false;
      if (contractStatusFilter === 'expired'  && st.cardCls !== 'expired')       return false;
      if (contractStatusFilter === 'renewed'  && cs !== 'renewed')               return false;
      if (contractStatusFilter === 'vacated'  && cs !== 'vacated')               return false;
    }
    return true;
  });

  const grid = document.getElementById('contractsGrid');
  if (!grid) return;

  if (!contracts.length) {
    grid.innerHTML = `<div class="empty-state" style="grid-column:1/-1">
      <div class="empty-icon">📄</div>
      <div class="empty-text">Henüz kira kontratı eklenmedi.</div><div style="font-size:12px;color:var(--text3);margin-top:8px">Yukarıdaki "+" butonuna tıklayarak ilk kontratınızı ekleyin.</div>
    </div>`;
    return;
  }

  // Sort: expired first, then expiring soon, then active, then no date
  contracts.sort((a, b) => {
    const da = getDaysUntil(a.endDate) ?? 99999;
    const db = getDaysUntil(b.endDate) ?? 99999;
    return da - db;
  });

  grid.innerHTML = contracts.map(ct => {
    const cs = ct.contractStatus || 'active';
    const st = contractDaysStatus(ct.endDate, cs);
    const rent = ct.rentAmount ? fmtCurrency(ct.rentAmount) + (ct.rentPeriod === 'yearly' ? '/yıl' : '/ay') : '—';

    // Status badge chip
    const statusChips = {
      active:  '<span class="contract-status-badge csb-active">🟢 Aktif</span>',
      expiring:'<span class="contract-status-badge csb-expiring">🟡 Yakında Bitiyor</span>',
      expired: '<span class="contract-status-badge csb-expired">🔴 Süresi Doldu</span>',
      renewed: '<span class="contract-status-badge csb-renewed">🔵 Yenilendi</span>',
      vacated: '<span class="contract-status-badge csb-vacated">⚫ Kiracı Çıktı</span>',
    };
    const chipKey = cs === 'vacated' ? 'vacated' : cs === 'renewed' ? 'renewed' :
                    st.cardCls === 'expired' ? 'expired' :
                    st.cardCls === 'expiring-soon' ? 'expiring' : 'active';
    const statusChip = statusChips[chipKey] || '';

    // Vacated/renewed extra info
    const extraInfo = cs === 'vacated' && ct.vacatedDate
      ? `<div class="contract-info-row"><span class="contract-info-label">📅 Çıkış Tarihi</span><span class="contract-info-value">${ct.vacatedDate}</span></div>`
      : cs === 'renewed' && ct.renewedDate
      ? `<div class="contract-info-row"><span class="contract-info-label">🔄 Yenileme</span><span class="contract-info-value">${ct.renewedDate}</span></div>`
      : '';

    // Files strip
    const filesHTML = (ct.files || []).length ? `
      <div class="contract-files-strip">
        ${(ct.files).map((f, i) => {
          const isImg = isImageFile(f);
          const isPdf = isPdfFile(f);
          if (isImg) {
            return `<img class="contract-file-thumb" src="${f.data}" alt="${f.name}" onclick="openContractFileLightbox('${ct.id}', ${i})" title="${f.name}">`;
          } else if (isPdf) {
            return `<div class="contract-file-doc" onclick="openContractFileLightbox('${ct.id}', ${i})" title="${f.name}">📋<small>${f.name.split('.').pop().toUpperCase()}</small></div>`;
          } else {
            return `<div class="contract-file-doc" onclick="downloadContractFile('${ct.id}', ${i})" title="${f.name}">${fileIcon(f.type)}<small>${f.name.split('.').pop().toUpperCase()}</small></div>`;
          }
        }).join('')}
      </div>` : '';

    // Footer buttons vary by current status
    const footerBtns = cs === 'vacated'
      ? `<button class="btn-sm btn-sm-gold" onclick="showContractModal('${ct.id}')" style="flex:1">✏️ Düzenle</button>
         <button class="btn-sm" style="background:var(--green-dim);color:var(--green)" onclick="setContractStatus('${ct.id}','active')">↩ Aktife Al</button>
         <button class="btn-danger" onclick="deleteRecord('contracts','${ct.id}')">✕</button>`
      : cs === 'renewed'
      ? `<button class="btn-sm btn-sm-gold" onclick="showContractModal('${ct.id}')" style="flex:1">✏️ Düzenle</button>
         <button class="btn-sm" style="background:var(--green-dim);color:var(--green)" onclick="setContractStatus('${ct.id}','active')">↩ Aktife Al</button>
         <button class="btn-danger" onclick="deleteRecord('contracts','${ct.id}')">✕</button>`
      : `<button class="btn-sm btn-sm-gold" onclick="showContractModal('${ct.id}')" style="flex:1">✏️ Düzenle</button>
         <button class="btn-sm" style="background:var(--blue-dim);color:var(--blue);font-size:11px" onclick="setContractStatus('${ct.id}','renewed')" title="Kontrat yenilendi olarak işaretle">🔄 Yenilendi</button>
         <button class="btn-sm" style="background:var(--surface3);color:var(--text2);font-size:11px" onclick="setContractStatus('${ct.id}','vacated')" title="Kiracı çıktı olarak işaretle">🚪 Çıktı</button>
         <button class="btn-danger" onclick="deleteRecord('contracts','${ct.id}')">✕</button>`;

    return `
    <div class="contract-card ${st.cardCls}">
      <div class="contract-card-header">
        <div class="contract-card-icon">📄</div>
        <div style="flex:1;min-width:0">
          <div class="contract-card-title">${ct.propertyTitle || '—'}${statusChip}</div>
          <div class="contract-card-sub">${ct.startDate || '?'} → ${ct.endDate || '?'}</div>
        </div>
        <span class="contract-days-label ${st.cls}">${st.label}</span>
      </div>
      ${filesHTML}
      <div class="contract-card-body">
        <div class="contract-info-row">
          <span class="contract-info-label">🏠 Mülk</span>
          <span class="contract-info-value">${ct.propertyTitle || '—'}${ct.propertyLocation ? ' · ' + ct.propertyLocation : ''}${ct.doorNumber ? ' · <strong>No: ' + ct.doorNumber + '</strong>' : ''}</span>
        </div>
        <div class="contract-info-row">
          <span class="contract-info-label">👤 Mal Sahibi</span>
          <span class="contract-info-value">${ct.ownerName || '—'}${ct.ownerPhone ? '<br><span style="color:var(--text3)">' + ct.ownerPhone + '</span>' : ''}</span>
        </div>
        <div class="contract-info-row">
          <span class="contract-info-label">🧑 Kiracı</span>
          <span class="contract-info-value">${ct.tenantName || '—'}${ct.tenantPhone ? '<br><span style="color:var(--text3)">' + ct.tenantPhone + '</span>' : ''}</span>
        </div>
        <div class="contract-info-row">
          <span class="contract-info-label">💰 Kira</span>
          <span class="contract-info-value" style="color:var(--gold);font-weight:600">${rent}</span>
        </div>
        <div class="contract-info-row">
          <span class="contract-info-label">📋 Depozito</span>
          <span class="contract-info-value">${ct.deposit ? fmtCurrency(ct.deposit) : '—'}</span>
        </div>
        ${extraInfo}
        ${ct.notes ? `<div class="contract-info-row"><span class="contract-info-label">📝 Not</span><span class="contract-info-value" style="color:var(--text2)">${ct.notes}</span></div>` : ''}
      </div>
      <div class="contract-card-footer" style="flex-wrap:wrap;gap:6px">${footerBtns}</div>
    </div>`;
  }).join('');
  } catch(err) {
    console.error('renderContracts error:', err);
    const grid = document.getElementById('contractsGrid');
    if (grid) grid.innerHTML = '<div class="empty-state"><div class="empty-icon">⚠️</div><div class="empty-text">Gösterim hatası: ' + err.message + '</div></div>';
  }
}


function setContractStatus(contractId, status) {
  const contracts = DB.getFiltered('contracts');
  const idx = contracts.findIndex(x => x.id === contractId);
  if (idx === -1) return;
  contracts[idx].contractStatus = status;
  if (status === 'vacated') {
    contracts[idx].vacatedDate = new Date().toISOString().split('T')[0];
  }
  if (status === 'renewed') {
    contracts[idx].renewedDate = new Date().toISOString().split('T')[0];
    // Extend end date by 1 year from current end date (or today if no end date)
    const oldEnd = contracts[idx].endDate;
    if (oldEnd) {
      const parts = oldEnd.split('-').map(Number);
      const newEnd = new Date(parts[0] + 1, parts[1] - 1, parts[2]);
      contracts[idx].endDate = newEnd.getFullYear() + '-' +
        String(newEnd.getMonth() + 1).padStart(2,'0') + '-' +
        String(newEnd.getDate()).padStart(2,'0');
      contracts[idx].startDate = new Date().toISOString().split('T')[0];
    }
    contracts[idx].contractStatus = 'active'; // reset to active after renewal
  }
  DB.setFiltered('contracts', contracts);
  updateAlertsBadge();
  renderContracts();
  const labels = { vacated: 'Kiracı çıkışı kaydedildi.', renewed: 'Kontrat yenileme kaydedildi.', active: 'Kontrat aktife alındı.' };
  toast(labels[status] || 'Güncellendi.', 'success');
}

// ── Kontrat dosya önizleme ────────────────────────────────
function openContractFileLightbox(contractId, fileIdx) {
  const ct = DB.getFiltered('contracts').find(x => x.id === contractId);
  if (!ct || !ct.files || !ct.files[fileIdx]) return;
  const f = ct.files[fileIdx];
  openFilePreview(f.data, f.name, f.type);
}

function downloadContractFile(contractId, fileIdx) {
  const ct = DB.getFiltered('contracts').find(x => x.id === contractId);
  if (!ct || !ct.files || !ct.files[fileIdx]) return;
  const f = ct.files[fileIdx];
  _downloadBlob(f.data, f.name, f.type);
}

// ── Contract modal ────────────────────────────────────────
function showContractModal(existingId) {
  const existing = existingId ? DB.getFiltered('contracts').find(x => x.id === existingId) : null;
  const v = existing || {};

  // Pre-populate from linked property if available
  const properties = DB.getFiltered('properties');
  const clients    = DB.getFiltered('clients');

  _contractFiles = (v.files || []).map(f => ({...f}));

  // Make modal wide
  document.querySelector('.modal')?.classList.add('modal-wide');

  openModal(existing ? 'Kontratı Düzenle' : 'Yeni Kira Kontratı', `
    <div class="form-grid">

      <div class="form-group full" style="grid-column:1/-1">
        <div style="font-size:11px;font-weight:600;color:var(--text3);text-transform:uppercase;letter-spacing:1.5px;margin-bottom:10px;padding-bottom:6px;border-bottom:1px solid var(--border)">🏠 Mülk Bilgileri</div>
      </div>

      <div class="form-group full">
        <label>Mülk Seç (opsiyonel – otomatik doldurur)</label>
        <select id="f_propLink" onchange="autofillContractFromProperty(this.value)">
          <option value="">— Listeden seç veya manuel gir —</option>
          ${properties.map(p => `<option value="${p.id}" ${v.linkedPropertyId === p.id ? 'selected' : ''}>${p.title} · ${p.location || ''}</option>`).join('')}
        </select>
      </div>
      <div class="form-group full">
        <label>Mülk Başlığı *</label>
        <input id="f_propertyTitle" value="${v.propertyTitle||''}" placeholder="örn. Kadıköy 3+1 Daire">
      </div>
      <div class="form-group">
        <label>Mülk Lokasyonu</label>
        <input id="f_propertyLocation" value="${v.propertyLocation||''}" placeholder="İlçe, Şehir">
      </div>
      <div class="form-group">
        <label>Mülk Tipi</label>
        <select id="f_propertyType">
          ${[['apartment','Daire'],['villa','Villa'],['land','Arsa'],['commercial','Ticari'],['A1','A1'],['A2','A2'],['A3','A3'],['A4','A4'],['B1','B1'],['B2','B2'],['B3','B3'],['B4','B4'],['G1','G1'],['G2','G2'],['ara-blok','Ara Blok'],['GD1','GD1'],['GD2','GD2'],['GD3','GD3'],['is-hani','İş Hanı Bloğu'],['carsi','Çarşı Bloğu']].map(([val,lbl]) =>
            `<option value="${val}" ${v.propertyType===val?'selected':''}>${lbl}</option>`).join('')}
        </select>
      </div>
      <div class="form-group" id="contractDoorGroup" style="display:flex">
        <label>Kapı No</label>
        <input id="f_contractDoor" value="${v.doorNumber||''}" placeholder="örn. 12" list="contractDoorList">
        <datalist id="contractDoorList">${Array.from({length:100},(_,i)=>`<option value="${i+1}">`).join('')}</datalist>
      </div>

      <div class="form-group full" style="grid-column:1/-1;margin-top:4px">
        <div style="font-size:11px;font-weight:600;color:var(--text3);text-transform:uppercase;letter-spacing:1.5px;margin-bottom:10px;padding-bottom:6px;border-bottom:1px solid var(--border)">👤 Mal Sahibi Bilgileri</div>
      </div>
      <div class="form-group">
        <label>Mal Sahibi Adı *</label>
        <input id="f_ownerName" value="${v.ownerName||''}" placeholder="Ad Soyad">
      </div>
      <div class="form-group">
        <label>Mal Sahibi Telefonu</label>
        <input id="f_ownerPhone" value="${v.ownerPhone||''}" placeholder="+90 555…">
      </div>
      <div class="form-group">
        <label>Mal Sahibi TC/Kimlik No</label>
        <input id="f_ownerTC" value="${v.ownerTC||''}" placeholder="XXXXXXXXXXX">
      </div>
      <div class="form-group">
        <label>Mal Sahibi Doğum Tarihi</label>
        <input id="f_ownerBday" type="date" value="${v.ownerBday||''}">
      </div>

      <div class="form-group full" style="grid-column:1/-1;margin-top:4px">
        <div style="font-size:11px;font-weight:600;color:var(--text3);text-transform:uppercase;letter-spacing:1.5px;margin-bottom:10px;padding-bottom:6px;border-bottom:1px solid var(--border)">🧑 Kiracı Bilgileri</div>
      </div>
      <div class="form-group">
        <label>Kiracı Seç (opsiyonel)</label>
        <select id="f_tenantLink" onchange="autofillContractTenant(this.value)">
          <option value="">— Listeden seç veya manuel gir —</option>
          ${clients.map(cl => `<option value="${cl.id}" ${v.linkedTenantId === cl.id ? 'selected' : ''}>${cl.name} · ${cl.phone||''}</option>`).join('')}
        </select>
      </div>
      <div class="form-group"></div>
      <div class="form-group">
        <label>Kiracı Adı *</label>
        <input id="f_tenantName" value="${v.tenantName||''}" placeholder="Ad Soyad">
      </div>
      <div class="form-group">
        <label>Kiracı Telefonu</label>
        <input id="f_tenantPhone" value="${v.tenantPhone||''}" placeholder="+90 555…">
      </div>
      <div class="form-group">
        <label>Kiracı TC/Kimlik No</label>
        <input id="f_tenantTC" value="${v.tenantTC||''}" placeholder="XXXXXXXXXXX">
      </div>
      <div class="form-group">
        <label>Kiracı Doğum Tarihi</label>
        <input id="f_tenantBday" type="date" value="${v.tenantBday||''}">
      </div>

      <div class="form-group full" style="grid-column:1/-1;margin-top:4px">
        <div style="font-size:11px;font-weight:600;color:var(--text3);text-transform:uppercase;letter-spacing:1.5px;margin-bottom:10px;padding-bottom:6px;border-bottom:1px solid var(--border)">📋 Kontrat Detayları</div>
      </div>
      <div class="form-group">
        <label>Kontrat Başlangıç Tarihi *</label>
        <input id="f_startDate" type="date" value="${v.startDate||''}" onchange="autoSetContractEndDate(this.value)">
      </div>
      <div class="form-group">
        <label>Kontrat Bitiş Tarihi *</label>
        <input id="f_endDate" type="date" value="${v.endDate||''}">
      </div>
      <div class="form-group">
        <label>Kira Tutarı (₺)</label>
        <input id="f_rentAmount" type="text" inputmode="numeric" value="${formatMoneyInput(v.rentAmount||'')}" placeholder="0">
      </div>
      <div class="form-group">
        <label>Kira Dönemi</label>
        <select id="f_rentPeriod">
          <option value="monthly" ${v.rentPeriod==='monthly'||!v.rentPeriod?'selected':''}>Aylık</option>
          <option value="yearly"  ${v.rentPeriod==='yearly'?'selected':''}>Yıllık</option>
        </select>
      </div>
      <div class="form-group">
        <label>Depozito (₺)</label>
        <input id="f_deposit" type="text" inputmode="numeric" value="${formatMoneyInput(v.deposit||'')}" placeholder="0">
      </div>
      <div class="form-group">
        <label>Kontrat No / Referans</label>
        <input id="f_contractNo" value="${v.contractNo||''}" placeholder="K-2024-001">
      </div>
      <div class="form-group full">
        <label>Notlar</label>
        <textarea id="f_notes" placeholder="Kontrat ile ilgili notlar…">${v.notes||''}</textarea>
      </div>
    </div>

    <!-- FILE UPLOAD -->
    <div class="section-divider">📎 Kontrat Dosyaları (Fotoğraf / PDF / Belge)</div>
    <div class="file-drop-zone" id="contractFileDropZone">
      <input type="file" id="contractFileInput" accept="image/*,.pdf,.doc,.docx" multiple onchange="handleContractFiles(this.files)">
      <div class="file-drop-zone-text">📎 Kontrat fotoğrafı, PDF veya belge yükleyin (sürükle-bırak veya tıkla) · maks 4MB/dosya</div>
    </div>
    <div class="file-chips" id="contractFilesContainer"></div>

    <div class="form-actions">
      <button type="button" class="btn-secondary" onclick="closeModal()">İptal</button>
      <button type="button" class="btn-primary" onclick="saveContract('${existingId||''}')">${existing ? 'Güncelle' : 'Kontrat Kaydet'}</button>
    </div>`);

  setTimeout(() => {
    renderContractFilesPreview();
    bindMoneyInputsById(['f_rentAmount','f_deposit']);
    const dz = document.getElementById('contractFileDropZone');
    if (!dz) return;
    dz.addEventListener('dragover', e => { e.preventDefault(); dz.classList.add('drag-over'); });
    dz.addEventListener('dragleave', () => dz.classList.remove('drag-over'));
    dz.addEventListener('drop', e => {
      e.preventDefault(); dz.classList.remove('drag-over');
      handleContractFiles(e.dataTransfer.files);
    });
  }, 40);
}

// Auto-fill from selected property
function autofillContractFromProperty(propId) {
  if (!propId) return;
  const p = DB.getFiltered('properties').find(x => x.id === propId);
  if (!p) return;
  const set = (id, val) => { const el = document.getElementById(id); if (el && val) el.value = val; };
  set('f_propertyTitle',    p.title);
  set('f_propertyLocation', p.location);
  set('f_propertyType',     p.type);
  set('f_ownerName',        p.ownerName);
  const firstPhone = (p.ownerPhones && p.ownerPhones.length)
    ? (p.ownerPhones.find(x=>x.number) || {}).number || p.ownerPhone || ''
    : p.ownerPhone || '';
  set('f_ownerPhone', firstPhone);
  set('f_ownerBday',        p.ownerBirthday);
  // Door number autofill
  const door = document.getElementById('f_contractDoor');
  if (door && p.doorNumber) door.value = p.doorNumber;
}

// Auto-fill tenant from selected client
function autofillContractTenant(clientId) {
  if (!clientId) return;
  const cl = DB.getFiltered('clients').find(x => x.id === clientId);
  if (!cl) return;
  const set = (id, val) => { const el = document.getElementById(id); if (el && val) el.value = val; };
  set('f_tenantName',  cl.name);
  set('f_tenantPhone', cl.phone);
  set('f_tenantBday',  cl.birthday);
}

// File handling for contract modal
function handleContractFiles(fileList) {
  if (!fileList || !fileList.length) return;
  const MAX = 4 * 1024 * 1024;
  Array.from(fileList).forEach(file => {
    if (file.size > MAX) { toast(file.name + ' çok büyük (maks 4MB)', 'error'); return; }
    const reader = new FileReader();
    reader.onload = (e) => {
      const alreadyExists = _contractFiles.some(function(x){ return x.name === file.name && x.size === file.size && x.data === e.target.result; });
      if (alreadyExists) return;
      _contractFiles.push({
        id: Date.now().toString(36) + Math.random().toString(36).slice(2,5),
        name: file.name, type: file.type, size: file.size, data: e.target.result
      });
      renderContractFilesPreview();
    };
    reader.readAsDataURL(file);
  });
}

function renderContractFilesPreview() {
  const container = document.getElementById('contractFilesContainer');
  if (!container) return;
  if (!_contractFiles.length) { container.innerHTML = ''; return; }
  container.innerHTML = _contractFiles.map((f, i) => {
    const isImg = isImageFile(f);
    const thumb = isImg
      ? `<img class="file-chip-thumb" src="${f.data}" alt="${f.name}">`
      : `<div class="file-chip-doc">${fileIcon(f.type)}</div>`;
    const kb = (f.size / 1024).toFixed(0);
    return `<div class="file-chip">
      ${thumb}
      <div class="file-chip-info">
        <div class="file-chip-name" title="${f.name}">${f.name}</div>
        <div class="file-chip-size">${kb} KB</div>
      </div>
      <button class="file-chip-rm" onclick="removeContractFile(${i})">✕</button>
    </div>`;
  }).join('');
}

function removeContractFile(i) {
  _contractFiles.splice(i, 1);
  renderContractFilesPreview();
}


function autoSetContractEndDate(startVal) {
  if (!startVal) return;
  const endEl = document.getElementById('f_endDate');
  if (!endEl) return;
  // Always recalculate end date as 1 year after the selected start date
  const [y, m, d] = startVal.split('-').map(Number);
  if (!y || !m || !d) return;
  const end = new Date(y + 1, m - 1, d);
  endEl.value = end.getFullYear() + '-' +
    String(end.getMonth() + 1).padStart(2, '0') + '-' +
    String(end.getDate()).padStart(2, '0');
}

// Save contract
function saveContract(existingId) {
  const propertyTitle = document.getElementById('f_propertyTitle').value.trim();
  const ownerName     = document.getElementById('f_ownerName').value.trim();
  const tenantName    = document.getElementById('f_tenantName').value.trim();
  const startDate     = document.getElementById('f_startDate').value;
  const endDate       = document.getElementById('f_endDate').value;

  if (!propertyTitle) { toast('Mülk başlığı zorunludur', 'error'); return; }

  const contracts = DB.getFiltered('contracts');
  const rec = {
    id: existingId || DB.genId(),
    linkedPropertyId: document.getElementById('f_propLink').value || '',
    linkedTenantId:   document.getElementById('f_tenantLink').value || '',
    propertyTitle,
    propertyLocation: document.getElementById('f_propertyLocation').value.trim(),
    propertyType:     document.getElementById('f_propertyType').value,
    doorNumber:       document.getElementById('f_contractDoor') ? document.getElementById('f_contractDoor').value.trim() : '',
    ownerName,
    ownerPhone:   document.getElementById('f_ownerPhone').value.trim(),
    ownerTC:      document.getElementById('f_ownerTC').value.trim(),
    ownerBday:    document.getElementById('f_ownerBday').value,
    tenantName,
    tenantPhone:  document.getElementById('f_tenantPhone').value.trim(),
    tenantTC:     document.getElementById('f_tenantTC').value.trim(),
    tenantBday:   document.getElementById('f_tenantBday').value,
    startDate,
    endDate,
    rentAmount:   getMoneyRawById('f_rentAmount'),
    rentPeriod:   document.getElementById('f_rentPeriod').value,
    deposit:      getMoneyRawById('f_deposit'),
    contractNo:   document.getElementById('f_contractNo').value.trim(),
    notes:        document.getElementById('f_notes').value.trim(),
    files: _contractFiles.map(f=>({...f})),
    createdAt: existingId ? (contracts.find(x=>x.id===existingId)?.createdAt||Date.now()) : Date.now(),
  };

  if (!existingId && !rec.ownerId) { var _cu = getCurrentUser(); if (_cu) rec.ownerId = _cu.id; }
  const idx = contracts.findIndex(x => x.id === existingId);
  if (idx > -1) contracts[idx] = rec; else contracts.push(rec);
  DB.setFiltered('contracts', contracts);
  // Verify save succeeded
  const saved = DB.getFiltered('contracts');
  const saveOk = saved.some(x => x.id === rec.id);
  if (!saveOk) {
    toast('Kayıt başarısız! Depolama erişimini kontrol edin.', 'error');
    return;
  }

  updateAlertsBadge();
  closeModal();
  // Force contracts page visible — bypass navigate() to avoid any JS error
  contractSearchFilter = '';
  contractStatusFilter = '';
  document.querySelectorAll('.page').forEach(p => p.classList.remove('active'));
  document.querySelectorAll('.nav-item').forEach(el => el.classList.toggle('active', el.dataset.page === 'contracts'));
  const pgEl = document.getElementById('page-contracts');
  if (pgEl) pgEl.classList.add('active');
  currentPage = 'contracts';
  document.getElementById('pageTitle').textContent = 'Kira Kontratları';
  document.getElementById('addBtn').textContent = '+ Kontrat Ekle';
  document.getElementById('addBtn').style.display = 'flex';
  const cFilterSel = document.querySelector('#page-contracts .filter-select');
  if (cFilterSel) cFilterSel.value = '';
  renderContracts();
  toast(existingId ? 'Kontrat güncellendi! ✓' : 'Kontrat kaydedildi! ✓');
}



// ============ MÜLKSAHİPLERİ ============
let ownerSearchFilter = '';
let _ownerModalFiles  = [];
let _ownerModalPhones = [];

// ── IMPORT fields & aliases for owners ───────────────────
const OWNER_FIELDS = [
  { key: 'name',     label: 'Ad Soyad',          required: true  },
  { key: 'phone',    label: 'Telefon 1',          required: false },
  { key: 'phone2',   label: 'Telefon 2',          required: false },
  { key: 'block',    label: 'Blok / Daire Tipi',  required: false },
  { key: 'doorNo',   label: 'Kapı No',            required: false },
  { key: 'address',  label: 'Adres',              required: false },
  { key: 'birthday', label: 'Doğum Tarihi',       required: false },
  { key: 'notes',    label: 'Notlar',             required: false },
];
const OWNER_ALIASES = {
  name:     ['ad soyad','ad','isim','name','full name','sahip adı','mal sahibi'],
  phone:    ['telefon','tel','cep','gsm','phone','mobile','telefon 1','cep 1'],
  phone2:   ['telefon 2','ikinci telefon','2. telefon','phone 2','alt telefon'],
  block:    ['blok','daire tipi','block','blok no','tip'],
  doorNo:   ['kapı no','daire no','kapı','no','door','unit'],
  address:  ['adres','konum','address','sokak','mahalle'],
  birthday: ['doğum','doğum tarihi','birthday','d.tarihi'],
  notes:    ['not','notlar','açıklama','notes','yorum'],
};

function downloadOwnerTemplate() {
  const headers = ['Ad Soyad','Telefon 1','Telefon 2','Blok / Daire Tipi','Kapı No','Adres','Doğum Tarihi','Notlar'];
  const rows = [
    ['Hasan Koçak','0532 111 2233','0212 444 5566','A1','12','Atatürk Mah. 3. Sok. No:5','1965-04-10','Kadıköy mülk sahibi'],
    ['Zeynep Yılmaz','0545 333 4455','','B2','7','Cumhuriyet Cad. No:22','1972-07-22',''],
  ];
  const ws = XLSX.utils.aoa_to_sheet([headers, ...rows]);
  ws['!cols'] = [{wch:20},{wch:16},{wch:16},{wch:10},{wch:8},{wch:30},{wch:14},{wch:30}];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Mülk Sahipleri');
  const hints = [
    ['ALAN','ZORUNLU','AÇIKLAMA'],
    ['Ad Soyad','EVET','Herhangi metin'],
    ['Telefon 1','hayır','Ana telefon numarası'],
    ['Telefon 2','hayır','İkinci telefon numarası'],
    ['Doğum Tarihi','hayır','YYYY-AA-GG formatı'],
    ['Notlar','hayır','Herhangi metin'],
  ];
  const ws2 = XLSX.utils.aoa_to_sheet(hints);
  ws2['!cols'] = [{wch:16},{wch:10},{wch:40}];
  XLSX.utils.book_append_sheet(wb, ws2, 'Alan Açıklamaları');
  XLSX.writeFile(wb, 'estateflow_mulksahipleri_sablonu.xlsx');
  toast('Mülk Sahibi şablonu indirildi!', 'info');
}

function filterOwners(val) {
  ownerSearchFilter = val.toLowerCase();
  renderOwners();
}

function renderOwners() {
  let owners = DB.getFiltered('owners');
  if (ownerSearchFilter) {
    owners = owners.filter(o => {
      const phones = (o.ownerPhones||[]).map(p=>p.number).join(' ');
      const s = [o.name, phones, o.notes].join(' ').toLowerCase();
      return s.includes(ownerSearchFilter);
    });
  }

  // Stats bar
  const statsEl = document.getElementById('ownersStatsBar');
  if (statsEl) {
    const allOwners = DB.getFiltered('owners');
    statsEl.innerHTML = `
      <div style="display:flex;gap:24px;flex-wrap:wrap;align-items:center">
        <div style="font-size:13px;color:var(--text2)">
          <span style="font-family:var(--font-serif);font-size:22px;font-weight:700;color:var(--gold)">${allOwners.length}</span>
          <span style="margin-left:6px">Toplam Mülk Sahibi</span>
        </div>
        <div style="font-size:13px;color:var(--text2)">
          <span style="font-family:var(--font-serif);font-size:22px;font-weight:700;color:var(--green)">${(() => {
            const props = DB.getFiltered('properties');
            return allOwners.filter(o => props.some(p => p.ownerName && o.name && p.ownerName.toLowerCase().trim() === o.name.toLowerCase().trim())).length;
          })()}</span>
          <span style="margin-left:6px">İlan Bağlı</span>
        </div>
        <div style="font-size:13px;color:var(--text2)">
          <span style="font-family:var(--font-serif);font-size:22px;font-weight:700;color:var(--blue)">${allOwners.filter(o=>o.files&&o.files.length).length}</span>
          <span style="margin-left:6px">Dosya Yüklenmiş</span>
        </div>
        <div style="font-size:13px;color:var(--text2)">
          <span style="font-family:var(--font-serif);font-size:22px;font-weight:700;color:var(--purple)">${allOwners.filter(o=>o.birthday).length}</span>
          <span style="margin-left:6px">Doğum Günü Kayıtlı</span>
        </div>
      </div>`;
  }

  const _selOwners = getSelected('owners');
  const grid = document.getElementById('ownersGrid');
  if (!grid) return;

  if (!owners.length) {
    grid.innerHTML = `<div class="empty-state" style="grid-column:1/-1">
      <div class="empty-icon">👤</div>
      <div class="empty-text">Henüz mülk sahibi eklenmedi.</div><div style="font-size:12px;color:var(--text3);margin-top:8px">+ Mülk Sahibi Ekle butonuyla başlayın.</div>
    </div>`;
    setOwnersView(_ownersView);
    return;
  }

  owners = sortOwners(owners);

  grid.innerHTML = owners.map(o => {
    const phones = (o.ownerPhones||[]).filter(p=>p.number);
    if (!phones.length && o.phone) phones.push({ label: '', number: o.phone });
    const phonesHTML = phones.length
      ? `<div class="owner-phones">${phones.map(p =>
          `<div class="owner-phone-row">
            ${p.label ? `<span class="owner-phone-label">${p.label}</span>` : ''}
            <span class="owner-phone-num">${p.number}${waBtn(p.number)}</span>
          </div>`).join('')}</div>`
      : '<span style="color:var(--text3);font-size:12px">—</span>';

    // Birthday countdown
    let bdayHTML = '—';
    if (o.birthday) {
      const d = getDaysUntilNextBirthday(o.birthday);
      if (d !== null) {
        bdayHTML = o.birthday + (d === 0
          ? ' <span style="color:var(--green);font-weight:700">🎂 Bugün!</span>'
          : d <= 14
          ? ` <span style="color:var(--gold)">(${d} gün)</span>`
          : d <= 30
          ? ` <span style="color:var(--blue)">(${d} gün)</span>`
          : '');
      }
    }

    // Linked properties
    const linkedProps = DB.getFiltered('properties').filter(p =>
      p.ownerName && o.name && p.ownerName.toLowerCase().trim() === o.name.toLowerCase().trim()
    );

    // Files strip
    const filesHTML = (o.files||[]).length
      ? `<div class="owner-files-strip">${(o.files).map((f,i) => {
          const isImg = isImageFile(f);
          const isPdf = isPdfFile(f);
          if (isImg) return `<img class="contract-file-thumb" src="${f.data}" alt="${f.name}" onclick="openOwnerFileLightbox('${o.id}',${i})" title="${f.name}">`;
          if (isPdf) return `<div class="contract-file-doc" onclick="openOwnerFileLightbox('${o.id}',${i})" title="${f.name}">📋<small>${f.name.split('.').pop().toUpperCase()}</small></div>`;
          return `<div class="contract-file-doc" onclick="downloadOwnerFile('${o.id}',${i})" title="${f.name}">${fileIcon(f.type)}<small>${f.name.split('.').pop().toUpperCase()}</small></div>`;
        }).join('')}</div>` : '';

    return `
    <div class="owner-card">
      <label class="card-check-wrap"><input type="checkbox" class="card-check" data-id="${o.id}" ${_selOwners.has(o.id)?'checked':''} onchange="toggleSelect('owners','${o.id}')"></label>
      <div class="owner-card-header">
        <div class="owner-avatar">👤</div>
        <div style="flex:1;min-width:0">
          <div class="owner-card-name">${o.name||'—'}</div>
          <div class="owner-card-sub" style="display:flex;align-items:center;gap:6px;flex-wrap:wrap">
            ${(o.block?(o.block+(o.doorNo?' No:'+o.doorNo:'')):'') ? `<span>${o.block+(o.doorNo?' No:'+o.doorNo:'')}</span><span style="opacity:.4">·</span>` : ''}
            ${linkedProps.length
              ? `<span style="color:var(--gold);font-weight:600">${linkedProps.length} ilan bağlı</span>
                 ${linkedProps.filter(p=>p.status==='active').length ? `<span style="color:var(--green);font-size:10px">(${linkedProps.filter(p=>p.status==='active').length} aktif)</span>` : ''}`
              : `<span style="color:var(--text3)">İlan bağlanmamış</span>`}
          </div>
        </div>
      </div>
      ${filesHTML}
      <div class="owner-card-body">
        ${o.address ? '<div class="owner-info-row"><span class="owner-info-label">📍 Adres</span><span class="owner-info-value" style="color:var(--text2)">'+o.address+'</span></div>' : ''}
        ${(o.block||o.doorNo) ? '<div class="owner-info-row"><span class="owner-info-label">🏢 Blok/No</span><span class="owner-info-value">'+(o.block||'')+(o.doorNo?' · Kapı: '+o.doorNo:'')+'</span></div>' : ''}
        <div class="owner-info-row">
          <span class="owner-info-label">📞 Telefon</span>
          <span class="owner-info-value">${phonesHTML}</span>
        </div>
        <div class="owner-info-row">
          <span class="owner-info-label">🎂 Doğum</span>
          <span class="owner-info-value">${bdayHTML}</span>
        </div>
        ${linkedProps.length ? `
        <div style="margin-top:4px">
          <div style="font-size:11px;font-weight:700;color:var(--text3);text-transform:uppercase;letter-spacing:1px;margin-bottom:8px;display:flex;align-items:center;gap:6px">
            <span style="width:18px;height:18px;background:var(--gold-dim);color:var(--gold);border-radius:4px;display:inline-flex;align-items:center;justify-content:center;font-size:10px">🏠</span>
            Bağlı İlanlar
            <span style="background:var(--surface3);color:var(--text2);font-size:10px;padding:1px 7px;border-radius:10px">${linkedProps.length}</span>
          </div>
          <div style="display:flex;flex-direction:column;gap:6px">
            ${linkedProps.map(p => {
              const statusColors = { active:'var(--green)', sold:'var(--text3)', rented:'var(--blue)' };
              const statusLabels = { active:'Aktif', sold:'Satıldı', rented:'Kiralandı' };
              const sColor = statusColors[p.status] || 'var(--text3)';
              const sLabel = statusLabels[p.status] || p.status;
              const contractDays = p.contractEnd ? Math.round((new Date(p.contractEnd) - new Date()) / 86400000) : null;
              const contractWarn = contractDays !== null && contractDays <= 30;
              return `<div style="
                background:var(--surface2);border:1px solid var(--border);border-radius:8px;
                padding:10px 12px;cursor:pointer;transition:border-color .15s;
              " onclick="openDetailDrawer('${p.id}')" onmouseover="this.style.borderColor='var(--gold)'" onmouseout="this.style.borderColor='var(--border)'">
                <div style="display:flex;align-items:flex-start;justify-content:space-between;gap:8px;margin-bottom:4px">
                  <div style="font-size:12px;font-weight:700;color:var(--text);line-height:1.3;flex:1">${p.title}</div>
                  <span style="font-size:10px;font-weight:700;color:${sColor};background:${sColor}22;padding:1px 7px;border-radius:10px;white-space:nowrap;flex-shrink:0">${sLabel}</span>
                </div>
                <div style="display:flex;align-items:center;gap:10px;flex-wrap:wrap">
                  ${p.price ? `<span style="font-size:11px;color:var(--gold);font-weight:700">${fmtCurrency(p.price)}</span>` : ''}
                  ${p.listingType ? `<span style="font-size:10px;color:var(--text3)">${p.listingType==='sale'?'Satış':'Kiralık'}</span>` : ''}
                  ${p.location ? `<span style="font-size:10px;color:var(--text3)">📍 ${p.location}</span>` : ''}
                  ${p.rooms ? `<span style="font-size:10px;color:var(--text3)">${p.rooms}</span>` : ''}
                  ${p.sqm ? `<span style="font-size:10px;color:var(--text3)">${p.sqm} m²</span>` : ''}
                </div>
                ${contractWarn ? `<div style="margin-top:5px;font-size:10px;color:${contractDays<0?'var(--red)':'var(--amber)'};font-weight:600">
                  ⚠️ Yetki belgesi: ${contractDays<0?Math.abs(contractDays)+' gün geçti':contractDays+' gün kaldı'}
                </div>` : ''}
              </div>`;
            }).join('')}
          </div>
        </div>` : `
        <div style="text-align:center;padding:12px 0 4px;font-size:12px;color:var(--text3)">
          <span style="display:block;font-size:22px;margin-bottom:4px;opacity:.4">🏠</span>
          Bağlı ilan yok
        </div>`}
        ${o.notes ? `<div class="owner-info-row" style="margin-top:8px">
          <span class="owner-info-label">📝 Not</span>
          <span class="owner-info-value" style="color:var(--text2)">${o.notes}</span>
        </div>` : ''}
      </div>
      <div class="owner-card-footer">
        <button class="btn-sm btn-sm-gold" onclick="showOwnerModal('${o.id}')" style="flex:1">✏️ Düzenle</button>
        <button class="btn-danger" onclick="deleteRecord('owners','${o.id}')">✕ Sil</button>
      </div>
    </div>`;
  }).join('');
  setOwnersView(_ownersView);
}

// ── Owner file helpers ────────────────────────────────────
function openOwnerFileLightbox(ownerId, fileIdx) {
  const o = DB.getFiltered('owners').find(x => x.id === ownerId);
  if (!o||!o.files||!o.files[fileIdx]) return;
  const f = o.files[fileIdx];
  openFilePreview(f.data, f.name, f.type);
}
function downloadOwnerFile(ownerId, fileIdx) {
  const o = DB.getFiltered('owners').find(x => x.id === ownerId);
  if (!o||!o.files||!o.files[fileIdx]) return;
  const f = o.files[fileIdx];
  _downloadBlob(f.data, f.name, f.type);
}

// ── Owner modal ───────────────────────────────────────────
function showOwnerModal(existingId) {
  const existing = existingId ? DB.getFiltered('owners').find(x => x.id === existingId) : null;
  const v = existing || {};

  // Init phone & file state
  const existingPhones = v.ownerPhones && v.ownerPhones.length
    ? v.ownerPhones.map(p=>({...p}))
    : (v.phone ? [{ label: 'Cep', number: v.phone }] : []);
  _ownerModalPhones = existingPhones;
  _ownerModalFiles  = (v.files||[]).map(f=>({...f}));

  document.querySelector('.modal')?.classList.add('modal-wide');

  openModal(existing ? 'Mülk Sahibini Düzenle' : 'Yeni Mülk Sahibi', `
    <div class="form-grid">
      <div class="form-group full"><label>Ad Soyad *</label>
        <input id="ow_name" value="${v.name||''}" placeholder="Ad Soyad"></div>
      <div class="form-group"><label>Blok / Daire Tipi</label>
        <select id="ow_block">${[['','— Seçiniz —'],['A1','A1'],['A2','A2'],['A3','A3'],['A4','A4'],['B1','B1'],['B2','B2'],['B3','B3'],['B4','B4'],['G1','G1'],['G2','G2'],['ara-blok','Ara Blok'],['GD1','GD1'],['GD2','GD2'],['GD3','GD3'],['is-hani','İş Hanı Bloğu'],['carsi','Çarşı Bloğu'],['other','Diğer']].map(([val,lbl])=>'<option value="'+val+'"'+(v.block===val?' selected':'')+'>'+lbl+'</option>').join('')}</select></div>
      <div class="form-group"><label>Kapı No</label>
        <input id="ow_doorNo" value="${v.doorNo||''}" placeholder="örn. 12" list="ow_doorList">
        <datalist id="ow_doorList">${Array.from({length:100},(_,i)=>'<option value="'+(i+1)+'">').join('')}</datalist></div>
      <div class="form-group full"><label>Adres</label>
        <input id="ow_address" value="${v.address||''}" placeholder="Mahalle, Cadde, No…"></div>
      <div class="form-group"><label>Doğum Tarihi</label>
        <input id="ow_birthday" type="date" value="${v.birthday||''}"></div>
      <div class="form-group"></div>
    </div>

    <div class="section-divider">📞 Telefon Numaraları</div>
    <div id="ownerPhoneModalContainer"></div>
    <button type="button" class="btn-add-phone" onclick="addOwnerModalPhone()">+ Numara Ekle</button>

    <div class="section-divider">📝 Notlar</div>
    <textarea id="ow_notes" placeholder="Mülk sahibi hakkında notlar…" style="width:100%;min-height:70px">${v.notes||''}</textarea>

    <div class="section-divider">📎 Dosyalar (Kimlik, Tapu, Vekaletname vb.)</div>
    <div class="file-drop-zone" id="ownerFileDropZone">
      <input type="file" id="ownerFileInput" accept="image/*,.pdf,.doc,.docx" multiple onchange="handleOwnerModalFiles(this.files)">
      <div class="file-drop-zone-text">📎 Fotoğraf veya belge yükleyin (sürükle-bırak veya tıkla) · maks 4MB/dosya</div>
    </div>
    <div class="file-chips" id="ownerFilesContainer"></div>

    <div class="form-actions">
      <button type="button" class="btn-secondary" onclick="closeModal()">İptal</button>
      <button type="button" class="btn-primary" onclick="saveOwner('${existingId||''}')">${existing ? 'Güncelle' : 'Kaydet'}</button>
    </div>`);

  setTimeout(() => {
    renderOwnerModalPhones();
    renderOwnerModalFiles();
    const dz = document.getElementById('ownerFileDropZone');
    if (dz) {
      dz.addEventListener('dragover', e=>{e.preventDefault();dz.classList.add('drag-over');});
      dz.addEventListener('dragleave', ()=>dz.classList.remove('drag-over'));
      dz.addEventListener('drop', e=>{e.preventDefault();dz.classList.remove('drag-over');handleOwnerModalFiles(e.dataTransfer.files);});
    }
  }, 40);
}

function renderOwnerModalPhones() {
  const c = document.getElementById('ownerPhoneModalContainer');
  if (!c) return;
  if (!_ownerModalPhones.length) {
    c.innerHTML = '<div style="font-size:12px;color:var(--text3);padding:4px 0 6px">Henüz numara eklenmedi.</div>';
    return;
  }
  c.innerHTML = _ownerModalPhones.map((p,i) => `
    <div class="phone-row">
      <input placeholder="Etiket (Cep, İş, Ev…)" value="${p.label||''}"
        oninput="_ownerModalPhones[${i}].label=this.value" style="flex:0.35;min-width:80px">
      <input placeholder="+90 555 123 4567" value="${p.number||''}" type="tel"
        oninput="_ownerModalPhones[${i}].number=this.value" style="flex:0.65">
      <button class="btn-rm" onclick="removeOwnerModalPhone(${i})">✕</button>
    </div>`).join('');
}

function addOwnerModalPhone() {
  _ownerModalPhones.push({ label: '', number: '' });
  renderOwnerModalPhones();
  setTimeout(() => {
    const rows = document.querySelectorAll('#ownerPhoneModalContainer .phone-row input[type="tel"]');
    if (rows.length) rows[rows.length-1].focus();
  }, 30);
}

function removeOwnerModalPhone(i) {
  _ownerModalPhones.splice(i, 1);
  renderOwnerModalPhones();
}

function handleOwnerModalFiles(fileList) {
  if (!fileList||!fileList.length) return;
  const MAX = 4*1024*1024;
  Array.from(fileList).forEach(file => {
    if (file.size > MAX) { toast(file.name+' çok büyük (maks 4MB)', 'error'); return; }
    const reader = new FileReader();
    reader.onload = e => {
      var alreadyExists = _ownerModalFiles.some(function(x){ return x.name === file.name && x.size === file.size && x.data === e.target.result; });
      if (alreadyExists) return;
      _ownerModalFiles.push({ id: DB.genId(), name: file.name, type: file.type, size: file.size, data: e.target.result });
      renderOwnerModalFiles();
    };
    reader.readAsDataURL(file);
  });
}

function renderOwnerModalFiles() {
  const cont = document.getElementById('ownerFilesContainer');
  if (!cont) return;
  if (!_ownerModalFiles.length) { cont.innerHTML = ''; return; }
  cont.innerHTML = _ownerModalFiles.map((f,i) => {
    const isImg = isImageFile(f);
    const thumb = isImg
      ? `<img class="file-chip-thumb" src="${f.data}" alt="${f.name}">`
      : `<div class="file-chip-doc">${fileIcon(f.type)}</div>`;
    return `<div class="file-chip">${thumb}
      <div class="file-chip-info">
        <div class="file-chip-name" title="${f.name}">${f.name}</div>
        <div class="file-chip-size">${(f.size/1024).toFixed(0)} KB</div>
      </div>
      <button class="file-chip-rm" onclick="removeOwnerModalFile(${i})">✕</button>
    </div>`;
  }).join('');
}

function removeOwnerModalFile(i) {
  _ownerModalFiles.splice(i, 1);
  renderOwnerModalFiles();
}

function saveOwner(existingId) {
  const name = document.getElementById('ow_name').value.trim();
  if (!name) { toast('Ad Soyad zorunludur', 'error'); return; }
  const owners = DB.getFiltered('owners');
  const phones = _ownerModalPhones.filter(p => p.number.trim());
  const rec = {
    id: existingId || DB.genId(),
    name,
    block:   (document.getElementById('ow_block')   ? document.getElementById('ow_block').value   : '') || '',
    doorNo:  (document.getElementById('ow_doorNo')  ? document.getElementById('ow_doorNo').value  : '') || '',
    address: (document.getElementById('ow_address') ? document.getElementById('ow_address').value.trim() : '') || '',
    birthday: document.getElementById('ow_birthday').value,
    notes: document.getElementById('ow_notes').value.trim(),
    ownerPhones: phones,
    phone: (phones[0]||{}).number || '',  // legacy compat
    files: _ownerModalFiles.map(f=>({...f})),
    createdAt: existingId ? (owners.find(x=>x.id===existingId)?.createdAt||Date.now()) : Date.now(),
  };
  if (!existingId && !rec.ownerId) { var _cu=getCurrentUser(); if(_cu) rec.ownerId=_cu.id; }
  const idx = owners.findIndex(x => x.id === existingId);
  if (idx > -1) owners[idx] = rec; else owners.push(rec);
  DB.setFiltered('owners', owners);
  updateAlertsBadge();
  closeModal();
  if (currentPage === 'owners') {
    renderOwners();
    renderTapular();
  } else {
    renderPage(currentPage);
  }
  toast(existingId ? 'Mülk sahibi güncellendi!' : 'Mülk sahibi eklendi!');
}



// ============ TAPULAR SEKMESİ ============
let _ownersTab = 'owners'; // 'owners' | 'tapular'
let _tapuSearchFilter = '';
let _tapuBlockFilter = '';

function switchOwnersTab(tab) {
  _ownersTab = tab;
  document.getElementById('ownersTabBtn').classList.toggle('active', tab === 'owners');
  document.getElementById('tapularTabBtn').classList.toggle('active', tab === 'tapular');
  document.getElementById('ownersTabContent').style.display = tab === 'owners' ? 'block' : 'none';
  document.getElementById('tapularTabContent').style.display = tab === 'tapular' ? 'block' : 'none';
  if (tab === 'tapular') {
    renderTapular();
  }
}

function filterTapular(val) {
  _tapuSearchFilter = val.toLowerCase();
  renderTapular();
}

function filterTapularByBlock(block) {
  _tapuBlockFilter = block;
  renderTapular();
}

function renderTapular() {
  const owners = DB.getFiltered('owners');
  let tapuOwners = owners.filter(o => o.files && o.files.length > 0);

  // Apply search filter
  if (_tapuSearchFilter) {
    tapuOwners = tapuOwners.filter(o => {
      const s = [o.name, o.block, o.doorNo, o.address].join(' ').toLowerCase();
      return s.includes(_tapuSearchFilter);
    });
  }

  // Apply block filter
  if (_tapuBlockFilter) {
    tapuOwners = tapuOwners.filter(o => o.block === _tapuBlockFilter);
  }

  // Stats bar
  const statsEl = document.getElementById('tapularStatsBar');
  if (statsEl) {
    const allOwners = DB.getFiltered('owners');
    const totalTapuFiles = allOwners.reduce((sum, o) => sum + (o.files ? o.files.length : 0), 0);
    const ownersWithTapu = allOwners.filter(o => o.files && o.files.length > 0).length;
    statsEl.innerHTML = `
      <div style="display:flex;gap:24px;flex-wrap:wrap;align-items:center">
        <div style="font-size:13px;color:var(--text2)">
          <span style="font-family:var(--font-serif);font-size:22px;font-weight:700;color:var(--gold)">${ownersWithTapu}</span>
          <span style="margin-left:6px">Tapu Kayıtlı Mülk Sahibi</span>
        </div>
        <div style="font-size:13px;color:var(--text2)">
          <span style="font-family:var(--font-serif);font-size:22px;font-weight:700;color:var(--blue)">${totalTapuFiles}</span>
          <span style="margin-left:6px">Toplam Tapu Dosyası</span>
        </div>
      </div>`;
  }

  const grid = document.getElementById('tapularGrid');
  const emptyEl = document.getElementById('tapularEmpty');
  if (!grid) return;

  if (!tapuOwners.length) {
    grid.innerHTML = '';
    emptyEl.style.display = 'block';
    return;
  }
  emptyEl.style.display = 'none';

  tapuOwners = sortOwners(tapuOwners);

  grid.innerHTML = tapuOwners.map(o => {
    const tapuImages = (o.files || []).filter(f => f.type && f.type.startsWith('image/'));
    const tapuDocs = (o.files || []).filter(f => !f.type || !f.type.startsWith('image/'));

    return `
    <div class="owner-card">
      <div class="owner-card-header">
        <div class="owner-avatar">📜</div>
        <div style="flex:1;min-width:0">
          <div class="owner-card-name">${o.name || '—'}</div>
          <div class="owner-card-sub" style="display:flex;align-items:center;gap:6px;flex-wrap:wrap">
            ${o.block ? `<span>${o.block}${o.doorNo ? ' No:' + o.doorNo : ''}</span>` : ''}
            <span style="color:var(--gold);font-weight:600">${o.files.length} dosya</span>
          </div>
        </div>
      </div>
      <div class="owner-card-body">
        ${o.address ? `<div class="owner-info-row"><span class="owner-info-label">📍 Adres</span><span class="owner-info-value" style="color:var(--text2)">${o.address}</span></div>` : ''}
        ${tapuImages.length > 0 ? `
          <div style="margin-top:12px">
            <div style="font-size:11px;font-weight:700;color:var(--text3);text-transform:uppercase;letter-spacing:1px;margin-bottom:8px">📷 Tapu Fotoğrafları</div>
            <div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(80px,1fr));gap:8px">
              ${tapuImages.map((f, i) => `
                <div style="position:relative;aspect-ratio:1;border-radius:8px;overflow:hidden;border:1px solid var(--border);cursor:pointer" onclick="openOwnerFileLightbox('${o.id}', ${o.files.indexOf(f)})" title="${f.name}">
                  <img src="${f.data}" style="width:100%;height:100%;object-fit:cover" alt="${f.name}">
                </div>
              `).join('')}
            </div>
          </div>
        ` : ''}
        ${tapuDocs.length > 0 ? `
          <div style="margin-top:12px">
            <div style="font-size:11px;font-weight:700;color:var(--text3);text-transform:uppercase;letter-spacing:1px;margin-bottom:8px">📄 Belgeler</div>
            <div style="display:flex;flex-direction:column;gap:6px">
              ${tapuDocs.map((f, i) => `
                <div style="display:flex;align-items:center;gap:8px;padding:8px 12px;background:var(--surface2);border-radius:8px;border:1px solid var(--border);cursor:pointer" onclick="downloadOwnerFile('${o.id}', ${o.files.indexOf(f)})" title="${f.name}">
                  <span style="font-size:18px">${fileIcon(f.type)}</span>
                  <span style="font-size:12px;color:var(--text);flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">${f.name}</span>
                  <span style="font-size:10px;color:var(--text3)">${(f.size / 1024).toFixed(0)} KB</span>
                </div>
              `).join('')}
            </div>
          </div>
        ` : ''}
      </div>
      <div class="owner-card-footer">
        <button class="btn-sm btn-sm-gold" onclick="showOwnerModal('${o.id}')" style="flex:1">✏️ Düzenle</button>
        <button class="btn-sm" onclick="navigate('properties');setTimeout(()=>filterPropertiesByOwner('${o.name}'),300)" style="flex:1">🏠 İlanları Gör</button>
      </div>
    </div>`;
  }).join('');
}

function filterPropertiesByOwner(ownerName) {
  if (!ownerName) return;
  const searchInput = document.querySelector('#page-properties .search-input');
  if (searchInput) {
    searchInput.value = ownerName;
    filterProperties(ownerName);
  }
}



// ============ TEMA AYARLARI ============
const DEFAULT_VARS = {
  '--bg':          '#0f0f0f',
  '--surface':     '#161616',
  '--surface2':    '#1e1e1e',
  '--surface3':    '#252525',
  '--border':      '#2a2a2a',
  '--border2':     '#333333',
  '--gold':        '#c9a84c',
  '--text':        '#f0ece4',
  '--text2':       '#a09a90',
  '--text3':       '#666666',
  '--green':       '#4caf82',
  '--red':         '#e05c5c',
  '--blue':        '#5b8dee',
  '--amber':       '#e0a84a',
  '--purple':      '#9b6fd4',
  '--radius':      '12px',
  '--radius-sm':   '8px',
};

const PRESETS = {
  'Gece':  { '--bg':'#0f0f0f','--surface':'#161616','--surface2':'#1e1e1e','--surface3':'#252525','--border':'#2a2a2a','--border2':'#333','--gold':'#c9a84c','--text':'#f0ece4','--text2':'#a09a90','--text3':'#666','--green':'#4caf82','--red':'#e05c5c','--blue':'#5b8dee','--amber':'#e0a84a','--purple':'#9b6fd4','--radius':'12px','--radius-sm':'8px' },
  'Gün':   { '--bg':'#f4f1eb','--surface':'#ffffff','--surface2':'#f0ede6','--surface3':'#e8e4dc','--border':'#ddd8ce','--border2':'#ccc7bc','--gold':'#b8860b','--text':'#1a1610','--text2':'#5a5248','--text3':'#9a9088','--green':'#2d8a5e','--red':'#c0392b','--blue':'#2563eb','--amber':'#b45309','--purple':'#7c3aed','--radius':'12px','--radius-sm':'8px' },
  'Lacivert': { '--bg':'#060d1a','--surface':'#0d1a2e','--surface2':'#122038','--surface3':'#172640','--border':'#1e3050','--border2':'#254060','--gold':'#f0c040','--text':'#e8f0ff','--text2':'#8090b0','--text3':'#405070','--green':'#34d399','--red':'#f87171','--blue':'#60a5fa','--amber':'#fbbf24','--purple':'#a78bfa','--radius':'12px','--radius-sm':'8px' },
  'Vizon':  { '--bg':'#1a1410','--surface':'#221c16','--surface2':'#2a231c','--surface3':'#322920','--border':'#3a2f24','--border2':'#46382a','--gold':'#d4a855','--text':'#f5ede0','--text2':'#a08060','--text3':'#705040','--green':'#5cb87a','--red':'#e06050','--blue':'#7aace0','--amber':'#e0a83a','--purple':'#b07ad0','--radius':'16px','--radius-sm':'10px' },
};

const VAR_LABELS = {
  '--bg':        { label: '🌑 Arka Plan',    type: 'color' },
  '--surface':   { label: '🟫 Yüzey',        type: 'color' },
  '--surface2':  { label: '🟦 Yüzey 2',      type: 'color' },
  '--surface3':  { label: '🟪 Yüzey 3',      type: 'color' },
  '--border':    { label: '⬜ Kenarlık',      type: 'color' },
  '--border2':   { label: '⬜ Kenarlık 2',    type: 'color' },
  '--gold':      { label: '⭐ Altın (Ana)',   type: 'color' },
  '--text':      { label: '📝 Metin',         type: 'color' },
  '--text2':     { label: '📝 Metin 2',       type: 'color' },
  '--text3':     { label: '📝 Metin 3',       type: 'color' },
  '--green':     { label: '🟢 Yeşil',         type: 'color' },
  '--red':       { label: '🔴 Kırmızı',       type: 'color' },
  '--blue':      { label: '🔵 Mavi',          type: 'color' },
  '--amber':     { label: '🟡 Amber',         type: 'color' },
  '--purple':    { label: '🟣 Mor',           type: 'color' },
  '--radius':    { label: '⬛ Köşe Yarıçapı', type: 'range', min: 0, max: 24, unit: 'px' },
  '--radius-sm': { label: '⬛ Köşe (Küçük)',  type: 'range', min: 0, max: 16, unit: 'px' },
};

let _liveVars = {};

function loadSavedVars() {
  try {
    const saved = JSON.parse(localStorage.getItem('ef_theme') || '{}');
    return {...DEFAULT_VARS, ...saved};
  } catch { return {...DEFAULT_VARS}; }
}

function applyVars(vars) {
  const root = document.documentElement;
  Object.entries(vars).forEach(([k, v]) => root.style.setProperty(k, v));
  // Update derived dim vars
  const hexToRgb = hex => {
    const r = parseInt(hex.slice(1,3),16), g = parseInt(hex.slice(3,5),16), b = parseInt(hex.slice(5,7),16);
    return isNaN(r) ? null : {r,g,b};
  };
  ['gold','green','red','blue','amber','purple'].forEach(name => {
    const hex = vars['--'+name];
    if (!hex) return;
    const rgb = hexToRgb(hex);
    if (!rgb) return;
    root.style.setProperty('--'+name+'-dim',   `rgba(${rgb.r},${rgb.g},${rgb.b},0.15)`);
    root.style.setProperty('--'+name+'-light', hex);
    root.style.setProperty('--'+name+'-glow',  `rgba(${rgb.r},${rgb.g},${rgb.b},0.08)`);
  });
}

let _settingsTab = 'theme'; // 'theme' | 'sidebar'

function renderSettingsBody() {
  const body = document.getElementById('settingsBody');
  if (!body) return;

  // Tab bar
  const tabBar = `<div class="settings-tabs">
    <button type="button" class="settings-tab ${_settingsTab==='theme'?'active':''}" onclick="_settingsTab='theme';renderSettingsBody()">🎨 Tema</button>
    <button type="button" class="settings-tab ${_settingsTab==='bg'?'active':''}" onclick="_settingsTab='bg';renderSettingsBody()">🖼 Fotoğraf</button>
    <button type="button" class="settings-tab ${_settingsTab==='sidebar'?'active':''}" onclick="_settingsTab='sidebar';renderSettingsBody()">📋 Menü</button>
    <button type="button" class="settings-tab ${_settingsTab==='texts'?'active':''}" onclick="_settingsTab='texts';renderSettingsBody()">✏️ Metinler</button>
  </div>`;

  if (_settingsTab === 'sidebar') {
    body.innerHTML = tabBar + renderSidebarEditor();
    initSidebarDrag();
    return;
  }
  if (_settingsTab === 'texts') {
    body.innerHTML = tabBar + renderTextEditor();
    return;
  }
  if (_settingsTab === 'bg') {
    body.innerHTML = tabBar +
      '<div class="settings-section-title">🖼 Arka Plan Fotoğrafı</div>' +
      '<div id="bgSectionContent"></div>';
    renderBgSection();
    return;
  }

  const vars = _liveVars;

  // Preset row
  let html = tabBar + '<div class="settings-section-title">🎨 Hazır Temalar</div>';
  html += '<div class="settings-preset-row">';
  Object.keys(PRESETS).forEach(name => {
    const pre = PRESETS[name];
    html += `<button type="button" class="settings-preset" onclick="applyPreset('${name}')"
      style="background:${pre['--surface']};border-color:${pre['--border2']};color:${pre['--text']}">${name}</button>`;
  });
  html += '</div>';

  // Color vars
  html += '<div class="settings-section"><div class="settings-section-title">🎨 Renkler</div>';
  const colorVars = Object.keys(VAR_LABELS).filter(k => VAR_LABELS[k].type === 'color');
  colorVars.forEach(varKey => {
    const info = VAR_LABELS[varKey];
    const val = vars[varKey] || DEFAULT_VARS[varKey] || '#000000';
    const hexVal = val.startsWith('#') ? val : DEFAULT_VARS[varKey];
    const safeId = varKey.replace(/--/g,'').replace(/-/g,'_');
    html += `<div class="setting-row">
      <div class="setting-label">${info.label}</div>
      <div class="setting-control">
        <label class="setting-color">
          <input type="color" id="sv_${safeId}" value="${hexVal}"
            oninput="onSettingColorChange('${varKey}', this.value)">
        </label>
        <input class="setting-hex" id="sh_${safeId}" value="${hexVal.toUpperCase()}" maxlength="7"
          oninput="onSettingHexChange('${varKey}', this.value)">
      </div>
    </div>`;
  });
  html += '</div>';

  // Range vars
  html += '<div class="settings-section"><div class="settings-section-title">📐 Şekil</div>';
  const rangeVars = Object.keys(VAR_LABELS).filter(k => VAR_LABELS[k].type === 'range');
  rangeVars.forEach(varKey => {
    const info = VAR_LABELS[varKey];
    const raw = (vars[varKey] || DEFAULT_VARS[varKey] || '8px').replace('px','');
    const safeId = varKey.replace(/--/g,'').replace(/-/g,'_');
    html += `<div class="setting-row">
      <div class="setting-label">${info.label}</div>
      <div class="setting-control">
        <input type="range" class="setting-range" id="sr_${safeId}"
          min="${info.min}" max="${info.max}" value="${raw}"
          oninput="onSettingRangeChange('${varKey}', this.value)">
        <span class="setting-range-val" id="sv2_${safeId}">${raw}px</span>
      </div>
    </div>`;
  });
  html += '</div>';

  body.innerHTML = html;
}

function onSettingColorChange(varKey, val) {
  _liveVars[varKey] = val;
  applyVars(_liveVars);
  const safeId = varKey.replace(/--/g,'').replace(/-/g,'_');
  const hexEl = document.getElementById('sh_' + safeId);
  if (hexEl) hexEl.value = val.toUpperCase();
}

function onSettingHexChange(varKey, val) {
  if (!/^#[0-9a-fA-F]{6}$/.test(val)) return;
  _liveVars[varKey] = val;
  applyVars(_liveVars);
  const safeId = varKey.replace(/--/g,'').replace(/-/g,'_');
  const colorEl = document.getElementById('sv_' + safeId);
  if (colorEl) colorEl.value = val;
}

function onSettingRangeChange(varKey, val) {
  const unit = VAR_LABELS[varKey]?.unit || 'px';
  _liveVars[varKey] = val + unit;
  applyVars(_liveVars);
  const safeId = varKey.replace(/--/g,'').replace(/-/g,'_');
  const valEl = document.getElementById('sv2_' + safeId);
  if (valEl) valEl.textContent = val + unit;
}

function applyPreset(name) {
  if (!PRESETS[name]) return;
  _liveVars = {...PRESETS[name]};
  applyVars(_liveVars);
  renderSettingsBody();
}

function openSettings() {
  _liveVars = loadSavedVars();
  applyVars(_liveVars);
  renderSettingsBody();
  document.getElementById('settingsPanel').classList.add('open');
  document.getElementById('settingsOverlay').classList.add('open');
}

// Settings overlay: mousedown+mouseup ikisi de overlay üzerindeyse kapat
(function() {
  var _mdown = null;
  var ov = document.getElementById('settingsOverlay');
  ov.addEventListener('mousedown', function(e) { _mdown = e.target; });
  ov.addEventListener('mouseup',   function(e) {
    if (_mdown === ov && e.target === ov) closeSettings();
    _mdown = null;
  });
})();

function closeSettings() {
  document.getElementById('settingsPanel').classList.remove('open');
  document.getElementById('settingsOverlay').classList.remove('open');
}

function saveSettings() {
  localStorage.setItem('ef_theme', JSON.stringify(_liveVars));
  saveBgSettings();
  closeSettings();
  toast('Tema kaydedildi! ✓', 'success');
}

function resetSettings() {
  _liveVars = {...DEFAULT_VARS};
  applyVars(_liveVars);
  renderSettingsBody();
  localStorage.removeItem('ef_theme');
  toast('Tema varsayılana döndürüldü.', 'info');
}

// Apply saved theme and bg on page load
(function() {
  const saved = loadSavedVars();
  applyVars(saved);
  loadBgSettings();
  applyBgImage();
})();


// ============ SIDEBAR DÜZENLEYICI ============
const DEFAULT_SIDEBAR = {
  logo: '🏛 EstateFlow',
  logoSub: 'Gayrimenkul CRM',
  items: [
    { type: 'section', label: 'Genel Bakış' },
    { type: 'page', page: 'dashboard',    icon: '📊', label: 'Gösterge Paneli',   visible: true },
    { type: 'page', page: 'followup',     icon: '🔔', label: 'Takipler',           visible: true },
    { type: 'page', page: 'alerts',       icon: '⚠️',  label: 'Hatırlatıcılar',    visible: true },
    { type: 'section', label: 'Ana Modüller' },
    { type: 'page', page: 'clients',      icon: '👥', label: 'Müşteriler & Adaylar', visible: true },
    { type: 'page', page: 'demands',       icon: '📋', label: 'Talepler',              visible: true },
    { type: 'page', page: 'properties',   icon: '🏠', label: 'Portföy',            visible: true },
    { type: 'page', page: 'owners',       icon: '👤', label: 'Mülk Sahipleri',     visible: true },
    { type: 'page', page: 'tapular',      icon: '📜', label: 'Tapular',            visible: true },
    { type: 'page', page: 'showings',     icon: '🔑', label: 'Gösterimler',        visible: true },
    { type: 'page', page: 'pipeline',     icon: '📈', label: 'Satış Hunisi',       visible: true },
    { type: 'page', page: 'performance',  icon: '📊', label: 'Danışman Performansı', visible: true },
    { type: 'section', label: 'Finans' },
    { type: 'page', page: 'transactions', icon: '💼', label: 'İşlemler',           visible: true },
    { type: 'page', page: 'accounting',   icon: '💰', label: 'Muhasebe',           visible: true },
    { type: 'page', page: 'contracts',    icon: '📄', label: 'Kira Kontratları',   visible: true },
  ]
};

let _sidebarConfig = null;

function loadSidebarConfig() {
  try {
    const saved = JSON.parse(localStorage.getItem('ef_sidebar') || 'null');
    if (saved && saved.items) {
      // Toplu Mail öğesini kaldır (tüm link ve page türlerinde)
      const beforeLen = saved.items.length;
      saved.items = saved.items.filter(function(item) {
        const label = (item.label || '').toLowerCase().replace(/\s/g,'');
        const url   = (item.url   || '').toLowerCase();
        return !(label.includes('toplumail') || label.includes('mailer') ||
                 url.includes('toplumail')   || url.includes('mailer') ||
                 item.page === 'mailer'       || item.page === 'toplumail');
      });
      if (saved.items.length !== beforeLen) {
        localStorage.setItem('ef_sidebar', JSON.stringify(saved));
      }
      // Eksik sayfaları DEFAULT_SIDEBAR'dan ekle
      const savedPages = saved.items.filter(i => i.page).map(i => i.page);
      const defaultPages = DEFAULT_SIDEBAR.items.filter(i => i.page);
      let changed = false;
      defaultPages.forEach(defItem => {
        if (!savedPages.includes(defItem.page)) {
          // Eksik sayfa — DEFAULT'taki konumunu bul ve ekle
          const defIdx = DEFAULT_SIDEBAR.items.findIndex(i => i.page === defItem.page);
          // Bir önceki page/section'dan sonrasına ekle
          const prevDefault = DEFAULT_SIDEBAR.items.slice(0, defIdx).filter(i => i.page).pop();
          if (prevDefault) {
            const insertAfter = saved.items.findLastIndex(i => i.page === prevDefault.page);
            if (insertAfter >= 0) {
              saved.items.splice(insertAfter + 1, 0, {...defItem});
              changed = true;
              return;
            }
          }
          // Bulamazsa sona ekle
          saved.items.push({...defItem});
          changed = true;
        }
      });
      if (changed) saveSidebarConfig(saved);
      return saved;
    }
  } catch {}
  return JSON.parse(JSON.stringify(DEFAULT_SIDEBAR));
}

function saveSidebarConfig(cfg) {
  localStorage.setItem('ef_sidebar', JSON.stringify(cfg));
}

function applySidebarConfig(cfg) {
  // Update logo
  const logoEl = document.querySelector('.logo-mark');
  const logoSubEl = document.querySelector('.logo-sub');
  if (logoEl) logoEl.innerHTML = cfg.logo || DEFAULT_SIDEBAR.logo;
  if (logoSubEl) logoSubEl.textContent = cfg.logoSub || DEFAULT_SIDEBAR.logoSub;

  // Rebuild nav
  const nav = document.querySelector('#sidebar nav');
  if (!nav) return;

  // Preserve badges
  const followupBadge = document.getElementById('followupBadge')?.outerHTML || '<span class="nav-badge" id="followupBadge">0</span>';
  const alertsBadge   = document.getElementById('alertsBadge')?.outerHTML   || '<span class="nav-badge" id="alertsBadge" style="display:none">0</span>';
  const demandsBadge  = document.getElementById('demandsBadge')?.outerHTML  || '<span class="nav-badge" id="demandsBadge" style="display:none">0</span>';

  let navHTML = '';
  cfg.items.forEach(item => {
    // Toplu Mail öğesini sidebar'dan gizle
    const _lbl = (item.label || '').toLowerCase().replace(/\s/g,'');
    const _url = (item.url   || '').toLowerCase();
    if (_lbl.includes('toplumail') || _lbl.includes('mailer') ||
        _url.includes('toplumail') || _url.includes('mailer') ||
        item.page === 'mailer'     || item.page === 'toplumail') return;

    if (item.type === 'section') {
      navHTML += `<div class="nav-section-label">${item.label}</div>`;
    } else if (item.type === 'page' && item.visible !== false) {
      let badge = '';
      if (item.page === 'followup') badge = followupBadge;
      if (item.page === 'alerts')   badge = alertsBadge;
      if (item.page === 'demands')  badge = demandsBadge;
      navHTML += `<div class="nav-item${currentPage===item.page?' active':''}" data-page="${item.page}">
        <span class="nav-icon">${item.icon}</span> ${item.label}${badge}
      </div>`;
    } else if (item.type === 'link') {
      navHTML += `<a class="nav-item" href="${item.url||'#'}" target="_blank" style="text-decoration:none">
        <span class="nav-icon">${item.icon}</span> ${item.label}
      </a>`;
    } else if (item.type === 'divider') {
      navHTML += `<div style="height:1px;background:var(--border);margin:8px 12px"></div>`;
    }
  });
  nav.innerHTML = navHTML;

  // Re-attach click listeners
  document.querySelectorAll('.nav-item[data-page]').forEach(el => {
    el.addEventListener('click', () => navigate(el.dataset.page));
  });

  // Update titles map for navigate()
  cfg.items.filter(i => i.type === 'page').forEach(i => {
    _customPageTitles[i.page] = i.label;
  });
}

let _customPageTitles = {};

// Hook into navigate to use custom titles
const _origNavigate = navigate;

function renderSidebarEditor() {
  if (!_sidebarConfig) _sidebarConfig = loadSidebarConfig();
  const cfg = _sidebarConfig;

  let html = `
    <div class="sb-logo-section">
      <div class="settings-section-title">🏷️ Logo & Başlık</div>
      <input class="sb-logo-input" id="sb_logo" value="${cfg.logo}" placeholder="Logo metni" oninput="_sidebarConfig.logo=this.value">
      <input class="sb-logo-input" id="sb_logosub" value="${cfg.logoSub}" placeholder="Alt başlık" oninput="_sidebarConfig.logoSub=this.value">
    </div>
    <div class="settings-section-title">📋 Menü Öğeleri <span style="font-weight:400;text-transform:none;letter-spacing:0;color:var(--text3);font-size:10px">— sürükle/bırak ile sırala</span></div>
    <div id="sb_items_list">`;

  cfg.items.forEach((item, idx) => {
    // Toplu Mail öğesini editörde de gizle
    const _el = (item.label || '').toLowerCase().replace(/\s/g,'');
    const _eu = (item.url   || '').toLowerCase();
    if (_el.includes('toplumail') || _el.includes('mailer') ||
        _eu.includes('toplumail') || _eu.includes('mailer') ||
        item.page === 'mailer'    || item.page === 'toplumail') return;

    if (item.type === 'section') {
      html += `<div class="sb-section-header" data-idx="${idx}">
        <span class="sb-drag-handle" data-idx="${idx}">⠿</span>
        <input class="sb-section-input" value="${item.label}" 
          oninput="_sidebarConfig.items[${idx}].label=this.value" placeholder="Bölüm başlığı">
        <span class="sb-item-type">bölüm</span>
        <button type="button" class="sb-delete-btn" onclick="sbDeleteItem(${idx})">✕</button>
      </div>`;
    } else if (item.type === 'page') {
      const checked = item.visible !== false ? 'checked' : '';
      html += `<div class="sb-edit-item" data-idx="${idx}">
        <span class="sb-drag-handle" data-idx="${idx}">⠿</span>
        <input class="sb-item-icon-input" value="${item.icon||''}" maxlength="4"
          oninput="_sidebarConfig.items[${idx}].icon=this.value" placeholder="🏠">
        <input class="sb-item-label-input" value="${item.label}"
          oninput="_sidebarConfig.items[${idx}].label=this.value" placeholder="Menü adı">
        <label class="sb-vis-toggle" title="Göster/Gizle">
          <input type="checkbox" ${checked} onchange="_sidebarConfig.items[${idx}].visible=this.checked">
        </label>
        <span class="sb-item-type">${item.page}</span>
        <button type="button" class="sb-delete-btn" onclick="sbDeleteItem(${idx})">✕</button>
      </div>`;
    } else if (item.type === 'link') {
      html += `<div class="sb-edit-item" data-idx="${idx}">
        <span class="sb-drag-handle" data-idx="${idx}">⠿</span>
        <input class="sb-item-icon-input" value="${item.icon||'🔗'}" maxlength="4"
          oninput="_sidebarConfig.items[${idx}].icon=this.value">
        <input class="sb-item-label-input" value="${item.label}"
          oninput="_sidebarConfig.items[${idx}].label=this.value" placeholder="Bağlantı adı">
        <input class="sb-item-label-input" value="${item.url||''}"
          oninput="_sidebarConfig.items[${idx}].url=this.value" placeholder="https://...">
        <span class="sb-item-type">link</span>
        <button type="button" class="sb-delete-btn" onclick="sbDeleteItem(${idx})">✕</button>
      </div>`;
    } else if (item.type === 'divider') {
      html += `<div class="sb-edit-item" data-idx="${idx}" style="justify-content:space-between">
        <span class="sb-drag-handle">⠿</span>
        <span style="font-size:11px;color:var(--text3)">— Ayırıcı Çizgi —</span>
        <span class="sb-item-type">divider</span>
        <button type="button" class="sb-delete-btn" onclick="sbDeleteItem(${idx})">✕</button>
      </div>`;
    }
  });

  html += `</div>
    <div class="sb-add-btns">
      <button type="button" class="sb-add-btn" onclick="sbAddItem('section')">+ Bölüm</button>
      <button type="button" class="sb-add-btn" onclick="sbAddItem('link')">+ Link</button>
      <button type="button" class="sb-add-btn" onclick="sbAddItem('divider')">+ Çizgi</button>
    </div>
    <button type="button" class="btn-settings-reset" style="width:100%;margin-bottom:8px" onclick="sbReset()">↺ Menüyü Sıfırla</button>`;

  return html;
}

function sbDeleteItem(idx) {
  _sidebarConfig.items.splice(idx, 1);
  renderSettingsBody();
}

function sbAddItem(type) {
  if (type === 'section') {
    _sidebarConfig.items.push({ type: 'section', label: 'Yeni Bölüm' });
  } else if (type === 'link') {
    _sidebarConfig.items.push({ type: 'link', icon: '🔗', label: 'Yeni Link', url: 'https://' });
  } else if (type === 'divider') {
    _sidebarConfig.items.push({ type: 'divider' });
  }
  renderSettingsBody();
}

function sbReset() {
  _sidebarConfig = JSON.parse(JSON.stringify(DEFAULT_SIDEBAR));
  renderSettingsBody();
}

function initSidebarDrag() {
  const list = document.getElementById('sb_items_list');
  if (!list) return;
  let dragging = null, dragOverIdx = null;

  list.querySelectorAll('.sb-drag-handle').forEach(handle => {
    const item = handle.closest('[data-idx]');
    if (!item) return;
    handle.addEventListener('mousedown', e => {
      e.preventDefault();
      dragging = item;
      item.style.opacity = '0.5';
      item.style.transform = 'scale(0.98)';
    });
  });

  document.addEventListener('mousemove', e => {
    if (!dragging) return;
    const elements = list.querySelectorAll('[data-idx]');
    elements.forEach(el => {
      if (el === dragging) return;
      const rect = el.getBoundingClientRect();
      if (e.clientY > rect.top && e.clientY < rect.bottom) {
        dragOverIdx = parseInt(el.dataset.idx);
      }
    });
  });

  document.addEventListener('mouseup', () => {
    if (!dragging) return;
    dragging.style.opacity = '';
    dragging.style.transform = '';
    const fromIdx = parseInt(dragging.dataset.idx);
    if (dragOverIdx !== null && dragOverIdx !== fromIdx) {
      const items = _sidebarConfig.items;
      const [moved] = items.splice(fromIdx, 1);
      const toIdx = dragOverIdx > fromIdx ? dragOverIdx - 1 : dragOverIdx;
      items.splice(toIdx, 0, moved);
      renderSettingsBody();
    }
    dragging = null;
    dragOverIdx = null;
  });
}

// Override saveSettings to also save sidebar
const _origSaveSettings = saveSettings;
function saveSettings() {
  localStorage.setItem('ef_theme', JSON.stringify(_liveVars));
  saveBgSettings();
  if (_sidebarConfig) {
    saveSidebarConfig(_sidebarConfig);
    applySidebarConfig(_sidebarConfig);
  }
  // Text overrides are saved live (onTextChange), just apply
  applyAllTexts();
  closeSettings();
  toast('Ayarlar kaydedildi! ✓', 'success');
}

// Override resetSettings
const _origResetSettings = resetSettings;
function resetSettings() {
  _liveVars = {...DEFAULT_VARS};
  applyVars(_liveVars);
  _sidebarConfig = JSON.parse(JSON.stringify(DEFAULT_SIDEBAR));
  applySidebarConfig(_sidebarConfig);
  _textOverrides = {};
  localStorage.removeItem('ef_texts');
  applyAllTexts();
  renderSettingsBody();
  localStorage.removeItem('ef_theme');
  localStorage.removeItem('ef_sidebar');
  localStorage.removeItem('ef_bg');
  try { DB.set(BG_SETTINGS_DB_KEY, null); } catch (e) {}
  _bgImageData = null; applyBgImage();
  toast('Tüm ayarlar sıfırlandı.', 'info');
}

// Apply saved sidebar on load
(function() {
  const cfg = loadSidebarConfig();
  if (localStorage.getItem('ef_sidebar')) {
    applySidebarConfig(cfg);
  }
})();



// ============ METİN DÜZENLEYİCİ ============
const TEXT_CATEGORIES = {
  'İlan Durumları':        ['prop.status.active','prop.status.sold','prop.status.rented'],
  'Gösterim Sonuçları':    ['show.result.interested','show.result.thinking','show.result.rejected'],
  'Müşteri Talep Türleri': ['client.demand.buy','client.demand.rent'],
  'Müşteri Durumları':     ['client.status.new','client.status.contacted','client.status.property_shown','client.status.negotiation','client.status.closed'],
  'Kontrat Durumları':     ['contract.status.active','contract.status.vacated','contract.status.renewed'],
  'İşlem Türleri':         ['tx.type.sale','tx.type.rental'],
  'Talep Durumları':       ['demand.status.open','demand.status.matched','demand.status.closed'],
  'Gelir/Gider':           ['acc.type.income','acc.type.expense'],
  'İlan Tipleri':      ['type.apartment','type.villa','type.land','type.commercial','type.A1','type.A2','type.A3','type.A4','type.B1','type.B2','type.B3','type.B4','type.G1','type.G2','type.ara-blok','type.GD1','type.GD2','type.GD3','type.is-hani','type.carsi'],
  'İlan Türleri':      ['listing.sale','listing.rent'],
  'Müşteri Durumları': ['client.status.new','client.status.contacted','client.status.property shown','client.status.negotiation','client.status.closed'],
  'Gösterim Sonuçları':['showing.interested','showing.thinking','showing.rejected'],
  'Talep Türleri':     ['demand.buy','demand.rent'],
  'Kaynak Etiketleri': ['source.Sahibinden','source.Instagram','source.referral','source.signboard','source.other'],
  'Sayfa Başlıkları': ['page.dashboard','page.followup','page.clients','page.properties','page.showings','page.pipeline','page.transactions','page.accounting','page.alerts','page.contracts','page.owners'],
  'Ekle Butonları':   ['btn.add.clients','btn.add.properties','btn.add.showings','btn.add.transactions','btn.add.accounting','btn.add.dashboard','btn.add.contracts','btn.add.owners'],
  'Tablo Başlıkları': ['col.name','col.phone','col.demand','col.location','col.budget','col.rooms','col.source','col.status','col.birthday','col.score','col.actions','col.date','col.type','col.property','col.client','col.commission','col.amount','col.description','col.agent','col.price','col.sqm','col.title'],
  'Modül İsimleri':   ['entity.client','entity.property','entity.showing','entity.transaction','entity.contract','entity.owner'],
  'Form Etiketleri':  ['form.name','form.phone','form.demand','form.location','form.budget','form.rooms','form.source','form.status','form.birthday','form.notes','form.title','form.prop_type','form.listing_type','form.sqm','form.price','form.owner_name','form.owner_phone','form.owner_birthday','form.contract_end','form.agent','form.rent_amount','form.deposit','form.start_date','form.end_date','form.tenant_name','form.tenant_phone','form.door_number'],
  'Durum Etiketleri': ['status.new','status.contacted','status.shown','status.negotiation','status.closed','status.active','status.sold','status.rented','status.vacated','status.renewed'],
  'Menü Bölümleri':   ['nav.section.overview','nav.section.modules','nav.section.finance'],
  'Dashboard İstatistikleri': ['stat.clients','stat.listings','stat.showings','stat.contracts','stat.monthly_income','stat.monthly_expense','stat.net_balance'],
  'Boş Durum Mesajları': ['empty.clients','empty.properties','empty.showings','empty.transactions','empty.accounting','empty.contracts','empty.owners','empty.followup','empty.alerts','empty.pipeline'],
  'Genel Arayüz':     ['ui.save','ui.update','ui.cancel','ui.delete','ui.edit','ui.add','ui.search','ui.all','ui.filter','ui.import','ui.today','ui.upcoming','ui.income','ui.expense','ui.total','ui.monthly_total','ui.ok','ui.back'],
};

let _textSearch = '';

function renderTextEditor() {
  const overrides = loadTextOverrides();
  let html = `
    <div style="margin-bottom:14px;display:flex;gap:8px;align-items:center">
      <input class="search-input" style="flex:1;width:auto" placeholder="🔍 Metin ara…"
        value="${_textSearch}" oninput="_textSearch=this.value;document.getElementById('te_body').innerHTML=renderTextEditorBody()">
      <button type="button" class="btn-settings-reset" style="white-space:nowrap;padding:8px 12px" onclick="resetAllTexts()">↺ Sıfırla</button>
    </div>
    <div id="te_body">${renderTextEditorBody()}</div>`;
  return html;
}

function renderTextEditorBody() {
  const overrides = loadTextOverrides();
  const q = (_textSearch||'').toLowerCase();
  let html = '';
  let hasResults = false;

  Object.entries(TEXT_CATEGORIES).forEach(([catName, keys]) => {
    const filtered = keys.filter(k => {
      if (!q) return true;
      const def = APP_TEXTS_DEFAULT[k] || '';
      const ov  = overrides[k] || '';
      return k.includes(q) || def.toLowerCase().includes(q) || ov.toLowerCase().includes(q);
    });
    if (!filtered.length) return;
    hasResults = true;

    html += `<div class="settings-section">
      <div class="settings-section-title">${catName} <span style="font-weight:400;color:var(--text3)">(${filtered.length})</span></div>`;

    filtered.forEach(key => {
      const def = APP_TEXTS_DEFAULT[key] || key;
      const cur = overrides[key] !== undefined ? overrides[key] : def;
      const isModified = overrides[key] !== undefined && overrides[key] !== def;
      const safeKey = key.replace(/\./g,'__');
      html += `<div class="setting-row" style="align-items:flex-start;margin-bottom:10px">
        <div class="setting-label" style="font-size:11px;color:${isModified?'var(--gold)':'var(--text3)'};min-width:0;flex:0.4;word-break:break-all">
          ${isModified ? '✏️ ' : ''}${key}
        </div>
        <div style="flex:0.6;display:flex;flex-direction:column;gap:4px">
          <input class="sb-item-label-input" id="te_${safeKey}"
            value="${cur.replace(/"/g,'&quot;')}"
            placeholder="${def.replace(/"/g,'&quot;')}"
            oninput="onTextChange('${key}',this.value)"
            style="width:100%;${isModified?'border-color:var(--gold)':''}"
          >
          ${isModified ? `<span style="font-size:10px;color:var(--text3)">Varsayılan: ${def} <button type="button" onclick="resetText('${key}')" style="background:none;border:none;color:var(--red);cursor:pointer;font-size:10px;padding:0">↺</button></span>` : ''}
        </div>
      </div>`;
    });
    html += '</div>';
  });

  if (!hasResults) html = '<div style="color:var(--text3);font-size:13px;padding:20px 0;text-align:center">Sonuç bulunamadı.</div>';
  return html;
}

function onTextChange(key, val) {
  const def = APP_TEXTS_DEFAULT[key];
  const overrides = loadTextOverrides();
  if (val === def) {
    delete overrides[key];
  } else {
    overrides[key] = val;
  }
  _textOverrides = overrides;
  localStorage.setItem('ef_texts', JSON.stringify(overrides));
  // Live preview
  applyAllTexts();
}

function resetText(key) {
  const overrides = loadTextOverrides();
  delete overrides[key];
  _textOverrides = overrides;
  localStorage.setItem('ef_texts', JSON.stringify(overrides));
  applyAllTexts();
  // Refresh the text editor view
  const bodyEl = document.getElementById('te_body');
  if (bodyEl) bodyEl.innerHTML = renderTextEditorBody();
}

function resetAllTexts() {
  if (!confirm('Tüm metin değişikliklerini sıfırlamak istediğinizden emin misiniz?')) return;
  _textOverrides = {};
  localStorage.removeItem('ef_texts');
  applyAllTexts();
  const bodyEl = document.getElementById('te_body');
  if (bodyEl) bodyEl.innerHTML = renderTextEditorBody();
  toast('Tüm metinler varsayılana döndürüldü.', 'info');
}

// ============ METİN YÖNETİM SİSTEMİ ============
// Tüm uygulama metinleri burada tanımlıdır.
// T('key') ile erişilir — önce özel kayıtta arar, sonra varsayılana döner.


// User overrides stored in localStorage
// [TEXT_HELPERS_MOVED_TO_TOP]


// ============ TOPLU SEÇİM ============
var _selected = {}; // { moduleName: Set of ids }

function getSelected(mod) {
  if (!_selected[mod]) _selected[mod] = new Set();
  return _selected[mod];
}

function toggleSelect(mod, id) {
  var sel = getSelected(mod);
  if (sel.has(id)) sel.delete(id); else sel.add(id);
  updateBulkBar(mod);
}

function selectAll(mod) {
  var ids = getAllIds(mod);
  var sel = getSelected(mod);
  ids.forEach(function(id) { sel.add(id); });
  refreshCheckboxes(mod);
  updateBulkBar(mod);
}

function deselectAll(mod) {
  _selected[mod] = new Set();
  refreshCheckboxes(mod);
  updateBulkBar(mod);
}

function getAllIds(mod) {
  var sel1 = document.querySelectorAll('#' + mod + 'Table .row-check');
  var sel2 = document.querySelectorAll('#' + mod + 'Grid .card-check, #' + mod + 'sGrid .card-check');
  var sel3 = document.querySelectorAll('#' + mod + 'Board .card-check');
  var sel4 = document.querySelectorAll('#' + mod + 'ListBody .row-check');  // list view
  var all  = Array.from(sel1).concat(Array.from(sel2)).concat(Array.from(sel3)).concat(Array.from(sel4));
  // deduplicate by data-id
  var seen = {};
  return all.filter(function(el) {
    if (!el.dataset.id || seen[el.dataset.id]) return false;
    seen[el.dataset.id] = true;
    return true;
  }).map(function(el) { return el.dataset.id; });
}

function refreshCheckboxes(mod) {
  var sel = getSelected(mod);
  // All checkboxes (table, grid, list)
  var allCbs = Array.from(document.querySelectorAll(
    '#' + mod + 'Table .row-check, ' +
    '#' + mod + 'Grid .card-check, #' + mod + 'sGrid .card-check, ' +
    '#' + mod + 'ListBody .row-check'
  ));
  allCbs.forEach(function(cb) {
    cb.checked = sel.has(cb.dataset.id);
    var row = cb.closest('tr');
    if (row) row.classList.toggle('selected-row', cb.checked);
  });
  // Header checkboxes (multiple possible — table header + list header)
  var all = getAllIds(mod);
  ['hdr-check-' + mod, 'hdr-check-' + mod + '-list'].forEach(function(hdrId) {
    var hdrCb = document.getElementById(hdrId);
    if (!hdrCb) return;
    hdrCb.indeterminate = sel.size > 0 && sel.size < all.length;
    hdrCb.checked = all.length > 0 && sel.size === all.length;
  });
}

function updateBulkBar(mod) {
  refreshCheckboxes(mod);
  var sel = getSelected(mod);
  var bar = document.getElementById('bulk-bar-' + mod);
  if (!bar) return;
  var cnt = document.getElementById('bulk-count-' + mod);
  if (cnt) cnt.textContent = sel.size + ' kayıt seçili';
  bar.classList.toggle('visible', sel.size > 0);
}

function bulkDelete(mod) {
  var sel = getSelected(mod);
  if (!sel.size) return;
  if (!confirm(sel.size + ' kaydı silmek istediğinizden emin misiniz?')) return;
  // Yetki: sadece kendi veya alt kullanıcı kayıtlarını silebilir
  var _cu = getCurrentUser();
  var _visIds = _cu ? getVisibleUserIds() : [];
  var store = DB.getFiltered(mod);
  var toDelete = store.filter(function(r) { return sel.has(r.id); });
  if (_cu && _cu.role !== 'admin') {
    var unauthorized = toDelete.some(function(r) {
      return r.ownerId && _visIds.indexOf(r.ownerId) === -1;
    });
    if (unauthorized) { toast('Bazı kayıtları silme yetkiniz yok.', 'error'); return; }
  }
  DB.setFiltered(mod, store.filter(function(r) { return !sel.has(r.id); }));
  _selected[mod] = new Set();
  renderPage(currentPage);
  updateFollowupBadge();
  updateAlertsBadge();
  if (mod === 'demands') updateDemandsBadge();
  toast(sel.size + ' kayıt silindi.', 'success');
}

function bulkExportCSV(mod) {
  var sel = getSelected(mod);
  if (!sel.size) return;
  var store = DB.get(mod).filter(function(r) { return sel.has(r.id); });
  if (!store.length) return;
  var keys = Object.keys(store[0]).filter(function(k) { return k !== 'files'; });
  var rows = [keys];
  store.forEach(function(r) { rows.push(keys.map(function(k) { return r[k]||''; })); });
  var csv = rows.map(function(r) { return r.map(function(v) { return '"'+String(v).replace(/"/g,'""')+'"'; }).join(','); }).join('\n');
  var blob = new Blob(['\ufeff'+csv], {type:'text/csv;charset=utf-8'});
  var a = document.createElement('a'); a.href = URL.createObjectURL(blob);
  a.download = mod + '_secili.csv'; a.click();
}


var _ownersView = localStorage.getItem('ef_owners_view') || 'grid'; // 'grid' | 'list'

var _ownerSort = 'name_asc'; // default sort

function setOwnerSort(val) {
  _ownerSort = val;
  renderOwners();
  if (_ownersView === 'list') renderOwnersList();
}

function sortOwners(owners) {
  return owners.slice().sort(function(a, b) {
    switch (_ownerSort) {
      case 'name_asc':
        return (a.name||'').localeCompare(b.name||'', 'tr');
      case 'name_desc':
        return (b.name||'').localeCompare(a.name||'', 'tr');
      case 'block_asc':
        return (a.block||'').localeCompare(b.block||'', 'tr');
      case 'block_desc':
        return (b.block||'').localeCompare(a.block||'', 'tr');
      case 'door_asc':
        return (parseInt(a.doorNo)||0) - (parseInt(b.doorNo)||0);
      case 'door_desc':
        return (parseInt(b.doorNo)||0) - (parseInt(a.doorNo)||0);
      case 'date_desc':
        return (b.createdAt||0) - (a.createdAt||0);
      case 'date_asc':
        return (a.createdAt||0) - (b.createdAt||0);
      default:
        return (a.name||'').localeCompare(b.name||'', 'tr');
    }
  });
}


function setOwnersView(view) {
  _ownersView = view;
  localStorage.setItem('ef_owners_view', view);
  var gridEl = document.getElementById('ownersGrid');
  var listEl = document.getElementById('ownersList');
  var btnGrid = document.getElementById('ownersViewGrid');
  var btnList = document.getElementById('ownersViewList');
  if (gridEl) gridEl.style.display = view === 'grid' ? 'grid' : 'none';
  if (listEl) listEl.style.display = view === 'list' ? 'block' : 'none';
  if (btnGrid) btnGrid.style.background = view === 'grid' ? 'var(--gold-dim)' : '';
  if (btnGrid) btnGrid.style.color = view === 'grid' ? 'var(--gold)' : '';
  if (btnList) btnList.style.background = view === 'list' ? 'var(--gold-dim)' : '';
  if (btnList) btnList.style.color = view === 'list' ? 'var(--gold)' : '';
  if (view === 'list') renderOwnersList();
}

function renderOwnersList() {
  var tbody = document.getElementById('ownersListBody');
  if (!tbody) return;
  var _selOwners = getSelected('owners');
  var owners = DB.getFiltered('owners');
  if (ownerSearchFilter) {
    owners = owners.filter(function(o) {
      var phones = (o.ownerPhones||[]).map(function(p){return p.number;}).join(' ');
      var s = [o.name, phones, o.notes, o.block, o.doorNo, o.address].join(' ').toLowerCase();
      return s.includes(ownerSearchFilter);
    });
  }
  if (!owners.length) {
    tbody.innerHTML = '<tr><td colspan="8"><div class="empty-state"><div class="empty-icon">👤</div><div class="empty-text">Mülk sahibi bulunamadı.</div></div></td></tr>';
    return;
  }
  owners = sortOwners(owners);
  tbody.innerHTML = owners.map(function(o) {
    var phones = (o.ownerPhones||[]).filter(function(p){return p.number;});
    if (!phones.length && o.phone) phones = [{ label: '', number: o.phone }];
    var phoneStr = phones.map(function(p){
      var label = p.label ? '<span style="color:var(--text3)">' + p.label + ':</span> ' : '';
      return '<div style="display:flex;align-items:center;gap:6px;flex-wrap:wrap">' + label + '<span class="phone-with-wa">' + p.number + waBtn(p.number) + '</span></div>';
    }).join('') || '—';
    return '<tr class="' + (_selOwners.has(o.id)?'selected-row':'') + '">' +
      '<td><input type="checkbox" class="row-check card-check" data-id="' + o.id + '" ' + (_selOwners.has(o.id)?'checked':'') + ' onclick="event.stopPropagation();toggleSelect(\'owners\',\'' + o.id + '\')"></td>' +
      '<td><strong>' + (o.name||'—') + '</strong></td>' +
      '<td>' + (o.block||'—') + '</td>' +
      '<td>' + (o.doorNo||'—') + '</td>' +
      '<td style="max-width:200px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">' + (o.address||'—') + '</td>' +
      '<td>' + phoneStr + '</td>' +
      '<td>' + (o.birthday||'—') + '</td>' +
      '<td><div class="action-cell">' +
        '<button type="button" class="btn-sm btn-sm-gold" onclick="showOwnerModal(\'' + o.id + '\')">✏️</button>' +
        '<button type="button" class="btn-danger" onclick="deleteRecord(\'owners\',\'' + o.id + '\')">✕</button>' +
      '</div></td>' +
    '</tr>';
  }).join('');
}


// ============ GÖRÜŞME GEÇMİŞİ ============
var _meetingLog = []; // [{date, note}]

function initMeetingLog(existing) {
  _meetingLog = existing ? existing.map(function(m){ return Object.assign({},m); }) : [];
}

function renderMeetingLog() {
  var cont = document.getElementById('meetingLogContainer');
  if (!cont) return;
  if (!_meetingLog.length) {
    cont.innerHTML = '<div style="font-size:12px;color:var(--text3);padding:4px 0 6px">Henüz görüşme kaydı yok.</div>';
    return;
  }
  // Sort newest first
  var sorted = _meetingLog.slice().sort(function(a,b){ return (b.date||'').localeCompare(a.date||''); });
  cont.innerHTML = sorted.map(function(m, i) {
    var realIdx = _meetingLog.indexOf(m);
    return '<div class="phone-row" style="margin-bottom:6px">' +
      '<span style="font-size:12px;color:var(--gold);font-weight:600;flex-shrink:0;min-width:95px">' + (m.date||'—') + '</span>' +
      '<span style="font-size:12px;color:var(--text2);flex:1">' + (m.note||'') + '</span>' +
      '<button type="button" class="btn-rm" onclick="removeMeetingEntry(' + realIdx + ')">✕</button>' +
    '</div>';
  }).join('');
}

function addMeetingEntry() {
  var dateEl = document.getElementById('f_newMeetingDate');
  var noteEl = document.getElementById('f_newMeetingNote');
  if (!dateEl || !dateEl.value) { toast('Tarih seçiniz', 'error'); return; }
  _meetingLog.push({ date: dateEl.value, note: (noteEl ? noteEl.value.trim() : '') });
  dateEl.value = '';
  if (noteEl) noteEl.value = '';
  renderMeetingLog();
  // Auto-update lastMeeting field
  var allDates = _meetingLog.map(function(m){ return m.date; }).filter(Boolean).sort();
  var lastEl = document.getElementById('f_lastMeeting');
  var firstEl = document.getElementById('f_firstMeeting');
  if (lastEl && allDates.length)  lastEl.value  = allDates[allDates.length-1];
  if (firstEl && allDates.length) firstEl.value = allDates[0];
}

function removeMeetingEntry(idx) {
  _meetingLog.splice(idx, 1);
  renderMeetingLog();
  var allDates = _meetingLog.map(function(m){ return m.date; }).filter(Boolean).sort();
  var lastEl  = document.getElementById('f_lastMeeting');
  var firstEl = document.getElementById('f_firstMeeting');
  if (lastEl)  lastEl.value  = allDates.length ? allDates[allDates.length-1] : '';
  if (firstEl) firstEl.value = allDates.length ? allDates[0] : '';
}


// ============ MÜŞTERİ GÖRÜNÜM & SIRALAMA ============
var _clientSort = 'date_desc';
var _clientView = 'table'; // 'table' | 'card'

function setClientSort(val) {
  _clientSort = val;
  var sel = document.getElementById('clientSortSelect');
  if (sel) sel.value = val;
  renderClients();
}

function setClientView(view) {
  _clientView = view;
  var tableWrap = document.querySelector('#page-clients .table-wrap');
  var cardGrid  = document.getElementById('clientsGrid');
  var btnTable  = document.getElementById('clientViewTable');
  var btnCard   = document.getElementById('clientViewCard');
  if (tableWrap) tableWrap.style.display = view === 'table' ? 'block' : 'none';
  if (cardGrid)  cardGrid.style.display  = view === 'card'  ? 'grid'  : 'none';
  if (btnTable) { btnTable.style.background = view==='table'?'var(--gold-dim)':''; btnTable.style.color = view==='table'?'var(--gold)':''; }
  if (btnCard)  { btnCard.style.background  = view==='card' ?'var(--gold-dim)':''; btnCard.style.color  = view==='card' ?'var(--gold)':''; }
  renderClients();
}

function sortClients(arr) {
  return arr.slice().sort(function(a, b) {
    switch (_clientSort) {
      case 'date_desc':    return (b.createdAt||0) - (a.createdAt||0);
      case 'date_asc':     return (a.createdAt||0) - (b.createdAt||0);
      case 'name_asc':     return (a.name||'').localeCompare(b.name||'', 'tr');
      case 'name_desc':    return (b.name||'').localeCompare(a.name||'', 'tr');
      case 'meeting_desc': return (b.lastMeeting||'').localeCompare(a.lastMeeting||'');
      case 'meeting_asc':  return (a.lastMeeting||'').localeCompare(b.lastMeeting||'');
      case 'score_desc':   return calcScore(b) - calcScore(a);
      case 'budget_desc':  return (parseFloat(b.budget)||0) - (parseFloat(a.budget)||0);
      default:             return (b.createdAt||0) - (a.createdAt||0);
    }
  });
}

function renderClientCards(filtered) {
  var grid = document.getElementById('clientsGrid');
  if (!grid) return;
  var _selClients = getSelected('clients');
  if (!filtered.length) {
    grid.innerHTML = '<div class="empty-state" style="grid-column:1/-1"><div class="empty-icon">👥</div><div class="empty-text">Müşteri bulunamadı.</div></div>';
    return;
  }
  grid.innerHTML = filtered.map(function(cl) {
    var score = calcScore(cl);
    var scoreColor = score >= 70 ? 'var(--green)' : score >= 40 ? 'var(--amber)' : 'var(--text3)';
    var statusColors = { new:'var(--blue)', contacted:'var(--amber)', 'property shown':'var(--purple)', negotiation:'var(--gold)', closed:'var(--green)' };
    var statusLabels = { new:'Yeni', contacted:'İletişim', 'property shown':'Gösterildi', negotiation:'Müzakere', closed:'Kapandı' };
    var demandLabel  = cl.demand === 'buy' ? 'Satın Al' : 'Kira';
    var selected = _selClients.has(cl.id);
    return '<div class="owner-card' + (selected?' selected-row':'') + '" style="cursor:default">' +
      '<label class="card-check-wrap"><input type="checkbox" class="card-check" data-id="' + cl.id + '" ' + (selected?'checked':'') + ' onchange="toggleSelect(\'clients\',\'' + cl.id + '\')"></label>' +
      '<div class="owner-card-header">' +
        '<div class="owner-avatar">' + (cl.name||'?').charAt(0).toUpperCase() + '</div>' +
        '<div>' +
          '<div class="owner-card-name">' + (cl.name||'—') + '</div>' +
          '<div class="owner-card-sub" style="display:flex;gap:6px;align-items:center">' +
            '<span style="background:' + (statusColors[cl.status]||'var(--text3)') + '20;color:' + (statusColors[cl.status]||'var(--text3)') + ';font-size:10px;font-weight:700;padding:1px 7px;border-radius:8px">' + (statusLabels[cl.status]||cl.status||'—') + '</span>' +
            '<span style="font-size:10px;color:var(--text3)">' + demandLabel + '</span>' +
          '</div>' +
        '</div>' +
        '<div style="margin-left:auto;text-align:right">' +
          '<div style="font-size:18px;font-weight:700;color:' + scoreColor + '">' + score + '</div>' +
          '<div style="font-size:9px;color:var(--text3)">puan</div>' +
        '</div>' +
      '</div>' +
      '<div class="owner-card-body">' +
        (cl.phone ? '<div class="owner-info-row"><span class="owner-info-label">📞</span><span class="owner-info-value">' + cl.phone + '</span></div>' : '') +
        (cl.location ? '<div class="owner-info-row"><span class="owner-info-label">📍</span><span class="owner-info-value">' + cl.location + '</span></div>' : '') +
        (cl.budget ? '<div class="owner-info-row"><span class="owner-info-label">💰</span><span class="owner-info-value" style="color:var(--gold)">' + fmtCurrency(cl.budget) + '</span></div>' : '') +
        (cl.lastMeeting ? '<div class="owner-info-row"><span class="owner-info-label">📅</span><span class="owner-info-value">Son: ' + cl.lastMeeting + '</span></div>' : '') +
      '</div>' +
      '<div class="owner-card-footer">' +
        '<button type="button" class="btn-sm btn-sm-gold" onclick="editClient(\'' + cl.id + '\')" style="flex:1">✏️ Düzenle</button>' +
        '<button type="button" class="btn-danger" onclick="deleteRecord(\'clients\',\'' + cl.id + '\')">✕</button>' +
      '</div>' +
    '</div>';
  }).join('');
}


// ============ KULLANICI YÖNETİMİ (localStorage) ============
// ============ KULLANICI SİSTEMİ (Roller: admin > supervisor > user) ============
// admin      : Tüm verilere erişir. Supervisor ve user oluşturabilir.
// supervisor : Yalnızca kendi ve kendi alt kullanıcılarının verilerini görür.
//              Kendi adına user oluşturabilir.
// user       : Sadece kendi oluşturduğu verileri görür.

function hashPass(pass) {
  var h = 0;
  for (var i = 0; i < pass.length; i++) {
    h = Math.imul(31, h) + pass.charCodeAt(i) | 0;
  }
  return 'h_' + Math.abs(h).toString(36) + '_' + pass.length;
}

function getUsers() {
  try { return JSON.parse(localStorage.getItem('ef_users') || '[]'); }
  catch { return []; }
}

function saveUsers(users) {
  localStorage.setItem('ef_users', JSON.stringify(users));
}

function getCurrentUser() {
  try { return JSON.parse(sessionStorage.getItem('ef_session') || 'null'); }
  catch { return null; }
}

function setCurrentUser(user) {
  if (user) {
    sessionStorage.setItem('ef_session', JSON.stringify(user));
  } else {
    sessionStorage.removeItem('ef_session');
  }
}

// Mevcut kullanıcının görebileceği kullanıcı id listesini döndürür
function getVisibleUserIds() {
  var cu = getCurrentUser();
  if (!cu) return [];
  if (cu.role === 'admin') {
    // Admin herkesi görür
    return getUsers().map(function(u){ return u.id; });
  }
  if (cu.role === 'supervisor') {
    // Supervisor: kendisi + kendi supervisorId'si olan tüm user'lar
    var ids = [cu.id];
    getUsers().forEach(function(u) {
      if (u.supervisorId === cu.id) ids.push(u.id);
    });
    return ids;
  }
  // user: sadece kendisi
  return [cu.id];
}

// Bir kaydın görünür olup olmadığını kontrol eder
function isRecordVisible(record) {
  var cu = getCurrentUser();
  if (!cu) return false;
  if (cu.role === 'admin') return true;
  // ownerId yoksa (eski kayıt) admin dışı göremez — ama geçiş kolaylığı için admin_default'a ait say
  var owner = record.ownerId || 'admin_default';
  var visible = getVisibleUserIds();
  return visible.indexOf(owner) !== -1;
}

// Yeni kayıt için ownerId ekler
function stampRecord(rec) {
  var cu = getCurrentUser();
  if (cu && !rec.ownerId) rec.ownerId = cu.id;
  return rec;
}

// ── İlk açılışta admin oluştur ────────────────────────────────────────────────
function ensureDefaultAdmin() {
  var users = getUsers();
  if (users.length === 0) {
    users.push({
      id: 'admin_default',
      username: 'admin',
      passwordHash: hashPass('admin123'),
      fullName: 'Admin',
      role: 'admin',
      isActive: true,
      createdAt: Date.now()
    });
    saveUsers(users);
  }
}

// ── Auth işlemleri ─────────────────────────────────────────────────────────────
function handleLogin() {
  var username = document.getElementById('loginUser').value.trim();
  var pass     = document.getElementById('loginPass').value;
  var errEl    = document.getElementById('loginError');
  errEl.classList.remove('show');

  if (!username || !pass) {
    errEl.textContent = 'Kullanıcı adı ve şifre zorunludur.';
    errEl.classList.add('show');
    return;
  }

  var users = getUsers();
  var user  = users.find(function(u) {
    return u.username === username && u.passwordHash === hashPass(pass) && u.isActive !== false;
  });

  if (!user) {
    errEl.textContent = 'Kullanıcı adı veya şifre hatalı.';
    errEl.classList.add('show');
    return;
  }

  // Süre sınırı kontrolü
  if (user.expiryDate) {
    var expTs = new Date(user.expiryDate).getTime();
    if (Date.now() > expTs) {
      errEl.textContent = 'Hesabınızın kullanım süresi dolmuştur. Lütfen yöneticinizle iletişime geçin.';
      errEl.classList.add('show');
      return;
    }
  }

  setCurrentUser({ id: user.id, username: user.username, fullName: user.fullName, role: user.role, supervisorId: user.supervisorId || null });
  showApp();
}

function handleLogout() {
  closeUserMenu();
  setCurrentUser(null);
  showLoginScreen();
  toast('Çıkış yapıldı.', 'info');
}

function showLoginScreen() {
  document.getElementById('loginScreen').style.display = 'flex';
  document.getElementById('appRoot').style.display    = 'none';
  document.getElementById('loginUser').value = '';
  document.getElementById('loginPass').value = '';
  document.getElementById('loginError').classList.remove('show');
}

function showApp() {
  document.getElementById('loginScreen').style.display = 'none';
  document.getElementById('appRoot').style.display     = 'block';
  var cu = getCurrentUser();
  if (!cu) { showLoginScreen(); return; }

  // Süre sınırı kontrolü (oturum yeniden açılınca)
  var users = getUsers();
  var fullUser = users.find(function(u){ return u.id === cu.id; });
  if (fullUser && fullUser.expiryDate && fullUser.role !== 'admin') {
    if (Date.now() > new Date(fullUser.expiryDate).getTime()) {
      setCurrentUser(null);
      showLoginScreen();
      setTimeout(function() { toast('Hesabınızın kullanım süresi dolmuştur.', 'error'); }, 300);
      return;
    }
  }
  // Topbar
  var menuName = document.getElementById('userMenuName');
  if (menuName) menuName.textContent = cu.fullName || cu.username;
  var dName = document.getElementById('dropdownName');
  var roleIcon = cu.role === 'admin' ? ' 👑' : cu.role === 'supervisor' ? ' 🔷' : '';
  if (dName) dName.textContent = cu.fullName + roleIcon;
  var dRole = document.getElementById('dropdownRole');
  var roleLabel = cu.role === 'admin' ? 'Admin' : cu.role === 'supervisor' ? 'Supervisor' : 'Kullanıcı';
  if (dRole) dRole.textContent = roleLabel;
  var adminBtn = document.getElementById('adminPanelBtn');
  if (adminBtn) adminBtn.style.display = (cu.role === 'admin' || cu.role === 'supervisor') ? 'block' : 'none';
  if (!_appStarted) { _appStarted = true; startApp(); }
}

var _appStarted = false;

function toggleUserMenu() {
  document.getElementById('userDropdown').classList.toggle('open');
}
function closeUserMenu() {
  var d = document.getElementById('userDropdown');
  if (d) d.classList.remove('open');
}
document.addEventListener('click', function(e) {
  var wrap = document.getElementById('userMenuWrap');
  if (wrap && !wrap.contains(e.target)) closeUserMenu();
});

// ── Admin: Kullanıcı Yönetimi ──────────────────────────────────────────────────
function openAdminPanel() {
  closeUserMenu();
  document.querySelector('.modal')?.classList.add('modal-wide');
  openModal('👥 Kullanıcı Yönetimi', '<div id="adminPanelBody"></div>');
  renderAdminPanel();
}

// ── Expiry helpers ──────────────────────────────────────────
function getUserExpiryInfo(u) {
  if (!u.expiryDate) return { label: 'Süresiz', cls: 'none', daysLeft: null };
  var now = Date.now();
  var exp = new Date(u.expiryDate).getTime();
  var days = Math.ceil((exp - now) / (1000 * 60 * 60 * 24));
  if (days < 0) return { label: 'Süresi Doldu', cls: 'expired', daysLeft: days };
  if (days <= 14) return { label: days + ' gün kaldı', cls: 'warn', daysLeft: days };
  return { label: days + ' gün kaldı', cls: 'ok', daysLeft: days };
}

function setUserExpiry(uid, months) {
  var users = getUsers();
  var u = users.find(function(x){ return x.id === uid; });
  if (!u) return;
  if (months === 0) {
    u.expiryDate = null;
  } else {
    var d = new Date();
    d.setMonth(d.getMonth() + months);
    u.expiryDate = d.toISOString().split('T')[0];
  }
  saveUsers(users);
  toast(months === 0 ? 'Süre sınırı kaldırıldı.' : months + ' aylık süre sınırı eklendi.', 'success');
  renderAdminPanel();
}

function renderAdminPanel() {
  var body = document.getElementById('adminPanelBody');
  if (!body) return;
  var users = getUsers();
  var cu    = getCurrentUser();
  var isSupervisor = cu.role === 'supervisor';

  // Supervisor sadece kendisi ve kendi alt kullanıcılarını görür
  var visibleUsers = isSupervisor
    ? users.filter(function(u){ return u.id === cu.id || u.supervisorId === cu.id; })
    : users;

  var rows = visibleUsers.map(function(u) {
    var initial = (u.fullName || u.username).charAt(0).toUpperCase();
    var isAdmin  = u.role === 'admin';
    var isSup    = u.role === 'supervisor';
    var isActive = u.isActive !== false;
    var isSelf   = u.id === cu.id;
    var expInfo  = getUserExpiryInfo(u);

    var roleBadge = isAdmin
      ? '<span class="admin-badge">👑 Admin</span>'
      : isSup
        ? '<span class="admin-badge" style="background:var(--blue-dim);color:var(--blue);border-color:rgba(91,141,238,.3)">🔷 Supervisor</span>'
        : '<span class="admin-badge" style="background:var(--surface3);color:var(--text3);border-color:var(--border)">Kullanıcı</span>';

    var supLabel = '';
    if (u.supervisorId) {
      var sup = users.find(function(x){ return x.id === u.supervisorId; });
      supLabel = sup ? ' · Sup: ' + (sup.fullName || sup.username) : '';
    }

    var expiryBadge = '<span class="expiry-badge ' + expInfo.cls + '">' +
      (expInfo.cls === 'expired' ? '⛔ ' : expInfo.cls === 'warn' ? '⚠️ ' : expInfo.cls === 'ok' ? '✅ ' : '∞ ') +
      expInfo.label + '</span>';

    var expiryControls = !isSelf && !isAdmin ? (
      '<div style="display:flex;flex-wrap:wrap;gap:4px;margin-top:8px;align-items:center">' +
        '<span style="font-size:10px;color:var(--text3);font-weight:600;text-transform:uppercase;letter-spacing:.8px;margin-right:2px">Süre:</span>' +
        ['1 Ay|1','2 Ay|2','3 Ay|3','6 Ay|6','1 Yıl|12'].map(function(s) {
          var parts = s.split('|');
          return '<button type="button" class="btn-sm" style="background:var(--surface3);color:var(--text2);font-size:10px;padding:3px 8px" onclick="setUserExpiry(\'' + u.id + '\',' + parts[1] + ')">' + parts[0] + '</button>';
        }).join('') +
        '<button type="button" class="btn-sm" style="background:var(--purple-dim);color:var(--purple);font-size:10px;padding:3px 8px" onclick="setUserExpiry(\'' + u.id + '\',0)">∞ Süresiz</button>' +
      '</div>'
    ) : '';

    var canManage = !isSelf && (cu.role === 'admin' || (isSupervisor && u.supervisorId === cu.id && u.role === 'user'));
    var actionBtns = canManage ? (
      '<div style="display:flex;gap:6px;flex-shrink:0">' +
        (!isAdmin && !isSup && cu.role === 'admin' ? '<button type="button" class="btn-sm" style="background:var(--blue-dim);color:var(--blue);font-size:11px;padding:4px 8px" onclick="makeSupervisorUser(\'' + u.id + '\')" title="Supervisor yap">🔷 Sup</button>' : '') +
        (!isAdmin && !isSup && cu.role === 'admin' ? '<button type="button" class="btn-sm btn-sm-gold" onclick="makeAdminUser(\'' + u.id + '\')" title="Admin yap">👑</button>' : '') +
        (isActive
          ? '<button type="button" class="btn-sm" style="background:var(--red-dim);color:var(--red)" onclick="toggleActiveUser(\'' + u.id + '\',false)">🚫</button>'
          : '<button type="button" class="btn-sm btn-sm-green" onclick="toggleActiveUser(\'' + u.id + '\',true)">✓</button>') +
        '<button type="button" class="btn-sm" style="background:var(--surface3);color:var(--text3)" onclick="resetUserPass(\'' + u.id + '\')">🔑</button>' +
        (cu.role === 'admin' && !isAdmin ? '<button type="button" class="btn-danger" style="font-size:11px;padding:4px 8px" onclick="deleteUser(\'' + u.id + '\')">✕</button>' : '') +
      '</div>'
    ) : '';

    return '<div class="admin-user-row" style="flex-direction:column;align-items:stretch;gap:8px">' +
      '<div style="display:flex;align-items:center;gap:10px">' +
        '<div class="admin-user-avatar">' + initial + '</div>' +
        '<div style="flex:1;min-width:0">' +
          '<div style="font-size:13px;font-weight:600;color:var(--text);display:flex;align-items:center;gap:6px;flex-wrap:wrap">' +
            (u.fullName || u.username) + ' ' + roleBadge +
            (isSelf ? '<span class="admin-badge" style="background:var(--green-dim);color:var(--green);border-color:rgba(76,175,130,.3)">Sen</span>' : '') +
            (!isSelf ? expiryBadge : '') +
          '</div>' +
          '<div style="font-size:11px;color:var(--text3)">@' + u.username +
            (u.expiryDate ? ' · Bitiş: ' + u.expiryDate : '') + supLabel +
          '</div>' +
        '</div>' +
        actionBtns +
      '</div>' +
      expiryControls +
    '</div>';
  }).join('');

  var roleOptions = isSupervisor
    ? '<option value="user">Kullanıcı</option>'
    : '<option value="user">Kullanıcı</option><option value="supervisor">Supervisor</option><option value="admin">Admin</option>';

  body.innerHTML =
    '<div style="margin-bottom:20px">' +
      '<div style="font-size:12px;font-weight:700;color:var(--text3);text-transform:uppercase;letter-spacing:1px;margin-bottom:12px">Kullanıcılar</div>' +
      (rows || '<div style="color:var(--text3);font-size:13px;padding:8px 0">Henüz kullanıcı yok.</div>') +
    '</div>' +
    '<div style="border-top:1px solid var(--border);padding-top:16px">' +
      '<div style="font-size:13px;font-weight:600;color:var(--text);margin-bottom:12px">➕ Yeni Kullanıcı Ekle</div>' +
      '<div class="form-grid">' +
        '<div class="form-group"><label>Ad Soyad *</label><input id="nuName" placeholder="Ad Soyad"></div>' +
        '<div class="form-group"><label>Kullanıcı Adı *</label><input id="nuUser" placeholder="kullanici_adi"></div>' +
        '<div class="form-group"><label>Şifre *</label><input id="nuPass" type="password" placeholder="En az 4 karakter"></div>' +
        '<div class="form-group"><label>Rol</label><select id="nuRole">' + roleOptions + '</select></div>' +
        '<div class="form-group"><label>Süre Sınırı (opsiyonel)</label>' +
          '<select id="nuExpiry">' +
            '<option value="0">Süresiz</option><option value="1">1 Ay</option>' +
            '<option value="2">2 Ay</option><option value="3">3 Ay</option>' +
            '<option value="6">6 Ay</option><option value="12">1 Yıl</option>' +
          '</select>' +
        '</div>' +
      '</div>' +
      '<div class="form-actions">' +
        '<button type="button" class="btn-secondary" onclick="closeModal()">Kapat</button>' +
        '<button type="button" class="btn-primary" onclick="createLocalUser()">Kullanıcı Ekle</button>' +
      '</div>' +
    '</div>';
}
function createLocalUser() {
  var name = document.getElementById('nuName').value.trim();
  var user = document.getElementById('nuUser').value.trim().toLowerCase().replace(/\s+/g,'_');
  var pass = document.getElementById('nuPass').value;
  var role = document.getElementById('nuRole').value;
  var expiryMonths = parseInt(document.getElementById('nuExpiry') ? document.getElementById('nuExpiry').value : '0') || 0;
  if (!name || !user || !pass) { toast('Tüm alanlar zorunludur', 'error'); return; }
  if (pass.length < 4) { toast('Şifre en az 4 karakter olmalı', 'error'); return; }
  var users = getUsers();
  if (users.find(function(u){ return u.username === user; })) {
    toast('Bu kullanıcı adı zaten kullanımda', 'error'); return;
  }
  var expiryDate = null;
  if (expiryMonths > 0) {
    var d = new Date(); d.setMonth(d.getMonth() + expiryMonths);
    expiryDate = d.toISOString().split('T')[0];
  }
  var cu = getCurrentUser();
  // Supervisor olarak ekleyenin id'si supervisorId olarak atanır
  var supervisorId = (cu.role === 'supervisor') ? cu.id : (role === 'user' || role === 'supervisor' ? null : null);
  // Admin supervisor oluşturursa supervisorId null; supervisor user oluşturursa kendi id'si
  if (cu.role === 'supervisor') { role = 'user'; supervisorId = cu.id; }
  users.push({
    id: DB.genId(), username: user, passwordHash: hashPass(pass),
    fullName: name, role: role, isActive: true, createdAt: Date.now(),
    expiryDate: expiryDate, supervisorId: supervisorId
  });
  saveUsers(users);
  toast('Kullanıcı eklendi: @' + user + (expiryDate ? ' (Bitiş: ' + expiryDate + ')' : ''), 'success');
  renderAdminPanel();
}

function makeAdminUser(uid) {
  var users = getUsers();
  var u = users.find(function(x){ return x.id === uid; });
  if (!u) return;
  u.role = 'admin';
  u.supervisorId = null;
  saveUsers(users);
  toast('Admin yetkisi verildi.', 'success');
  renderAdminPanel();
}

function makeSupervisorUser(uid) {
  var users = getUsers();
  var u = users.find(function(x){ return x.id === uid; });
  if (!u) return;
  u.role = 'supervisor';
  u.supervisorId = null;
  saveUsers(users);
  toast('Supervisor yetkisi verildi.', 'success');
  renderAdminPanel();
}

function deleteUser(uid) {
  var cu = getCurrentUser();
  if (cu.role !== 'admin') { toast('Bu işlem için admin yetkisi gereklidir.', 'error'); return; }
  if (!confirm('Bu kullanıcıyı silmek istediğinizden emin misiniz?')) return;
  var users = getUsers().filter(function(u){ return u.id !== uid; });
  saveUsers(users);
  toast('Kullanıcı silindi.', 'info');
  renderAdminPanel();
}

function toggleActiveUser(uid, active) {
  var users = getUsers();
  var u = users.find(function(x){ return x.id === uid; });
  if (!u) return;
  u.isActive = active;
  saveUsers(users);
  toast(active ? 'Kullanıcı aktifleştirildi.' : 'Kullanıcı devre dışı bırakıldı.', 'info');
  renderAdminPanel();
}

function resetUserPass(uid) {
  var newPass = prompt('Yeni şifre girin (en az 4 karakter):');
  if (!newPass || newPass.length < 4) { toast('Geçersiz şifre', 'error'); return; }
  var users = getUsers();
  var u = users.find(function(x){ return x.id === uid; });
  if (!u) return;
  u.passwordHash = hashPass(newPass);
  saveUsers(users);
  toast('Şifre güncellendi.', 'success');
}



// ============ ARKA PLAN FOTOGRAFI ============
var _bgImageData  = null;  // base64
var _bgSize       = 'cover';
var _bgPosition   = 'center';
var _bgOpacity    = 0.15;
var _bgBlur       = 0;
const BG_SETTINGS_DB_KEY = 'bg_settings';

function loadBgSettings() {
  var saved = null;
  try {
    var dbSaved = DB.get(BG_SETTINGS_DB_KEY);
    if (dbSaved && typeof dbSaved === 'object' && !Array.isArray(dbSaved)) {
      saved = dbSaved;
    }
  } catch (e) {}

  if (!saved) {
    try {
      saved = JSON.parse(localStorage.getItem('ef_bg') || 'null');
    } catch (e2) {
      saved = null;
    }
  }

  if (saved) {
    _bgImageData = saved.data  || null;
    _bgSize      = saved.size  || 'cover';
    _bgPosition  = saved.pos   || 'center';
    _bgOpacity   = saved.opacity != null ? saved.opacity : 0.15;
    _bgBlur      = saved.blur  || 0;
  }
}

function saveBgSettings() {
  var payload = {
    data: _bgImageData, size: _bgSize, pos: _bgPosition,
    opacity: _bgOpacity, blur: _bgBlur
  };
  try {
    DB.set(BG_SETTINGS_DB_KEY, payload);
  } catch (e) {
    console.error('Arka plan IndexedDB kaydı başarısız:', e);
  }
  // Legacy key'i temizleyerek localStorage kota riskini azalt.
  try { localStorage.removeItem('ef_bg'); } catch (e2) {}
}

function applyBgImage() {
  var el = document.getElementById('appBgLayer');
  if (!el) return;
  if (!_bgImageData) {
    el.style.display = 'none';
    return;
  }
  el.style.display    = 'block';
  el.style.backgroundImage  = 'url(' + _bgImageData + ')';
  el.style.backgroundSize   = _bgSize;
  el.style.backgroundPosition = _bgPosition;
  el.style.backgroundRepeat = 'no-repeat';
  el.style.backgroundAttachment = 'fixed';
  el.style.opacity     = _bgOpacity;
  el.style.filter      = _bgBlur > 0 ? 'blur(' + _bgBlur + 'px)' : '';
}

function handleBgFile(file) {
  if (!file || !file.type.startsWith('image/')) { toast('Sadece resim dosyası yükleyin', 'error'); return; }
  if (file.size > 8 * 1024 * 1024) { toast("Dosya max 8MB olmali", "error"); return; }
  var reader = new FileReader();
  reader.onload = function(e) {
    _bgImageData = e.target.result;
    applyBgImage();
    renderBgPreview();
    toast('Arka plan uygulandı!', 'success');
  };
  reader.readAsDataURL(file);
}

function removeBgImage() {
  _bgImageData = null;
  applyBgImage();
  renderBgPreview();
}

function renderBgPreview() {
  var cont = document.getElementById('bgPreviewArea');
  if (!cont) return;
  if (_bgImageData) {
    cont.innerHTML =
      '<img class="bg-image-preview" src="' + _bgImageData + '" alt="Arka plan önizleme">' +
      '<button type="button" class="bg-option-btn" style="width:100%;margin-bottom:8px;color:var(--red);border-color:var(--red-dim)" onclick="removeBgImage()">🗑 Arka planı kaldır</button>';
  } else {
    cont.innerHTML = '<div style="font-size:12px;color:var(--text3);padding:8px 0 4px">Henüz fotoğraf yüklenmedi.</div>';
  }
}

function renderBgSection() {
  var cont = document.getElementById('bgSectionContent');
  if (!cont) return;

  // Build HTML safely using template literals (no quote escaping hell)
  cont.innerHTML = [
    '<div class="bg-image-drop" id="bgDropZone">',
      '<input type="file" id="bgFileInput" accept="image/*">',
      '<div class="bg-image-drop-text">📷 Fotograf surukle veya tikla<br>',
        '<span style="font-size:10px">JPG, PNG, WEBP · maks 8MB</span>',
      '</div>',
    '</div>',
    '<div id="bgPreviewArea"></div>',

    '<div style="font-size:11px;font-weight:600;color:var(--text3);text-transform:uppercase;letter-spacing:1px;margin:12px 0 6px">Boyut</div>',
    '<div class="bg-options-row" id="bgSizeRow"></div>',

    '<div style="font-size:11px;font-weight:600;color:var(--text3);text-transform:uppercase;letter-spacing:1px;margin:12px 0 6px">Konum</div>',
    '<div class="bg-options-row" id="bgPosRow"></div>',

    '<div class="bg-opacity-row" style="margin-top:12px">',
      '<span class="bg-opacity-label">Saydamlik</span>',
      '<input type="range" id="bgOpacityRange" min="0" max="100" value="' + Math.round(_bgOpacity*100) + '" style="flex:1;accent-color:var(--gold)">',
      '<span class="bg-opacity-label" id="bgOpacityVal">' + Math.round(_bgOpacity*100) + '%</span>',
    '</div>',
    '<div class="bg-opacity-row">',
      '<span class="bg-opacity-label">Bulaniklik</span>',
      '<input type="range" id="bgBlurRange" min="0" max="20" value="' + _bgBlur + '" style="flex:1;accent-color:var(--gold)">',
      '<span class="bg-opacity-label" id="bgBlurVal">' + _bgBlur + 'px</span>',
    '</div>'
  ].join('');

  // Size buttons
  var sizeRow = document.getElementById('bgSizeRow');
  if (sizeRow) {
    [['cover','Kapla'],['contain','Sigdir'],['100% 100%','Uzat']].forEach(function(item) {
      var btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'bg-option-btn' + (_bgSize === item[0] ? ' active' : '');
      btn.textContent = item[1];
      btn.onclick = (function(s){ return function(){ setBgSize(s); }; })(item[0]);
      sizeRow.appendChild(btn);
    });
  }

  // Position buttons
  var posRow = document.getElementById('bgPosRow');
  if (posRow) {
    [['center','Merkez'],['top','Ust'],['bottom','Alt'],['left','Sol'],['right','Sag']].forEach(function(item) {
      var btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'bg-option-btn' + (_bgPosition === item[0] ? ' active' : '');
      btn.textContent = item[1];
      btn.onclick = (function(p){ return function(){ setBgPosition(p); }; })(item[0]);
      posRow.appendChild(btn);
    });
  }

  // Range listeners
  var opRange = document.getElementById('bgOpacityRange');
  if (opRange) opRange.addEventListener('input', function() {
    _bgOpacity = this.value / 100;
    document.getElementById('bgOpacityVal').textContent = this.value + '%';
    applyBgImage();
  });

  var blurRange = document.getElementById('bgBlurRange');
  if (blurRange) blurRange.addEventListener('input', function() {
    _bgBlur = parseInt(this.value);
    document.getElementById('bgBlurVal').textContent = this.value + 'px';
    applyBgImage();
  });

  // File input listener
  var fileInput = document.getElementById('bgFileInput');
  if (fileInput) fileInput.addEventListener('change', function() {
    handleBgFile(this.files[0]);
  });

  renderBgPreview();

  // Drag-drop
  var dz = document.getElementById('bgDropZone');
  if (dz) {
    dz.addEventListener('dragover',  function(e){ e.preventDefault(); dz.classList.add('drag-over'); });
    dz.addEventListener('dragleave', function(){ dz.classList.remove('drag-over'); });
    dz.addEventListener('drop',      function(e){ e.preventDefault(); dz.classList.remove('drag-over'); handleBgFile(e.dataTransfer.files[0]); });
  }
}

function setBgSize(s)     { _bgSize = s;     applyBgImage(); renderBgSection(); }
function setBgPosition(p) { _bgPosition = p; applyBgImage(); renderBgSection(); }

// saveSettings'e bg kaydetmeyi entegre et

// ============ TALEPLER ============
var _demandFilter = '';
var _demandTypeFilter = '';
var _demandStatusFilter = '';

function filterDemands(val) { _demandFilter = (val||'').toLowerCase(); renderDemands(); }
function filterDemandType(val) { _demandTypeFilter = val; renderDemands(); }
function filterDemandStatus(val) { _demandStatusFilter = val; renderDemands(); }

function renderDemands() {
  updateDemandsBadge();
  var demands  = DB.getFiltered('demands');
  var clients  = DB.getFiltered('clients');

  var filtered = demands.filter(function(d) {
    var cl = clients.find(function(x){ return x.id === d.clientId; });
    var matchQ = !_demandFilter ||
      (d.location||'').toLowerCase().includes(_demandFilter) ||
      (cl ? cl.name.toLowerCase().includes(_demandFilter) : false) ||
      (d.notes||'').toLowerCase().includes(_demandFilter);
    var matchType   = !_demandTypeFilter   || d.demandType === _demandTypeFilter;
    var matchStatus = !_demandStatusFilter || (d.status||'open') === _demandStatusFilter;
    return matchQ && matchType && matchStatus;
  });

  var tbody = document.getElementById('demandsTable');
  if (!tbody) return;

  if (!filtered.length) {
    tbody.innerHTML = '<tr><td colspan="10"><div class="empty-state"><div class="empty-icon">📋</div>' +
      '<div class="empty-text">Henüz talep eklenmedi. Müşteri için talep oluşturun.</div></div></td></tr>';
    return;
  }

  tbody.innerHTML = filtered.map(function(d) {
    var cl      = d.clientId ? clients.find(function(x){ return x.id === d.clientId; }) : null;
    var status  = d.status || 'open';
    var matches = findMatchingProperties(d);

    var statusBadgeHtml =
      status === 'open'    ? '<span class="badge badge-blue">Açık</span>' :
      status === 'matched' ? '<span class="badge badge-gold">Eşleşme Var</span>' :
                             '<span class="badge badge-gray">Kapatıldı</span>';

    var matchHtml = matches.length
      ? '<span class="badge badge-green" style="cursor:pointer" onclick="showDemandMatches(\'' + d.id + '\')" title="Eşleşmeleri Gör">✓ ' + matches.length + ' eşleşme</span>'
      : '<span class="badge badge-gray">—</span>';

    var typeLabel = d.demandType === 'buy' ? 'Satın Al' : 'Kiralık';
    var propTypeLabel = translateType(d.propType);
    var budgetStr = (d.budgetMin || d.budgetMax)
      ? ((d.budgetMin ? fmtCurrency(d.budgetMin) : '?') + ' – ' + (d.budgetMax ? fmtCurrency(d.budgetMax) : '?'))
      : '—';
    var sqmStr = (d.sqmMin || d.sqmMax)
      ? ((d.sqmMin||'?') + '–' + (d.sqmMax||'?') + ' m²')
      : '—';

    return '<tr>' +
      '<td><strong>' + (cl ? cl.name : (d.clientName || '—')) + '</strong></td>' +
      '<td>' + (d.phone ? '<span class="phone-with-wa">' + d.phone + waBtn(d.phone) + '</span>' : '—') + '</td>' +
      '<td><span class="badge ' + (d.demandType==='buy'?'badge-green':'badge-blue') + '">' + typeLabel + '</span></td>' +
      '<td>' + (propTypeLabel||'—') + '</td>' +
      '<td>' + (d.location||'—') + '</td>' +
      '<td style="color:var(--gold)">' + budgetStr + '</td>' +
      '<td>' + (d.rooms||'—') + '</td>' +
      '<td>' + sqmStr + '</td>' +
      '<td>' + statusBadgeHtml + '</td>' +
      '<td>' + matchHtml + '</td>' +
      '<td><div class="action-cell">' +
        '<button class="btn-icon" onclick="showDemandModal(\'' + d.id + '\')" title="Düzenle">✏️</button>' +
        (matches.length ? '<button class="btn-icon" onclick="showDemandMatches(\'' + d.id + '\')" title="Eşleşmeleri Gör">🔍</button>' : '') +
        '<button class="btn-danger" onclick="deleteRecord(\'demands\',\'' + d.id + '\')">✕</button>' +
      '</div></td>' +
    '</tr>';
  }).join('');
}

function translateType(t) {
  var map = {
    apartment:'Daire', villa:'Villa', land:'Arsa', commercial:'Ticari',
    A1:'A1',A2:'A2',A3:'A3',A4:'A4',B1:'B1',B2:'B2',B3:'B3',B4:'B4',
    G1:'G1',G2:'G2','ara-blok':'Ara Blok',GD1:'GD1',GD2:'GD2',GD3:'GD3',
    'is-hani':'İş Hanı Bloğu', carsi:'Çarşı Bloğu'
  };
  return t ? (map[t] || t) : '';
}

function normalizeMatchText(v) {
  return String(v || '')
    .toLocaleLowerCase('tr-TR')
    .replace(/\s+/g, ' ')
    .trim();
}

function isDemandFullySpecified(demand) {
  if (!demand) return false;
  var hasType = demand.demandType === 'buy' || demand.demandType === 'rent';
  var hasPropType = !!(demand.propType && String(demand.propType).trim());
  var hasLocation = !!(demand.location && String(demand.location).trim());
  var hasRooms = !!(demand.rooms && String(demand.rooms).trim());

  var minBudget = toMoneyNumber(demand.budgetMin);
  var maxBudget = toMoneyNumber(demand.budgetMax);
  var hasBudget = minBudget > 0 && maxBudget > 0 && minBudget <= maxBudget;

  var sqmMinRaw = String(demand.sqmMin == null ? '' : demand.sqmMin).trim();
  var sqmMaxRaw = String(demand.sqmMax == null ? '' : demand.sqmMax).trim();
  var sqmMin = parseFloat(sqmMinRaw);
  var sqmMax = parseFloat(sqmMaxRaw);
  var hasSqm = sqmMinRaw !== '' && sqmMaxRaw !== '' && Number.isFinite(sqmMin) && Number.isFinite(sqmMax) && sqmMin > 0 && sqmMax > 0 && sqmMin <= sqmMax;

  return hasType && hasPropType && hasLocation && hasRooms && hasBudget && hasSqm;
}

function findMatchingProperties(demand) {
  if (!isDemandFullySpecified(demand)) return [];

  var minBudget = toMoneyNumber(demand.budgetMin);
  var maxBudget = toMoneyNumber(demand.budgetMax);
  var sqmMin = parseFloat(demand.sqmMin);
  var sqmMax = parseFloat(demand.sqmMax);
  var demandRooms = String(demand.rooms || '').trim().toLowerCase().replace(/\s/g, '');
  var demandLoc = normalizeMatchText(demand.location);

  return DB.getFiltered('properties').filter(function(p) {
    if (!p || p.status !== 'active') return false;

    if (demand.demandType === 'buy'  && p.listingType !== 'sale') return false;
    if (demand.demandType === 'rent' && p.listingType !== 'rent') return false;

    if (!p.type || p.type !== demand.propType) return false;

    if (!p.location || normalizeMatchText(p.location) !== demandLoc) return false;

    if (!p.rooms) return false;
    var propRooms = String(p.rooms).trim().toLowerCase().replace(/\s/g, '');
    if (propRooms !== demandRooms) return false;

    var price = toMoneyNumber(p.price);
    if (price <= 0 || price < minBudget || price > maxBudget) return false;

    var sqm = parseFloat(p.sqm);
    if (!Number.isFinite(sqm) || sqm <= 0 || sqm < sqmMin || sqm > sqmMax) return false;

    return true;
  });
}
function showDemandMatches(demandId) {
  var demand = DB.getFiltered('demands').find(function(d){ return d.id === demandId; });
  if (!demand) return;
  var cl = DB.getFiltered('clients').find(function(x){ return x.id === demand.clientId; });
  var matches = findMatchingProperties(demand);
  if (!matches.length) { toast('Eşleşen ilan bulunamadı.', 'info'); return; }
  document.querySelector('.modal')?.classList.add('modal-wide');
  openModal('🔍 Eşleşen İlanlar — ' + (cl ? cl.name : 'Talep'),
    '<div style="font-size:13px;color:var(--text2);margin-bottom:16px">' +
      (cl ? cl.name : '') + ' için <strong>' + matches.length + '</strong> eşleşen aktif ilan.</div>' +
    '<div style="display:flex;flex-direction:column;gap:10px">' +
    matches.map(function(p) {
      return '<div style="background:var(--surface2);border:1px solid var(--border);border-radius:10px;padding:14px;display:flex;align-items:center;gap:14px">' +
        '<div style="flex:1">' +
          '<div style="font-size:14px;font-weight:600;color:var(--text)">' + p.title + '</div>' +
          '<div style="font-size:12px;color:var(--text3);margin-top:3px">' +
            (p.location||'') + ' · ' + (p.rooms||'') + ' · ' + (p.sqm ? p.sqm + ' m²' : '') +
          '</div>' +
        '</div>' +
        '<div style="font-size:15px;font-weight:700;color:var(--gold)">' + fmtCurrency(p.price) + '</div>' +
        '<button class="btn-sm btn-sm-gold" onclick="closeModal();editProperty(\'' + p.id + '\')">Detay ›</button>' +
      '</div>';
    }).join('') +
    '</div><div class="form-actions"><button class="btn-secondary" onclick="closeModal()">Kapat</button></div>'
  );
}

function onDemandClientChange(clientId) {
  var nameEl = document.getElementById('dm_clientname');
  var phoneEl = document.getElementById('dm_phone');
  if (!nameEl) return;
  if (!clientId) {
    nameEl.value = '';
    nameEl.disabled = false;
    if (phoneEl) { phoneEl.value = ''; phoneEl.disabled = false; }
    return;
  }
  var cl = DB.getFiltered('clients').find(function(x){ return x.id === clientId; });
  if (cl) {
    nameEl.value = cl.name;
    nameEl.disabled = true;
    if (phoneEl) {
      phoneEl.value = cl.phone || '';
      phoneEl.disabled = true;
    }
  }
}

var PROP_TYPES = [
  ['','— Fark Etmez —'],['apartment','Daire'],['villa','Villa'],['land','Arsa'],
  ['commercial','Ticari'],['A1','A1'],['A2','A2'],['A3','A3'],['A4','A4'],
  ['B1','B1'],['B2','B2'],['B3','B3'],['B4','B4'],['G1','G1'],['G2','G2'],
  ['ara-blok','Ara Blok'],['GD1','GD1'],['GD2','GD2'],['GD3','GD3'],
  ['is-hani','İş Hanı Bloğu'],['carsi','Çarşı Bloğu']
];

function showDemandModal(existingId) {
  var existing = existingId ? DB.getFiltered('demands').find(function(d){ return d.id === existingId; }) : null;
  var v = existing || {};
  var clients = DB.getFiltered('clients');
  document.querySelector('.modal')?.classList.add('modal-wide');
  openModal(existing ? 'Talebi Düzenle' : 'Yeni Talep Ekle',
    '<div class="form-grid">' +
      '<div class="form-group"><label>Kayıtlı Müşteri (opsiyonel)</label>' +
        '<select id="dm_client" onchange="onDemandClientChange(this.value)"><option value="">— Listeden seç —</option>' +
        clients.map(function(cl){
          return '<option value="' + cl.id + '"' + (v.clientId===cl.id?' selected':'') + '>' + cl.name + (cl.phone ? ' · '+cl.phone : '') + '</option>';
        }).join('') +
        '</select></div>' +
      '<div class="form-group"><label>Ad Soyad (müşteri seçilmediyse)</label>' +
        '<input id="dm_clientname" value="' + (v.clientName||'') + '" placeholder="Ad Soyad"></div>' +
      '<div class="form-group"><label>Telefon Numarası</label>' +
        '<input id="dm_phone" value="' + (v.phone||'') + '" placeholder="05xx xxx xx xx"></div>' +
      '<div class="form-group"><label>Talep Türü</label><select id="dm_type">' +
        '<option value="buy"'  + (v.demandType==='buy' ?' selected':'') + '>Satın Almak</option>' +
        '<option value="rent"' + (v.demandType==='rent'?' selected':'') + '>Kiralamak</option>' +
        '</select></div>' +
      '<div class="form-group"><label>Gayrimenkul Tipi</label><select id="dm_proptype">' +
        PROP_TYPES.map(function(x){
          return '<option value="'+x[0]+'"'+(v.propType===x[0]?' selected':'')+'>'+x[1]+'</option>';
        }).join('') +
        '</select></div>' +
      '<div class="form-group"><label>Tercih Edilen Lokasyon</label>' +
        '<input id="dm_location" value="' + (v.location||'') + '" placeholder="İlçe, Şehir"></div>' +
      '<div class="form-group"><label>Min Bütçe (₺)</label>' +
        '<input id="dm_budgetmin" type="text" inputmode="numeric" value="' + formatMoneyInput(v.budgetMin||'') + '" placeholder="0"></div>' +
      '<div class="form-group"><label>Max Bütçe (₺)</label>' +
        '<input id="dm_budgetmax" type="text" inputmode="numeric" value="' + formatMoneyInput(v.budgetMax||'') + '" placeholder="0"></div>' +
      '<div class="form-group"><label>Oda Sayısı</label>' +
        '<input id="dm_rooms" value="' + (v.rooms||'') + '" placeholder="örn. 3+1"></div>' +
      '<div class="form-group"><label>Min m²</label>' +
        '<input id="dm_sqmmin" type="number" value="' + (v.sqmMin||'') + '" placeholder="0"></div>' +
      '<div class="form-group"><label>Max m²</label>' +
        '<input id="dm_sqmmax" type="number" value="' + (v.sqmMax||'') + '" placeholder="0"></div>' +
      '<div class="form-group"><label>Durum</label><select id="dm_status">' +
        '<option value="open"'    + ((v.status||'open')==='open'    ?' selected':'') + '>Açık</option>' +
        '<option value="matched"' + (v.status==='matched' ?' selected':'') + '>Eşleşme Var</option>' +
        '<option value="closed"'  + (v.status==='closed'  ?' selected':'') + '>Kapatıldı</option>' +
        '</select></div>' +
      '<div class="form-group full"><label>Notlar / Özel İstekler</label>' +
        '<textarea id="dm_notes" placeholder="Müşterinin özel istekleri…">' + (v.notes||'') + '</textarea></div>' +
    '</div>' +
    '<div class="form-actions">' +
      '<button type="button" class="btn-secondary" onclick="closeModal()">İptal</button>' +
      '<button type="button" class="btn-primary" onclick="saveDemand(\'' + (existingId||'') + '\')">' +
        (existing ? 'Güncelle' : 'Talep Ekle') +
      '</button>' +
    '</div>'
  );
  if (v.clientId) onDemandClientChange(v.clientId);
  bindMoneyInputsById(['dm_budgetmin','dm_budgetmax']);
}

function saveDemand(existingId) {
  try {
    var clientId   = document.getElementById('dm_client').value;
    var clientName = document.getElementById('dm_clientname') ? document.getElementById('dm_clientname').value.trim() : '';
    if (!clientId && !clientName) { toast('Müşteri seçin veya ad soyad girin', 'error'); return; }

    if (clientId) {
      var cl = DB.getFiltered('clients').find(function(x){ return x.id === clientId; });
      if (cl) clientName = cl.name;
    }

    var phone = document.getElementById('dm_phone') ? document.getElementById('dm_phone').value.trim() : '';
    if (clientId && !phone) {
      var cl2 = DB.getFiltered('clients').find(function(x){ return x.id === clientId; });
      if (cl2) phone = cl2.phone || '';
    }

    var demands = DB.getFiltered('demands');
    var rec = {
      id:         existingId || DB.genId(),
      clientId:   clientId,
      clientName: clientName,
      phone:      phone,
      demandType: document.getElementById('dm_type').value,
      propType:   document.getElementById('dm_proptype').value,
      location:   document.getElementById('dm_location').value.trim(),
      budgetMin:  getMoneyRawById('dm_budgetmin'),
      budgetMax:  getMoneyRawById('dm_budgetmax'),
      rooms:      document.getElementById('dm_rooms').value.trim(),
      sqmMin:     document.getElementById('dm_sqmmin').value,
      sqmMax:     document.getElementById('dm_sqmmax').value,
      status:     document.getElementById('dm_status').value,
      notes:      document.getElementById('dm_notes').value.trim(),
      createdAt:  existingId
        ? ((demands.find(function(d){ return d.id===existingId; })||{}).createdAt || Date.now())
        : Date.now()
    };

    var matchesNow = [];
    if ((rec.status||'open') !== 'closed') {
      try {
        matchesNow = findMatchingProperties(rec);
      } catch (matchErr) {
        console.error('Talep eşleşme kontrolü hatası:', matchErr);
        matchesNow = [];
      }
      rec.status = matchesNow.length > 0 ? 'matched' : 'open';
    }

    if (!existingId && !rec.ownerId) { var _cu = getCurrentUser(); if (_cu) rec.ownerId = _cu.id; }
    var idx = demands.findIndex(function(d){ return d.id === existingId; });
    if (idx > -1) demands[idx] = rec; else demands.push(rec);
    DB.setFiltered('demands', demands);

    closeModal();
    renderPage(currentPage);
    updateDemandsBadge();

    if (matchesNow.length > 0) {
      toast('🎯 Tam eşleşme bulundu: ' + matchesNow.length + ' ilan', 'success');
    } else {
      toast(existingId ? 'Talep güncellendi!' : 'Talep eklendi!');
    }
  } catch (e) {
    console.error('saveDemand error:', e);
    toast('Kaydetme sırasında hata oluştu: ' + (e && e.message ? e.message : 'Bilinmeyen hata'), 'error');
  }
}
function checkAllDemandMatches() {
  var demands = DB.getFiltered('demands');
  var changed  = false;
  var matchCount = 0;
  demands.forEach(function(d) {
    if ((d.status||'open') === 'closed') return;
    var matches = findMatchingProperties(d);
    if (matches.length > 0) {
      if (d.status !== 'matched') { d.status = 'matched'; changed = true; }
      matchCount++;
    } else {
      if (d.status === 'matched') { d.status = 'open'; changed = true; }
    }
  });
  if (changed) DB.setFiltered('demands', demands);
  updateDemandsBadge();
  renderDemands();
  if (matchCount > 0) {
    toast('🎯 ' + matchCount + ' talep için portföyde eşleşme bulundu!', 'success');
  } else {
    toast('Eşleşen ilan bulunamadı.', 'info');
  }
}

function checkDemandMatches(prop) {
  var demands = DB.getFiltered('demands').filter(function(d){ return (d.status||'open') !== 'closed'; });
  var matched = demands.filter(function(d){
    return findMatchingProperties(d).some(function(p){ return p.id === prop.id; });
  });
  if (matched.length) {
    var names = matched.map(function(d){
      var cl = DB.getFiltered('clients').find(function(x){ return x.id === d.clientId; });
      return cl ? cl.name : 'Müşteri';
    });
    toast('🎯 ' + matched.length + ' talep eşleşmesi: ' + names.join(', '), 'info');
    // Eşleşen taleplerin durumunu 'matched' yap
    var demands2 = DB.getFiltered('demands');
    matched.forEach(function(dm) {
      var idx = demands2.findIndex(function(x){ return x.id === dm.id; });
      if (idx > -1 && demands2[idx].status === 'open') demands2[idx].status = 'matched';
    });
    DB.setFiltered('demands', demands2);
    updateDemandsBadge();
    if (currentPage === 'demands') renderDemands();
  }
}

function updateDemandsBadge() {
  var demands = DB.getFiltered('demands').filter(function(d){ return (d.status||'open') !== 'closed'; });
  var matchedDemandCount = demands.filter(function(d){
    return findMatchingProperties(d).length > 0;
  }).length;
  var badge = document.getElementById('demandsBadge');
  if (!badge) return;
  if (matchedDemandCount > 0) {
    badge.textContent = matchedDemandCount + ' talep eşleşti';
    badge.style.display = 'inline';
    badge.style.background = 'var(--green)';
  } else {
    badge.style.display = 'none';
  }
}

// ============ DANIŞMAN PERFORMANS ============
var _perfPeriod     = 'all';
var _perfPagePeriod = 'all';

// ── Modal (dropdown shortcut) ──
function openPerfModal() {
  closeUserMenu();
  navigate('performance');
}
function closePerfModal() {
  document.getElementById('perfModalOverlay').classList.remove('open');
}

// ── Period setters ──
function setPerfPeriod(period, el) {
  _perfPeriod = period;
  document.querySelectorAll('#perfPeriodTabs .perf-period-tab').forEach(function(t){ t.classList.remove('active'); });
  if (el) el.classList.add('active');
  renderPerfChart();
}
function setPerfPagePeriod(period, el) {
  _perfPagePeriod = period;
  document.querySelectorAll('#perfPagePeriodTabs .perf-period-tab').forEach(function(t){ t.classList.remove('active'); });
  if (el) el.classList.add('active');
  renderPerformancePage();
}

// ── Shared date range builder ──
function buildPerfDateRange(period) {
  var now = new Date();
  if (period === 'month')   return { from: new Date(now.getFullYear(), now.getMonth(), 1), to: now };
  if (period === 'quarter') return { from: new Date(now.getFullYear(), now.getMonth() - 2, 1), to: now };
  if (period === 'year')    return { from: new Date(now.getFullYear(), 0, 1), to: now };
  return null;
}
function getPerfDateRange()     { return buildPerfDateRange(_perfPeriod); }
function getPerfPageDateRange() { return buildPerfDateRange(_perfPagePeriod); }

// ── Core data builder ──
function buildAgentStats(range) {
  var transactions = DB.getFiltered('transactions');
  var properties   = DB.getFiltered('properties');
  var clients      = DB.getFiltered('clients');

  var filtered = transactions.filter(function(t) {
    if (!range) return true;
    if (!t.date) return false;
    var d = new Date(t.date);
    return d >= range.from && d <= range.to;
  });

  var agentMap = {};
  filtered.forEach(function(t) {
    var p = properties.find(function(x){ return x.id === t.propertyId; });
    var c = clients.find(function(x){ return x.id === t.clientId; });
    // prefer agent stored on transaction itself, fall back to property agent
    var agent = t.agent || (p && p.agent ? p.agent : '') || 'Belirtilmemiş';
    if (!agentMap[agent]) {
      agentMap[agent] = { name: agent, count: 0, commission: 0, saleCount: 0, rentCount: 0, propValue: 0, transactions: [] };
    }
    agentMap[agent].count++;
    agentMap[agent].commission += parseFloat(t.commission || 0);
    agentMap[agent].propValue  += parseFloat(p && p.price ? p.price : 0);
    if (t.type === 'sale') agentMap[agent].saleCount++;
    else agentMap[agent].rentCount++;
    agentMap[agent].transactions.push({
      date: t.date, type: t.type,
      propTitle: p ? p.title : '—',
      propPrice: p ? p.price : 0,
      clientName: c ? c.name : '—',
      commission: t.commission
    });
  });
  // Include all registered advisors even if no transactions
  getAdvisors().forEach(function(adv) {
    if (!agentMap[adv.name]) {
      agentMap[adv.name] = { name: adv.name, count: 0, commission: 0, saleCount: 0, rentCount: 0, propValue: 0, transactions: [] };
    }
  });
  return Object.values(agentMap).sort(function(a,b){ return b.commission - a.commission; });
}

// ── buildPerfHTML: premium chart redesign ──
function buildPerfHTML(agents, containerId) {
  if (!agents.length) {
    return '<div class="empty-state" style="padding:60px 0"><div class="empty-icon">📊</div><div class="empty-text">Bu dönemde işlem kaydı bulunamadı.</div></div>';
  }

  var maxComm  = agents[0].commission || 1;
  var maxCount = Math.max.apply(null, agents.map(function(a){ return a.count; })) || 1;
  var totalComm = agents.reduce(function(s,a){ return s + a.commission; }, 0) || 1;

  // Per-agent palette
  var palette = [
    { bar: 'linear-gradient(180deg,#e8c96a,#a07028)', ring: '#c9a84c', base: 'rgba(201,168,76,0.18)', text: '#c9a84c', podiumBg: 'linear-gradient(180deg,#c9a84c,#7a5a20)', rankBg: 'var(--gold-dim)' },
    { bar: 'linear-gradient(180deg,#d0d0d0,#707070)', ring: '#aaa',    base: 'rgba(160,160,160,0.12)', text: '#bbb', podiumBg: 'linear-gradient(180deg,#aaa,#555)', rankBg: 'rgba(160,160,160,0.12)' },
    { bar: 'linear-gradient(180deg,#f5c870,#a06020)', ring: '#e0a84a', base: 'rgba(224,168,74,0.15)',  text: '#e0a84a', podiumBg: 'linear-gradient(180deg,#e0a84a,#8a5010)', rankBg: 'var(--amber-dim)' },
    { bar: 'linear-gradient(180deg,#82adff,#2a5ab0)', ring: '#5b8dee', base: 'rgba(91,141,238,0.13)',  text: '#5b8dee', podiumBg: 'linear-gradient(180deg,#5b8dee,#1a3a8e)', rankBg: 'var(--blue-dim)' },
    { bar: 'linear-gradient(180deg,#c09af0,#6030a0)', ring: '#9b6fd4', base: 'rgba(155,111,212,0.13)', text: '#9b6fd4', podiumBg: 'linear-gradient(180deg,#9b6fd4,#4a1a80)', rankBg: 'var(--purple-dim)' },
    { bar: 'linear-gradient(180deg,#72d4a6,#208050)', ring: '#4caf82', base: 'rgba(76,175,130,0.13)',  text: '#4caf82', podiumBg: 'linear-gradient(180deg,#4caf82,#106030)', rankBg: 'var(--green-dim)' }
  ];
  var rankEmoji = ['🏆','🥈','🥉'];
  var rankNums  = ['1ST','2ND','3RD'];

  // ─────────────────────────────────────────────
  // 1. PODIUM
  // ─────────────────────────────────────────────
  var MAX_BAR_H = 140;
  var podiumOrder = agents.length >= 3
    ? [agents[1], agents[0], agents[2]] // 2nd left, 1st center, 3rd right
    : agents.slice(0, 3);
  var podiumOrderIdx = agents.length >= 3 ? [1, 0, 2] : agents.map(function(_,i){ return i; });

  var podiumHTML = '<div class="perf-podium-wrap">' +
    podiumOrder.map(function(a, pi) {
      if (!a) return '';
      var realIdx = podiumOrderIdx[pi];
      var pal = palette[realIdx % palette.length];
      var h = Math.max(24, Math.round((a.commission / maxComm) * MAX_BAR_H));
      // center is tallest: bump center height
      if (pi === 1) h = MAX_BAR_H;
      var initial = a.name.charAt(0).toUpperCase();
      return '<div class="perf-podium-slot" onclick="document.getElementById(\'' + containerId + '-sec-' + realIdx + '\')&&document.getElementById(\'' + containerId + '-sec-' + realIdx + '\').scrollIntoView({behavior:\'smooth\',block:\'start\'})">' +
        '<div class="perf-podium-badge" style="background:' + pal.rankBg + ';border-color:' + pal.ring + ';color:' + pal.text + '">' + initial + '</div>' +
        '<div class="perf-podium-name">' + a.name + '</div>' +
        '<div class="perf-podium-comm" style="color:' + pal.text + '">' + fmtCurrency(a.commission) + '</div>' +
        '<div class="perf-podium-bar" id="' + containerId + '-pod-' + realIdx + '" style="background:' + pal.bar + ';height:0px"></div>' +
        '<div class="perf-podium-base" style="background:' + pal.base + ';color:' + pal.text + '">' + (rankEmoji[realIdx]||'') + ' ' + (rankNums[realIdx]||('#'+(realIdx+1))) + '</div>' +
      '</div>';
    }).join('') + '</div>';

  // ─────────────────────────────────────────────
  // 2. SVG COLUMN CHART (commission)
  // ─────────────────────────────────────────────
  var svgW = 100, svgH = 120, barW = Math.min(48, Math.floor((svgW * 0.8) / Math.max(agents.length, 1)));
  var gap  = agents.length > 1 ? (svgW * 0.8 - barW * agents.length) / (agents.length - 1) : 0;
  var startX = (svgW - (barW * agents.length + gap * (agents.length - 1))) / 2;
  var chartBars = agents.map(function(a, i) {
    var bh = Math.max(2, Math.round((a.commission / maxComm) * (svgH - 22)));
    var x  = startX + i * (barW + gap);
    var y  = svgH - 16 - bh;
    var pal = palette[i % palette.length];
    var gradId = containerId + '-grad-' + i;
    return '<defs><linearGradient id="' + gradId + '" x1="0" y1="0" x2="0" y2="1">' +
      '<stop offset="0%" stop-color="' + pal.ring + '" stop-opacity="1"/>' +
      '<stop offset="100%" stop-color="' + pal.ring + '" stop-opacity="0.3"/>' +
    '</linearGradient></defs>' +
    '<rect x="' + x + '" y="' + (svgH - 16) + '" width="' + barW + '" height="0" rx="3" fill="url(#' + gradId + ')" id="' + containerId + '-sv-' + i + '">' +
      '<animate attributeName="height" from="0" to="' + bh + '" dur="0.9s" begin="' + (i*0.1) + 's" fill="freeze" calcMode="spline" keySplines="0.4 0 0.2 1"/>' +
      '<animate attributeName="y" from="' + (svgH-16) + '" to="' + y + '" dur="0.9s" begin="' + (i*0.1) + 's" fill="freeze" calcMode="spline" keySplines="0.4 0 0.2 1"/>' +
    '</rect>';
  }).join('');

  // Gridlines
  var gridLines = [0.25, 0.5, 0.75, 1].map(function(f) {
    var gy = svgH - 16 - Math.round(f * (svgH - 22));
    return '<line x1="0" y1="' + gy + '" x2="' + svgW + '" y2="' + gy + '" stroke="rgba(255,255,255,0.04)" stroke-width="0.5"/>';
  }).join('');

  var svgChart = '<div class="perf-chart-section">' +
    '<div class="perf-chart-title">KOMISYON DAĞILIMI</div>' +
    '<svg viewBox="0 0 ' + svgW + ' ' + svgH + '" style="width:100%;height:160px;overflow:visible" preserveAspectRatio="xMidYMid meet">' +
      gridLines + chartBars +
      // X axis labels
      agents.map(function(a, i) {
        var x = startX + i * (barW + gap) + barW / 2;
        return '<text x="' + x + '" y="' + (svgH - 3) + '" text-anchor="middle" font-size="5" fill="rgba(255,255,255,0.35)" font-family="DM Sans">' +
          a.name.split(' ')[0].substring(0,8) + '</text>';
      }).join('') +
    '</svg>' +
  '</div>';

  // ─────────────────────────────────────────────
  // 3. RADIAL RING CARDS
  // ─────────────────────────────────────────────
  var uid1 = containerId + 'hc' + Date.now();
  var uid2 = containerId + 'hn' + Date.now();

  function svgRing(pct, color, size, strokeW) {
    size  = size  || 72;
    strokeW = strokeW || 7;
    var r = (size / 2) - strokeW;
    var circ = 2 * Math.PI * r;
    var dash = circ * Math.min(pct, 1);
    return '<svg width="' + size + '" height="' + size + '" viewBox="0 0 ' + size + ' ' + size + '">' +
      '<circle cx="' + size/2 + '" cy="' + size/2 + '" r="' + r + '" fill="none" stroke="rgba(255,255,255,0.05)" stroke-width="' + strokeW + '"/>' +
      '<circle cx="' + size/2 + '" cy="' + size/2 + '" r="' + r + '" fill="none" stroke="' + color + '" stroke-width="' + strokeW + '" stroke-dasharray="' + dash + ' ' + circ + '" stroke-linecap="round" transform="rotate(-90 ' + size/2 + ' ' + size/2 + ')" style="filter:drop-shadow(0 0 4px ' + color + ')"/>' +
    '</svg>';
  }

  var ringsHTML = '<div class="perf-rings-row">' +
    agents.map(function(a, i) {
      var pal = palette[i % palette.length];
      var pct = a.commission / totalComm;
      var ring = svgRing(pct, pal.ring, 72, 7);
      return '<div class="perf-ring-card" onclick="document.getElementById(\'' + containerId + '-sec-' + i + '\')&&document.getElementById(\'' + containerId + '-sec-' + i + '\').scrollIntoView({behavior:\'smooth\',block:\'start\'})">' +
        '<div style="position:relative;display:flex;align-items:center;justify-content:center">' +
          ring +
          '<div style="position:absolute;inset:0;display:flex;flex-direction:column;align-items:center;justify-content:center">' +
            '<div style="font-size:13px;font-weight:800;color:' + pal.text + ';font-family:var(--font-serif)">' + Math.round(pct * 100) + '%</div>' +
          '</div>' +
        '</div>' +
        '<div style="font-size:12px;font-weight:700;color:var(--text);text-align:center;max-width:120px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">' + a.name + '</div>' +
        '<div style="font-size:11px;color:var(--text3);text-align:center">' + fmtCurrency(a.commission) + '</div>' +
        '<div style="font-size:10px;color:var(--text3);text-align:center">' + a.count + ' işlem</div>' +
      '</div>';
    }).join('') + '</div>';

  // ─────────────────────────────────────────────
  // 4. HORIZONTAL BARS (commission + count)
  // ─────────────────────────────────────────────
  var commBarsHTML = '<div class="perf-hbar-section">' +
    '<div class="perf-hbar-title">KOMİSYON SIRALAMASI</div>' +
    agents.map(function(a, i) {
      var pal = palette[i % palette.length];
      var w = Math.max(3, Math.round(a.commission / maxComm * 100));
      return '<div class="perf-hbar-row">' +
        '<div class="perf-hbar-label">' + (rankEmoji[i]||'·') + ' ' + a.name + '</div>' +
        '<div class="perf-hbar-track"><div class="perf-hbar-fill" id="' + uid1 + '-' + i + '" style="background:' + pal.podiumBg + ';width:0%"></div></div>' +
        '<div class="perf-hbar-val" style="color:' + pal.text + '">' + fmtCurrency(a.commission) + '</div>' +
      '</div>';
    }).join('') + '</div>';

  var countBarsHTML = '<div class="perf-hbar-section">' +
    '<div class="perf-hbar-title">İŞLEM ADEDİ</div>' +
    agents.map(function(a, i) {
      var pal = palette[i % palette.length];
      var w = Math.max(3, Math.round(a.count / maxCount * 100));
      return '<div class="perf-hbar-row">' +
        '<div class="perf-hbar-label">' + (rankEmoji[i]||'·') + ' ' + a.name + '</div>' +
        '<div class="perf-hbar-track"><div class="perf-hbar-fill" id="' + uid2 + '-' + i + '" style="background:' + pal.podiumBg + ';width:0%"></div></div>' +
        '<div class="perf-hbar-val" style="color:' + pal.text + '">' + a.count + ' işlem</div>' +
      '</div>';
    }).join('') + '</div>';

  // ─────────────────────────────────────────────
  // 5. DETAIL TABLES
  // ─────────────────────────────────────────────
  var detailsHTML = agents.map(function(a, i) {
    var pal = palette[i % palette.length];
    var txRows = a.transactions.slice().sort(function(x,y){ return new Date(y.date)-new Date(x.date); }).map(function(t) {
      return '<tr>' +
        '<td>' + (t.date||'—') + '</td>' +
        '<td>' + (t.type==='sale'?'<span class="badge badge-gold">Satış</span>':'<span class="badge badge-blue">Kiralık</span>') + '</td>' +
        '<td style="max-width:180px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis">' + t.propTitle + '</td>' +
        '<td style="color:var(--gold);font-weight:600">' + fmtCurrency(t.propPrice) + '</td>' +
        '<td>' + t.clientName + '</td>' +
        '<td style="color:var(--green);font-weight:700">' + fmtCurrency(t.commission) + '</td>' +
      '</tr>';
    }).join('');
    return '<div class="perf-agent-section" id="' + containerId + '-sec-' + i + '">' +
      '<div class="perf-agent-section-header">' +
        '<div class="perf-agent-section-name">' +
          '<span style="font-size:18px">' + (rankEmoji[i]||'👤') + '</span>' +
          '<span style="color:' + pal.text + '">' + a.name + '</span>' +
        '</div>' +
        '<div class="perf-agent-section-summary">' +
          '<span style="color:var(--green)">' + fmtCurrency(a.commission) + '</span>' +
          '<span>' + a.count + ' işlem</span>' +
          '<span>' + fmtCurrency(a.propValue) + ' ilan değeri</span>' +
        '</div>' +
      '</div>' +
      (txRows
        ? '<div style="overflow-x:auto"><table class="perf-detail-table"><thead><tr><th>Tarih</th><th>Tip</th><th>İlan</th><th>İlan Fiyatı</th><th>Müşteri</th><th>Komisyon</th></tr></thead><tbody>' + txRows + '</tbody></table></div>'
        : '<div style="color:var(--text3);font-size:13px;padding:8px 0">Bu dönemde işlem yok.</div>') +
    '</div>';
  }).join('');

  // ─────────────────────────────────────────────
  // 6. ANIMATION SCRIPT
  // ─────────────────────────────────────────────
  var animTargets = agents.map(function(a, i) {
    var h = (i === 0) ? MAX_BAR_H : Math.max(24, Math.round((a.commission / maxComm) * MAX_BAR_H));
    // podium order: [1,0,2] so center slot is always agent[0]
    return {
      podId: containerId + '-pod-' + i,
      podH:  h,
      cId: uid1 + '-' + i,
      cW:  Math.max(3, Math.round(a.commission / maxComm * 100)),
      nId: uid2 + '-' + i,
      nW:  Math.max(3, Math.round(a.count / maxCount * 100))
    };
  });

  var anim = '<scr' + 'ipt>(function(){' +
    'var t=' + JSON.stringify(animTargets) + ';' +
    'setTimeout(function(){t.forEach(function(x){' +
      'var p=document.getElementById(x.podId);if(p)p.style.height=x.podH+"px";' +
      'var c=document.getElementById(x.cId);if(c)c.style.width=x.cW+"%%";' +
      'var n=document.getElementById(x.nId);if(n)n.style.width=x.nW+"%%";' +
    '});},80);' +
  '})();<\/scr' + 'ipt>';

  return podiumHTML + svgChart + ringsHTML + commBarsHTML + countBarsHTML + detailsHTML + anim;
}

// ── Modal renderer (legacy, now just opens page) ──
function renderPerfChart() {
  var content = document.getElementById('perfChartContent');
  if (!content) return;
  content.innerHTML = buildPerfHTML(buildAgentStats(getPerfDateRange()), 'modal');
}

// ── Full page renderer ──
function renderPerformancePage() {
  var content = document.getElementById('perfPageContent');
  if (!content) return;
  content.innerHTML = buildPerfHTML(buildAgentStats(getPerfPageDateRange()), 'page');
}

function scrollToPerfAgent(name) {
  var id = 'page-agent-' + name.replace(/[^a-zA-Z0-9]/g,'-');
  var el = document.getElementById(id);
  if (el) el.scrollIntoView({ behavior: 'smooth', block: 'start' });
}


// ── Danışmanlar (Advisors) — standalone list ──
function getAdvisors() {
  try { return JSON.parse(localStorage.getItem('ef_advisors') || '[]'); }
  catch { return []; }
}
function saveAdvisors(advisors) {
  localStorage.setItem('ef_advisors', JSON.stringify(advisors));
}

function openAdvisorsPanel() {
  closeUserMenu();
  document.querySelector('.modal')?.classList.add('modal-wide');
  openModal('👨‍💼 Danışman Listesi', '<div id="advisorsPanelBody"></div>');
  renderAdvisorsPanel();
}

function renderAdvisorsPanel() {
  const body = document.getElementById('advisorsPanelBody');
  if (!body) return;
  const advisors = getAdvisors();
  const cu = getCurrentUser();
  const isAdmin = cu && cu.role === 'admin';

  const rows = advisors.length
    ? advisors.map((a,i) => `<div class="admin-user-row">
        <div class="admin-user-avatar" style="background:var(--blue-dim);color:var(--blue)">${a.name.charAt(0).toUpperCase()}</div>
        <div style="flex:1;min-width:0">
          <div style="font-size:13px;font-weight:600;color:var(--text)">${a.name}</div>
          ${a.phone ? `<div style="font-size:11px;color:var(--text3);display:flex;align-items:center;gap:6px">${a.phone}${waBtn(a.phone)}</div>` : ''}
          ${a.email ? `<div style="font-size:11px;color:var(--text3)">${a.email}</div>` : ''}
          ${a.birthday ? `<div style="font-size:11px;color:var(--text3)">🎂 ${formatDisplayDate(a.birthday)}${getDaysUntilNextBirthday(a.birthday) === 0 ? ' · Bugün' : ''}</div>` : ''}
        </div>
        ${isAdmin ? `<div style="display:flex;gap:6px">
          <button type="button" class="btn-sm" style="background:var(--red-dim);color:var(--red)" onclick="deleteAdvisor(${i})">✕</button>
        </div>` : ''}
      </div>`).join('')
    : '<div style="color:var(--text3);font-size:13px;padding:8px 0">Henüz danışman eklenmemiş.</div>';

  body.innerHTML = `<div style="margin-bottom:20px">${rows}</div>` +
    (isAdmin ? `<div style="border-top:1px solid var(--border);padding-top:16px">
      <div style="font-size:13px;font-weight:600;color:var(--text);margin-bottom:12px">➕ Yeni Danışman Ekle</div>
      <div class="form-grid">
        <div class="form-group"><label>Ad Soyad *</label><input id="adv_name" placeholder="Danışman adı"></div>
        <div class="form-group"><label>Telefon</label><input id="adv_phone" placeholder="05xx xxx xx xx"></div>
        <div class="form-group"><label>Doğum Tarihi</label><input id="adv_birthday" type="date"></div>
        <div class="form-group full"><label>E-posta</label><input id="adv_email" placeholder="ornek@email.com"></div>
      </div>
      <div class="form-actions">
        <button type="button" class="btn-secondary" onclick="closeModal()">Kapat</button>
        <button type="button" class="btn-primary" onclick="addAdvisor()">Danışman Ekle</button>
      </div>
    </div>` : '<div class="form-actions"><button type="button" class="btn-secondary" onclick="closeModal()">Kapat</button></div>');
}

function addAdvisor() {
  const name = document.getElementById('adv_name').value.trim();
  if (!name) { toast('Ad alanı zorunludur', 'error'); return; }
  const advisors = getAdvisors();
  advisors.push({
    id: DB.genId(), name,
    phone: document.getElementById('adv_phone').value.trim(),
    birthday: document.getElementById('adv_birthday').value.trim(),
    email: document.getElementById('adv_email').value.trim(),
    createdAt: Date.now()
  });
  saveAdvisors(advisors);
  updateAlertsBadge();
  toast('Danışman eklendi: ' + name, 'success');
  renderAdvisorsPanel();
}

function deleteAdvisor(idx) {
  if (!confirm('Bu danışmanı silmek istediğinizden emin misiniz?')) return;
  const advisors = getAdvisors();
  advisors.splice(idx, 1);
  saveAdvisors(advisors);
  updateAlertsBadge();
  renderAdvisorsPanel();
  toast('Danışman silindi.', 'info');
}

// ============================================================
// ============ FSBO ARAMA DEFTERİ ============================

var FSBO_BLOCKS = ['','A1','A2','A3','A4','B1','B2','B3','B4','G1','G2','GD1','GD2','GD3','ara-blok','is-hani','carsi'];

function getFSBOLogs() {
  try { return JSON.parse(localStorage.getItem('ef_fsbo_logs') || '[]'); }
  catch(e) { return []; }
}
function saveFSBOLogs(logs) {
  localStorage.setItem('ef_fsbo_logs', JSON.stringify(logs));
}

function fsboFindByAddress(block, door) {
  var results = [];
  var bl = (block||'').toLowerCase();
  var dr = (door||'').toString().trim().toLowerCase();
  if (!bl && !dr) return results;
  (DB.getFiltered('owners')||[]).forEach(function(o) {
    var oB = (o.block||o.type||'').toLowerCase();
    var oD = (o.doorNo||o.doorNumber||o.door||'').toString().toLowerCase();
    if ((!bl||oB===bl) && (!dr||oD===dr)) {
      var phones = [];
      if (o.ownerPhones && o.ownerPhones.length) {
        o.ownerPhones.filter(function(p){return p.number;}).forEach(function(p){ phones.push({label:p.label||'',number:p.number}); });
      } else if (o.phone) { phones.push({label:'',number:o.phone}); }
      results.push({ src:'owner', name:o.name||'', block:o.block||o.type||'', door:o.doorNo||o.doorNumber||'', address:o.address||'', phones:phones });
    }
  });
  (DB.getFiltered('properties')||[]).forEach(function(p) {
    var pB = (p.type||'').toLowerCase();
    var pD = (p.doorNumber||'').toString().toLowerCase();
    if ((!bl||pB===bl) && (!dr||pD===dr)) {
      var phones = [];
      if (p.ownerPhones && p.ownerPhones.length) {
        p.ownerPhones.filter(function(x){return x.number;}).forEach(function(x){ phones.push({label:x.label||'',number:x.number}); });
      } else if (p.ownerPhone) { phones.push({label:'',number:p.ownerPhone}); }
      if (p.ownerName) results.push({ src:'property', name:p.ownerName, block:p.type||'', door:p.doorNumber||'', address:p.location||'', propTitle:p.title, phones:phones });
    }
  });
  return results;
}

function fsboFindByName(q) {
  var results = [];
  var ql = (q||'').toLowerCase();
  if (!ql) return results;
  (DB.getFiltered('owners')||[]).forEach(function(o) {
    var phones = [];
    if (o.ownerPhones && o.ownerPhones.length) {
      o.ownerPhones.filter(function(p){return p.number;}).forEach(function(p){ phones.push({label:p.label||'',number:p.number}); });
    } else if (o.phone) { phones.push({label:'',number:o.phone}); }
    var allText = (o.name||'')+' '+phones.map(function(p){return p.number;}).join(' ');
    if (allText.toLowerCase().includes(ql))
      results.push({ src:'owner', name:o.name||'', block:o.block||o.type||'', door:o.doorNumber||'', address:o.address||'', phones:phones });
  });
  (DB.getFiltered('properties')||[]).forEach(function(p) {
    var phones = [];
    if (p.ownerPhones && p.ownerPhones.length) {
      p.ownerPhones.filter(function(x){return x.number;}).forEach(function(x){ phones.push({label:x.label||'',number:x.number}); });
    } else if (p.ownerPhone) { phones.push({label:'',number:p.ownerPhone}); }
    var allText = (p.ownerName||'')+' '+phones.map(function(p){return p.number;}).join(' ');
    if (allText.toLowerCase().includes(ql) && p.ownerName)
      results.push({ src:'property', name:p.ownerName, block:p.type||'', door:p.doorNumber||'', address:p.location||'', propTitle:p.title, phones:phones });
  });
  (DB.getFiltered('clients')||[]).forEach(function(c) {
    var allText = (c.name||'')+' '+(c.phone||'');
    if (allText.toLowerCase().includes(ql))
      results.push({ src:'client', name:c.name||'', block:'', door:'', address:c.location||'', phones: c.phone ? [{label:'',number:c.phone}] : [] });
  });
  return results;
}

function fsboLookup() {
  var block = document.getElementById('fsboBlockSearch') ? document.getElementById('fsboBlockSearch').value : '';
  var door  = document.getElementById('fsboDoorSearch')  ? document.getElementById('fsboDoorSearch').value.trim()  : '';
  var name  = document.getElementById('fsboNameSearch')  ? document.getElementById('fsboNameSearch').value.trim()  : '';
  var resultEl = document.getElementById('fsboLookupResult');
  if (!resultEl) return;
  if (!block && !door && !name) { resultEl.innerHTML = ''; return; }
  var results = (block||door) ? fsboFindByAddress(block, door) : fsboFindByName(name);
  if (!results.length) {
    resultEl.innerHTML = '<div style="padding:14px;text-align:center;color:var(--text3);font-size:13px;background:var(--surface2);border-radius:8px">Sistemde kayitli kisi bulunamadi. Manuel kayit acabilirsiniz.</div>';
    return;
  }
  var srcLabels = { owner:'Mulk Sahibi', property:'Ilan Sahibi', client:'Musteri' };
  var srcIcons  = { owner:'👤', property:'🏠', client:'👥' };
  resultEl.innerHTML = '<div style="margin-bottom:8px;font-size:11px;font-weight:700;color:var(--text3);text-transform:uppercase;letter-spacing:1px">'+results.length+' kisi bulundu</div>'+
    '<div style="display:flex;flex-direction:column;gap:8px">'+
    results.map(function(r) {
      var phonesHtml = r.phones.length
        ? r.phones.map(function(p) {
            var safeN = p.number.replace(/'/g,"\\'");
            var safeName = r.name.replace(/'/g,"\\'");
            var safeBlock = r.block.replace(/'/g,"\\'");
            var safeDoor = r.door.replace(/'/g,"\\'");
            var safeAddr = (r.address||'').replace(/'/g,"\\'");
            return '<div style="display:flex;align-items:center;gap:6px;margin-top:4px">'+
              (p.label ? '<span style="font-size:10px;color:var(--text3);min-width:40px">'+p.label+'</span>' : '')+
              '<span style="font-size:14px;font-weight:700;color:var(--gold)">'+p.number+'</span>'+
              waBtn(p.number)+
              '<button type="button" class="btn-sm btn-sm-gold" style="font-size:10px" onclick="fsboOpenFromResult(\''+safeName+'\',\''+safeN+'\',\''+safeBlock+'\',\''+safeDoor+'\',\''+safeAddr+'\')">Kayit Ac</button>'+
            '</div>';
          }).join('')
        : '<span style="color:var(--text3);font-size:12px">Tel yok</span>';
      return '<div style="background:var(--surface2);border:1px solid var(--border);border-radius:10px;padding:14px;display:flex;gap:10px;align-items:flex-start">'+
        '<div style="width:34px;height:34px;border-radius:8px;background:var(--gold-dim);display:flex;align-items:center;justify-content:center;font-size:17px;flex-shrink:0">'+(srcIcons[r.src]||'👤')+'</div>'+
        '<div style="flex:1;min-width:0">'+
          '<div style="display:flex;align-items:center;gap:6px;flex-wrap:wrap">'+
            '<span style="font-size:13px;font-weight:700;color:var(--text)">'+r.name+'</span>'+
            '<span style="font-size:10px;background:var(--surface3);color:var(--text3);padding:1px 6px;border-radius:6px">'+(srcLabels[r.src]||'')+'</span>'+
            (r.block ? '<span style="font-size:10px;background:var(--blue-dim);color:var(--blue);padding:1px 6px;border-radius:6px">Blok: '+r.block+'</span>' : '')+
            (r.door  ? '<span style="font-size:10px;background:var(--purple-dim);color:var(--purple);padding:1px 6px;border-radius:6px">No: '+r.door+'</span>' : '')+
          '</div>'+
          (r.propTitle ? '<div style="font-size:11px;color:var(--text3);margin-top:2px">Ilan: '+r.propTitle+'</div>' : '')+
          phonesHtml+
        '</div>'+
      '</div>';
    }).join('')+'</div>';
}

function fsboOpenFromResult(name, phone, block, door, address) {
  openFSBOModal(null, { personName:name, phone:phone, block:block, door:door, address:address||'' });
}
function openFSBOPanel() { navigate('fsbo'); }
function renderFSBOPage() { renderFSBOLogs(''); }
function openFSBONewCall() { openFSBOModal(null, {}); }
function openFSBONewCallPrefilled(name, phone, block, door) { openFSBOModal(null, { personName:name, phone:phone, block:block, door:door }); }

function fsboRefreshDoorList() {
  var sel = document.getElementById('fsbo_block');
  var man = document.getElementById('fsbo_block_manual');
  var block = (man && man.value.trim()) ? man.value.trim() : (sel ? sel.value : '');
  var doorSel = document.getElementById('fsbo_door_select');
  var doorMan = document.getElementById('fsbo_door_manual');
  if (!doorSel) return;
  var curDoor = (doorMan && doorMan.value.trim()) ? doorMan.value.trim() : doorSel.value;
  doorSel.innerHTML = fsboBuildDoorOpts(block, curDoor);
}

function fsboBuildDoorOpts(block, selectedDoor) {
  var opts = '<option value="">— Sec —</option>';
  for (var i = 1; i <= 100; i++) {
    var val = String(i);
    opts += '<option value="'+val+'"'+(selectedDoor===val?' selected':'')+'>'+val+'</option>';
  }
  return opts;
}

function openFSBOModal(existingId, prefill) {
  var log = existingId ? (getFSBOLogs().find(function(l){return l.id===existingId;}) || {}) : {};
  prefill = prefill || {};
  var name    = log.personName || prefill.personName || '';
  var phone   = log.phone      || prefill.phone      || '';
  var block   = log.block      || prefill.block      || '';
  var door    = log.door       || prefill.door       || '';
  var address = log.address    || prefill.address    || '';
  var calls   = (log.calls && log.calls.length) ? log.calls : [{ date: new Date().toISOString().slice(0,10), outcome:'', notes:'' }];
  window._fsboCalls = calls.map(function(c){ return Object.assign({},c); });

  var blockOpts = FSBO_BLOCKS.map(function(b) {
    return '<option value="'+b+'"'+(b===block?' selected':'')+'>'+(b||'— Listeden Sec —')+'</option>';
  }).join('');

  document.querySelector('.modal')?.classList.add('modal-wide');
  openModal(existingId ? 'Arama Kaydini Duzenle' : 'Yeni Arama Kaydi',
    '<div style="margin-bottom:18px">'+
      '<div style="font-size:12px;font-weight:700;color:var(--text2);text-transform:uppercase;letter-spacing:1px;margin-bottom:12px">Kisi Bilgileri</div>'+
      '<div class="form-grid">'+
        '<div class="form-group"><label>Ad Soyad *</label>'+
          '<input id="fsbo_name" value="'+name.replace(/"/g,'&quot;')+'" placeholder="Ad Soyad" oninput="this.dataset.autoFilled=\'0\'"></div>'+
        '<div class="form-group"><label>Telefon</label>'+
          '<input id="fsbo_phone" value="'+phone.replace(/"/g,'&quot;')+'" placeholder="05xx xxx xx xx" oninput="this.dataset.autoFilled=\'0\'"></div>'+
        '<div class="form-group"><label>Blok (listeden veya manuel)</label>'+
          '<div style="display:flex;gap:6px">'+
            '<select id="fsbo_block" onchange="document.getElementById(\'fsbo_block_manual\').value=\'\';fsboRefreshDoorList();fsboAutoFill()" style="flex:1">'+blockOpts+'</select>'+
            '<input id="fsbo_block_manual" placeholder="Manuel gir" style="width:90px;flex-shrink:0" oninput="if(this.value){document.getElementById(\'fsbo_block\').value=\'\';}fsboRefreshDoorList();fsboAutoFill()">'+
          '</div></div>'+
        '<div class="form-group"><label>Kapi No</label>'+
          '<div style="display:flex;gap:6px">'+
            '<select id="fsbo_door_select" onchange="document.getElementById(\'fsbo_door_manual\').value=\'\';fsboAutoFill()" style="flex:1">'+
              fsboBuildDoorOpts(block, door)+
            '</select>'+
            '<input id="fsbo_door_manual" value="'+(door&&isNaN(parseInt(door,10))?door.replace(/\"/g,'&quot;'):'')+'" placeholder="Manuel gir" style="width:90px;flex-shrink:0" oninput="if(this.value){document.getElementById(\'fsbo_door_select\').value=\'\';} fsboAutoFill()">'+
          '</div></div>'+
        '<div class="form-group full"><label>Acik Adres (sokak, mahalle, ilce…)</label>'+
          '<input id="fsbo_address" value="'+address.replace(/"/g,'&quot;')+'" placeholder="Tam adres bilgisi…"></div>'+
      '</div>'+
      '<div id="fsbo_autofill_hint" style="margin-top:6px;font-size:12px"></div>'+
    '</div>'+
    '<div>'+
      '<div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:12px">'+
        '<div style="font-size:12px;font-weight:700;color:var(--text2);text-transform:uppercase;letter-spacing:1px">Gorusmeler</div>'+
        '<button type="button" class="btn-secondary" style="font-size:12px;padding:5px 12px" onclick="fsboAddCall()">+ Gorusme Ekle</button>'+
      '</div>'+
      '<div id="fsbo_calls_container"></div>'+
    '</div>'+
    '<div class="form-actions">'+
      '<button type="button" class="btn-secondary" onclick="closeModal()">Iptal</button>'+
      '<button type="button" class="btn-primary" onclick="saveFSBOLog('+(existingId?"'"+existingId+"'":'')+')">'+(existingId?'Guncelle':'Kaydet')+'</button>'+
    '</div>'
  );
  _fsboRenderCalls();
  if (block || door) fsboAutoFill();
}

function fsboAutoFill() {
  var sel = document.getElementById('fsbo_block');
  var man = document.getElementById('fsbo_block_manual');
  var block = (man && man.value.trim()) ? man.value.trim() : (sel ? sel.value : '');
  var doorSel = document.getElementById('fsbo_door_select');
  var doorMan = document.getElementById('fsbo_door_manual');
  var door = (doorMan && doorMan.value.trim()) ? doorMan.value.trim() : (doorSel ? doorSel.value : '');
  var hint  = document.getElementById('fsbo_autofill_hint');
  if (!hint) return;

  if (!block && !door) { hint.innerHTML=''; return; }
  if (block && !door) {
    hint.innerHTML='<span style="color:var(--text3)">Otomatik doldurma icin kapi numarasini da girin.</span>';
    return;
  }

  var found = fsboFindByAddress(block, door);
  var exactMatch = null;
  if (block && door) {
    for (var i=0; i<found.length; i++) {
      if (found[i].block.toLowerCase() === block.toLowerCase() && found[i].door.toString().toLowerCase() === door.toLowerCase()) {
        exactMatch = found[i]; break;
      }
    }
  }

  var nameEl  = document.getElementById('fsbo_name');
  var phoneEl = document.getElementById('fsbo_phone');
  var addrEl  = document.getElementById('fsbo_address');

  if (!exactMatch) {
    hint.innerHTML='<span style="color:var(--text3)">Bu adrese kayitli kisi bulunamadi.</span>';
    if (nameEl  && nameEl.dataset.autoFilled  === '1') { nameEl.value  = ''; nameEl.dataset.autoFilled  = '0'; }
    if (phoneEl && phoneEl.dataset.autoFilled === '1') { phoneEl.value = ''; phoneEl.dataset.autoFilled = '0'; }
    return;
  }

  var r = exactMatch;
  if (nameEl) {
    if (!nameEl.value.trim() || nameEl.dataset.autoFilled === '1') {
      nameEl.value = r.name; nameEl.dataset.autoFilled = '1';
    }
  }
  if (phoneEl) {
    if ((!phoneEl.value.trim() || phoneEl.dataset.autoFilled === '1') && r.phones.length) {
      phoneEl.value = r.phones[0].number; phoneEl.dataset.autoFilled = '1';
    }
  }
  if (addrEl && !addrEl.value.trim() && r.address) addrEl.value = r.address;

  hint.innerHTML = '<span style="color:var(--green)">Sistemde bulundu: <strong>'+r.name+'</strong>'+
    (r.phones.length ? ' &middot; '+r.phones.map(function(p){return p.number;}).join(', ') : '')+
    ' <span style="font-size:11px;color:var(--text3)">(Blok: '+r.block+' Kapi: '+r.door+')</span></span>';
}

function fsboAddCall() {
  if (!window._fsboCalls) window._fsboCalls = [];
  window._fsboCalls.push({ date: new Date().toISOString().slice(0,10), outcome:'', notes:'' });
  _fsboRenderCalls();
}

function fsboRemoveCall(idx) {
  if (!window._fsboCalls || window._fsboCalls.length <= 1) { toast('En az 1 gorusme satiri olmali.','info'); return; }
  window._fsboCalls.splice(idx,1);
  _fsboRenderCalls();
}

function _fsboRenderCalls() {
  var container = document.getElementById('fsbo_calls_container');
  if (!container) return;
  var calls = window._fsboCalls || [];
  var outcomeChoices = [['','— Sonuc —'],['reached','Ulasildi'],['missed','Cevap Yok'],['later','Tekrar Ara'],['offer','Teklif Verildi'],['rejected','Reddedildi']];
  container.innerHTML = calls.map(function(c,i) {
    var outcomeOpts = outcomeChoices.map(function(o){
      return '<option value="'+o[0]+'"'+(o[0]===(c.outcome||'')?' selected':'')+'>'+o[1]+'</option>';
    }).join('');
    return '<div class="fsbo-call-row" id="fsbo_call_row_'+i+'" style="background:var(--surface2);border:1px solid var(--border);border-radius:10px;padding:14px;margin-bottom:10px">'+
      '<div style="display:flex;align-items:center;gap:8px;margin-bottom:10px">'+
        '<span style="font-size:12px;font-weight:700;color:var(--gold);min-width:28px">'+(i+1)+'.</span>'+
        '<div style="display:flex;gap:8px;flex:1;flex-wrap:wrap">'+
          '<div class="form-group" style="flex:1;min-width:150px;margin:0">'+
            '<label style="font-size:11px">Tarih</label>'+
            '<input type="date" id="fsbo_call_date_'+i+'" value="'+(c.date||'')+'" style="width:100%;background:var(--surface3);border:1px solid var(--border2);color:var(--text);border-radius:6px;padding:7px 10px;font-family:inherit;font-size:13px;outline:none">'+
          '</div>'+
          '<div class="form-group" style="flex:1;min-width:160px;margin:0">'+
            '<label style="font-size:11px">Sonuc</label>'+
            '<select id="fsbo_call_outcome_'+i+'" style="width:100%;background:var(--surface3);border:1px solid var(--border2);color:var(--text);border-radius:6px;padding:7px 10px;font-family:inherit;font-size:13px;outline:none;appearance:none">'+outcomeOpts+'</select>'+
          '</div>'+
          '<button type="button" onclick="fsboRemoveCall('+i+')" style="background:var(--red-dim);color:var(--red);border:none;border-radius:6px;padding:6px 10px;cursor:pointer;font-size:13px;align-self:flex-end">✕</button>'+
        '</div>'+
      '</div>'+
      '<div class="form-group" style="margin:0">'+
        '<label style="font-size:11px">Gorusme Notu</label>'+
        '<textarea id="fsbo_call_notes_'+i+'" placeholder="Konusulanlar, teklifler, kararlar…" style="width:100%;min-height:80px;background:var(--surface3);border:1px solid var(--border2);color:var(--text);border-radius:6px;padding:8px 12px;font-family:inherit;font-size:13px;resize:vertical;outline:none;line-height:1.5">'+(c.notes||'').replace(/</g,'&lt;')+'</textarea>'+
      '</div>'+
    '</div>';
  }).join('');
}

function saveFSBOLog(existingId) {
  var nameEl   = document.getElementById('fsbo_name');
  var phoneEl  = document.getElementById('fsbo_phone');
  var blockSel = document.getElementById('fsbo_block');
  var blockMan = document.getElementById('fsbo_block_manual');
  var doorSel  = document.getElementById('fsbo_door_select');
  var doorMan  = document.getElementById('fsbo_door_manual');
  var addrEl   = document.getElementById('fsbo_address');
  var name    = nameEl  ? nameEl.value.trim()  : '';
  var phone   = phoneEl ? phoneEl.value.trim() : '';
  var block   = (blockMan && blockMan.value.trim()) ? blockMan.value.trim() : (blockSel ? blockSel.value : '');
  var door    = (doorMan && doorMan.value.trim()) ? doorMan.value.trim() : (doorSel ? doorSel.value : '');
  var address = addrEl  ? addrEl.value.trim()  : '';
  if (!name) { toast('Kisi adi zorunludur', 'error'); return; }
  var calls = [];
  var rows = document.querySelectorAll('.fsbo-call-row');
  rows.forEach(function(row, i) {
    var d  = document.getElementById('fsbo_call_date_'+i);
    var o  = document.getElementById('fsbo_call_outcome_'+i);
    var nt = document.getElementById('fsbo_call_notes_'+i);
    calls.push({ date: d?d.value:'', outcome: o?o.value:'', notes: nt?nt.value.trim():'' });
  });
  var logs = getFSBOLogs();
  var existing = existingId ? logs.find(function(l){return l.id===existingId;}) : null;
  var rec = {
    id: existingId || DB.genId(),
    personName: name, phone: phone, block: block, door: door, address: address, calls: calls,
    createdAt: existing ? (existing.createdAt||Date.now()) : Date.now(),
    updatedAt: Date.now()
  };
  var idx = logs.findIndex(function(l){return l.id===existingId;});
  if (idx > -1) logs[idx] = rec; else logs.push(rec);
  saveFSBOLogs(logs);
  window._fsboCalls = [];
  closeModal();
  if (currentPage === 'fsbo') renderFSBOLogs('');
  toast(existingId ? 'Arama kaydi guncellendi.' : 'Arama kaydi eklendi.', 'success');
}

function renderFSBOLogs(filter) {
  var container = document.getElementById('fsboLogsContainer');
  if (!container) return;
  var logs = getFSBOLogs();
  var q = (filter||'').toLowerCase();
  var filtered = q ? logs.filter(function(l) {
    var txt = (l.personName||'')+' '+(l.phone||'')+' '+(l.block||'')+' '+(l.door||'')+' '+(l.address||'')+
      ' '+(l.calls||[]).map(function(c){return c.notes||'';}).join(' ');
    return txt.toLowerCase().includes(q);
  }) : logs;
  filtered = filtered.slice().sort(function(a,b){ return (b.createdAt||0)-(a.createdAt||0); });
  if (!filtered.length) {
    container.innerHTML = '<div class="empty-state"><div class="empty-icon">📞</div><div class="empty-text">Henuz arama kaydi yok.</div></div>';
    return;
  }
  var oLabels = { reached:'✅ Ulasildi', missed:'📵 Cevap Yok', later:'🔄 Tekrar Ara', offer:'💬 Teklif', rejected:'❌ Reddedildi' };
  var oColors = { reached:'badge-green', missed:'badge-red', later:'badge-amber', offer:'badge-blue', rejected:'badge-red' };
  container.innerHTML = '<div style="display:flex;flex-direction:column;gap:14px">'+
    filtered.map(function(log) {
      var dt = log.createdAt ? new Date(log.createdAt).toLocaleString('tr-TR',{day:'numeric',month:'short',year:'numeric',hour:'2-digit',minute:'2-digit'}) : '—';
      var calls = log.calls || [];
      var lastCall = calls.length ? calls[calls.length-1] : null;
      var lastBadge = lastCall && lastCall.outcome ? '<span class="badge '+(oColors[lastCall.outcome]||'badge-gray')+'" style="font-size:10px">'+(oLabels[lastCall.outcome]||lastCall.outcome)+'</span>' : '';
      var callsHtml = calls.length ? '<div style="margin-top:12px;display:flex;flex-direction:column;gap:8px">'+
        calls.map(function(c,i) {
          var badge = c.outcome ? '<span class="badge '+(oColors[c.outcome]||'badge-gray')+'" style="font-size:10px">'+(oLabels[c.outcome]||c.outcome)+'</span>' : '';
          return '<div style="background:var(--surface2);border-left:3px solid var(--border2);border-radius:0 8px 8px 0;padding:10px 12px">'+
            '<div style="display:flex;align-items:center;gap:8px;margin-bottom:'+(c.notes?'6px':'0')+'">'+
              '<span style="font-size:11px;font-weight:700;color:var(--gold)">'+(i+1)+'. Gorusme</span>'+
              (c.date ? '<span style="font-size:11px;color:var(--text3)">'+c.date+'</span>' : '')+
              badge+
            '</div>'+
            (c.notes ? '<div style="font-size:12px;color:var(--text2);white-space:pre-wrap;line-height:1.5">'+c.notes.replace(/</g,'&lt;')+'</div>' : '')+
          '</div>';
        }).join('')+'</div>' : '';
      return '<div style="background:var(--surface);border:1px solid var(--border);border-radius:var(--radius);padding:18px">'+
        '<div style="display:flex;align-items:flex-start;gap:12px;flex-wrap:wrap">'+
          '<div style="flex:1;min-width:200px">'+
            '<div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:6px">'+
              '<span style="font-size:14px;font-weight:700;color:var(--text)">'+(log.personName||'Isimsiz')+'</span>'+
              (log.block ? '<span class="badge badge-blue" style="font-size:10px">Blok: '+log.block+'</span>' : '')+
              (log.door  ? '<span class="badge badge-purple" style="font-size:10px">No: '+log.door+'</span>' : '')+
              lastBadge+
              '<span style="font-size:10px;color:var(--text3)">'+calls.length+' gorusme</span>'+
            '</div>'+
            (log.address ? '<div style="font-size:11px;color:var(--text3);margin-bottom:6px">📍 '+log.address.replace(/</g,'&lt;')+'</div>' : '')+
            (log.phone ? '<div style="display:flex;align-items:center;gap:6px;margin-bottom:6px">'+
              '<span style="font-size:13px;color:var(--gold);font-weight:600">'+log.phone+'</span>'+
              waBtn(log.phone)+
            '</div>' : '')+
            callsHtml+
          '</div>'+
          '<div style="display:flex;flex-direction:column;align-items:flex-end;gap:8px;flex-shrink:0">'+
            '<div style="font-size:11px;color:var(--text3)">'+dt+'</div>'+
            '<div style="display:flex;gap:6px">'+
              '<button class="btn-sm btn-sm-gold" onclick="editFSBOLog(\''+log.id+'\')">✏️ Duzenle</button>'+
              '<button class="btn-sm" style="background:var(--red-dim);color:var(--red)" onclick="deleteFSBOLog(\''+log.id+'\')">✕</button>'+
            '</div>'+
          '</div>'+
        '</div>'+
      '</div>';
    }).join('')+'</div>';
}

function editFSBOLog(id) { openFSBOModal(id, {}); }

function deleteFSBOLog(id) {
  if (!confirm('Bu arama kaydini silmek istediginizden emin misiniz?')) return;
  saveFSBOLogs(getFSBOLogs().filter(function(l){return l.id!==id;}));
  if (currentPage === 'fsbo') renderFSBOLogs('');
  toast('Kayit silindi.', 'info');
}

// ============================================================
// ======= SEKME/TARAYICI KAPANMA & CIKIS YEDEKLEME ===========
// ============================================================

// Sekme veya tarayici kapatilirken: otomatik yedek indir + tarayici uyarisi goster
window.addEventListener('beforeunload', function(e) {
  if (!getCurrentUser || !getCurrentUser()) return;
  // Otomatik olarak yedegi indir (kullanici "Sayfada Kal" secerse de dosya iner)
  try { exportFullBackup(); } catch(ex) {}
  var msg = 'EstateFlow verilerinizin yedeği bilgisayarınıza indiriliyor. Sayfadan ayrılmak istediğinize emin misiniz?';
  e.preventDefault();
  e.returnValue = msg;
  return msg;
});

// Oturum kapatirken custom modal ile sor
function showBackupLogoutDialog(onConfirmLogout) {
  // Mevcut modal varsa kapat
  var existing = document.getElementById('backupLogoutOverlay');
  if (existing) existing.remove();

  var overlay = document.createElement('div');
  overlay.id = 'backupLogoutOverlay';
  overlay.style.cssText = 'position:fixed;inset:0;background:rgba(0,0,0,0.75);z-index:99999;display:flex;align-items:center;justify-content:center;backdrop-filter:blur(4px)';

  overlay.innerHTML =
    '<div style="background:var(--surface);border:1px solid var(--border2);border-radius:16px;padding:32px;max-width:420px;width:90%;box-shadow:0 20px 60px rgba(0,0,0,0.7);text-align:center">' +
      '<div style="font-size:36px;margin-bottom:16px">💾</div>' +
      '<div style="font-family:var(--font-serif);font-size:20px;font-weight:700;color:var(--text);margin-bottom:10px">Çıkış Yapmadan Önce</div>' +
      '<div style="font-size:14px;color:var(--text2);line-height:1.6;margin-bottom:28px">Tüm verilerinizin yedeğini bilgisayarınıza indirmek ister misiniz?<br><span style="font-size:12px;color:var(--text3)">Yedek, mülk sahipleri, ilanlar, müşteriler ve tüm kayıtları içerir.</span></div>' +
      '<div style="display:flex;gap:10px;justify-content:center;flex-wrap:wrap">' +
        '<button id="backupLogoutYes" style="background:var(--gold);color:#0f0f0f;border:none;padding:11px 28px;border-radius:10px;font-size:14px;font-weight:700;cursor:pointer;font-family:inherit;display:flex;align-items:center;gap:8px">⬇️ Yedek Al ve Çık</button>' +
        '<button id="backupLogoutNo"  style="background:var(--surface2);color:var(--text);border:1px solid var(--border2);padding:11px 22px;border-radius:10px;font-size:14px;font-weight:600;cursor:pointer;font-family:inherit">Yedeksiz Çık</button>' +
        '<button id="backupLogoutCancel" style="background:transparent;color:var(--text3);border:1px solid var(--border);padding:11px 18px;border-radius:10px;font-size:13px;cursor:pointer;font-family:inherit">İptal</button>' +
      '</div>' +
    '</div>';

  document.body.appendChild(overlay);

  document.getElementById('backupLogoutYes').onclick = function() {
    overlay.remove();
    try { exportFullBackup(); } catch(ex) {}
    setTimeout(function() { onConfirmLogout(); }, 600);
  };
  document.getElementById('backupLogoutNo').onclick = function() {
    overlay.remove();
    onConfirmLogout();
  };
  document.getElementById('backupLogoutCancel').onclick = function() {
    overlay.remove();
  };
}

// handleLogout override - custom dialog ile sor
setTimeout(function() {
  if (typeof handleLogout === 'function') {
    var _origLogout = handleLogout;
    window.handleLogout = function() {
      showBackupLogoutDialog(function() { _origLogout(); });
    };
  }
}, 300);


// ============================================================
// ============ GELİŞMİŞ YEDEKLEME (Drive + iCloud) ===========
// ============================================================

function getFullBackupPayload() {
  var payload = { exportedAt: new Date().toISOString(), version: 'estateflow-crm-v6', data: {} };
  var keys = Object.keys(localStorage).filter(function(k){return k.startsWith('ef_');});
  keys.forEach(function(k){ payload.data[k] = localStorage.getItem(k); });
  EF_DATA_KEYS.forEach(function(key) {
    payload.data['ef_data_' + key] = JSON.stringify(DB.get(key) || []);
  });
  // FSBO logs
  payload.data['ef_fsbo_logs'] = localStorage.getItem('ef_fsbo_logs') || '[]';
  return payload;
}

function openBackupModal() {
  document.querySelector('.modal')?.classList.add('modal-wide');
  openModal('💾 Yedekleme Merkezi',
    '<div style="display:flex;flex-direction:column;gap:16px">' +

    // Yerel yedek
    '<div style="background:var(--surface2);border:1px solid var(--border);border-radius:10px;padding:18px">' +
      '<div style="font-size:14px;font-weight:700;color:var(--text);margin-bottom:4px">💾 Yerel Yedek (JSON)</div>' +
      '<div style="font-size:12px;color:var(--text3);margin-bottom:14px">Tüm veriler .json dosyası olarak bilgisayarınıza indirilir.</div>' +
      '<div style="display:flex;gap:8px;flex-wrap:wrap">' +
        '<button type="button" class="btn-primary" onclick="exportFullBackup()">⬇️ Yedek İndir</button>' +
        '<button type="button" class="btn-secondary" onclick="document.getElementById(\'backupRestoreInput\').click()">🔄 Yedek Yükle</button>' +
      '</div>' +
    '</div>' +

    // Google Drive
    '<div style="background:var(--surface2);border:1px solid var(--border);border-radius:10px;padding:18px">' +
      '<div style="display:flex;align-items:center;gap:8px;margin-bottom:4px">' +
        '<span style="font-size:18px">📁</span>' +
        '<div style="font-size:14px;font-weight:700;color:var(--text)">Google Drive</div>' +
      '</div>' +
      '<div style="font-size:12px;color:var(--text3);margin-bottom:14px">Yedek dosyasını Google Drive\'ınıza kaydedin. (Dosya indirilir, siz Drive\'a yüklersiniz)</div>' +
      '<div style="display:flex;gap:8px;flex-wrap:wrap">' +
        '<button type="button" class="btn-primary" onclick="backupToGoogleDrive()" style="background:var(--blue);color:#fff">📁 Drive\'a Aktar</button>' +
      '</div>' +
      '<div id="driveStatus" style="margin-top:10px;font-size:12px;color:var(--text3)"></div>' +
    '</div>' +

    // iCloud
    '<div style="background:var(--surface2);border:1px solid var(--border);border-radius:10px;padding:18px">' +
      '<div style="display:flex;align-items:center;gap:8px;margin-bottom:4px">' +
        '<span style="font-size:18px">☁️</span>' +
        '<div style="font-size:14px;font-weight:700;color:var(--text)">iCloud Drive</div>' +
      '</div>' +
      '<div style="font-size:12px;color:var(--text3);margin-bottom:14px">Yedek dosyasını iCloud Drive\'a kaydedin. (iOS/macOS\'ta otomatik iCloud\'a gider)</div>' +
      '<div style="display:flex;gap:8px;flex-wrap:wrap">' +
        '<button type="button" class="btn-primary" onclick="backupToICloud()" style="background:#555;color:#fff">☁️ iCloud\'a Aktar</button>' +
      '</div>' +
      '<div id="icloudStatus" style="margin-top:10px;font-size:12px;color:var(--text3)"></div>' +
    '</div>' +

    // Yedek geçmişi
    '<div style="background:var(--surface2);border:1px solid var(--border);border-radius:10px;padding:18px">' +
      '<div style="font-size:14px;font-weight:700;color:var(--text);margin-bottom:12px">📅 Son Yedekler</div>' +
      '<div id="backupHistoryList">' + renderBackupHistory() + '</div>' +
    '</div>' +

    '</div>' +
    '<div class="form-actions"><button type="button" class="btn-secondary" onclick="closeModal()">Kapat</button></div>'
  );
}

function renderBackupHistory() {
  try {
    var history = JSON.parse(localStorage.getItem('ef_backup_history') || '[]');
    if (!history.length) return '<div style="color:var(--text3);font-size:12px">Henüz yedek alınmamış.</div>';
    return history.slice().reverse().slice(0,5).map(function(h) {
      var dt = new Date(h.time).toLocaleString('tr-TR',{day:'2-digit',month:'short',year:'numeric',hour:'2-digit',minute:'2-digit'});
      var typeIcon = h.type==='local'?'💾':h.type==='drive'?'📁':'☁️';
      var typeLabel = h.type==='local'?'Yerel':h.type==='drive'?'Google Drive':'iCloud';
      return '<div style="display:flex;align-items:center;gap:10px;padding:8px 0;border-bottom:1px solid var(--border)">' +
        '<span style="font-size:16px">' + typeIcon + '</span>' +
        '<div style="flex:1">' +
          '<div style="font-size:12px;font-weight:600;color:var(--text)">' + typeLabel + ' Yedeği</div>' +
          '<div style="font-size:11px;color:var(--text3)">' + dt + '</div>' +
        '</div>' +
        '<span class="badge badge-green" style="font-size:10px">✓</span>' +
      '</div>';
    }).join('');
  } catch(e) { return '<div style="color:var(--text3);font-size:12px">Geçmiş alınamadı.</div>'; }
}

function logBackupHistory(type) {
  try {
    var history = JSON.parse(localStorage.getItem('ef_backup_history') || '[]');
    history.push({ type: type, time: Date.now() });
    if (history.length > 20) history = history.slice(-20);
    localStorage.setItem('ef_backup_history', JSON.stringify(history));
  } catch(e) {}
}

function backupToGoogleDrive() {
  var statusEl = document.getElementById('driveStatus');
  if (statusEl) statusEl.innerHTML = '<span style="color:var(--blue)">⏳ Dosya hazırlanıyor…</span>';

  var payload = getFullBackupPayload();
  var blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json;charset=utf-8' });
  var fileName = 'estateflow_yedek_' + new Date().toISOString().slice(0,10) + '.json';
  var a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = fileName;
  a.click();
  URL.revokeObjectURL(a.href);

  logBackupHistory('drive');

  setTimeout(function() {
    if (statusEl) statusEl.innerHTML =
      '<div style="background:var(--green-dim);color:var(--green);border-radius:8px;padding:10px 14px;font-size:12px">' +
      '✅ <strong>' + fileName + '</strong> indirildi.<br>' +
      '<span style="color:var(--text3)">Dosyayı Google Drive\'a yüklemek için: ' +
      '<a href="https://drive.google.com" target="_blank" style="color:var(--blue)">drive.google.com</a> adresini açın ve dosyayı sürükleyin.</span></div>';
    var histEl = document.getElementById('backupHistoryList');
    if (histEl) histEl.innerHTML = renderBackupHistory();
    toast('Google Drive yedeği için dosya indirildi.', 'success');
  }, 400);
}

function backupToICloud() {
  var statusEl = document.getElementById('icloudStatus');
  if (statusEl) statusEl.innerHTML = '<span style="color:var(--text2)">⏳ Dosya hazırlanıyor…</span>';

  var payload = getFullBackupPayload();
  var blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json;charset=utf-8' });
  var fileName = 'estateflow_yedek_' + new Date().toISOString().slice(0,10) + '_icloud.json';
  var a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = fileName;
  a.click();
  URL.revokeObjectURL(a.href);

  logBackupHistory('icloud');

  setTimeout(function() {
    var isMac = /Mac|iPhone|iPad|iPod/.test(navigator.userAgent);
    var tip = isMac
      ? 'iOS/macOS cihazınızda indirilen dosya otomatik olarak iCloud Drive klasörünüze kaydedilmiş olabilir. Dosyalar uygulamasını kontrol edin.'
      : 'Dosyayı iCloud\'a yüklemek için <a href="https://www.icloud.com/iclouddrive" target="_blank" style="color:var(--blue)">icloud.com/iclouddrive</a> adresini kullanın.';
    if (statusEl) statusEl.innerHTML =
      '<div style="background:var(--surface3);color:var(--text2);border-radius:8px;padding:10px 14px;font-size:12px">' +
      '☁️ <strong>' + fileName + '</strong> indirildi.<br>' +
      '<span style="color:var(--text3)">' + tip + '</span></div>';
    var histEl = document.getElementById('backupHistoryList');
    if (histEl) histEl.innerHTML = renderBackupHistory();
    toast('iCloud yedeği için dosya indirildi.', 'success');
  }, 400);
}

// ============ INIT ============
try { _textOverrides = loadTextOverrides(); } catch(e) {}
clearStaleDismissals();
ensureDefaultAdmin();

// Oturum var mı kontrol et
(function() {
  var cu = getCurrentUser();
  if (cu) {
    showApp();
  } else {
    showLoginScreen();
  }
})();

async function startApp() {
  await initDataStore();
  // IndexedDB hazır olduktan sonra arka plan ayarlarını tekrar yükle
  loadBgSettings();
  applyBgImage();
  seedData();
  updateFollowupBadge();
  updateAlertsBadge();
  updateDemandsBadge();
  navigate(currentPage || 'dashboard');
}
</script>
</body>
</html>












