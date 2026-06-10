<!DOCTYPE html>
<html lang="th">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>ระบบแจ้งแก้ไขเอกสาร · ศรีชลธร</title>
<link href="https://fonts.googleapis.com/css2?family=IBM+Plex+Sans+Thai:wght@300;400;500;600;700&display=swap" rel="stylesheet">
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.0/dist/chart.umd.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
<style>
  :root{
    --pink-bg:#FFFAFC;--pink-soft:#FDEEF3;--pink-border:#F4CFDC;--pink-ink:#C77FA4;--pink-text:#A85B82;
    --orange-bg:#FFFCF6;--orange-soft:#FDEBD0;--orange-border:#F5D5A8;--orange-ink:#D9A05B;--orange-text:#A47138;
    --green-bg:#F7FBF8;--green-soft:#DCEDDF;--green-border:#B8D9BD;--green-ink:#7AAE83;--green-text:#5A8862;
    --blue-bg:#F6FAFD;--blue-soft:#D7EAF7;--blue-border:#B0D2EC;--blue-ink:#6EA8D2;--blue-text:#4A82AB;
    --purple-bg:#FBF7FC;--purple-soft:#EBDDEF;--purple-border:#D5BBDD;--purple-ink:#A781B6;--purple-text:#7E5A8E;
    --line-green:#06C755;
    --ink:#4A5560;--muted:#8B97A2;--line:#E8EBED;--bg:#FCFCFD;
    --card-shadow:0 1px 2px rgba(0,0,0,.03),0 6px 18px rgba(0,0,0,.03);
    --radius:16px;
  }
  *{box-sizing:border-box}
  html,body{margin:0;padding:0;background:var(--bg);color:var(--ink);font-family:"IBM Plex Sans Thai",system-ui,sans-serif;font-size:14px;line-height:1.55}
  .wrap{max-width:1280px;margin:0 auto;padding:18px 22px 60px}
  header.app{display:flex;justify-content:space-between;align-items:center;gap:14px;padding:8px 4px 18px}
  .brand{display:flex;align-items:center;gap:12px}
  .brand .logo{width:42px;height:42px;border-radius:12px;background:linear-gradient(135deg,#FDEEF3,#EBDDEF);display:grid;place-items:center;font-size:22px;box-shadow:var(--card-shadow)}
  .brand h1{font-size:18px;margin:0;font-weight:600;letter-spacing:-.2px}
  .brand .sub{font-size:12px;color:var(--muted)}
  .user-chip{display:flex;align-items:center;gap:8px;background:#fff;border:1px solid var(--line);border-radius:999px;padding:6px 14px 6px 6px;box-shadow:var(--card-shadow);font-size:13px;transition:.18s}
  .user-chip:focus-within{border-color:var(--pink-border);box-shadow:0 2px 12px rgba(199,127,164,.18)}
  .user-chip .ava{width:28px;height:28px;background:var(--purple-border);color:var(--purple-text);border-radius:999px;display:grid;place-items:center;font-weight:600;flex-shrink:0}
  .user-chip select{border:none;background:transparent;font-family:inherit;font-size:13px;color:var(--ink);cursor:pointer;outline:none;max-width:220px;padding-right:2px}
  nav.tabs{display:flex;gap:6px;border-bottom:1px solid var(--line);margin-bottom:18px;overflow-x:auto;scrollbar-width:none}
  nav.tabs::-webkit-scrollbar{display:none}
  .tab{padding:11px 18px;border:none;background:transparent;cursor:pointer;border-radius:12px 12px 0 0;font-family:inherit;font-size:14px;color:var(--muted);font-weight:500;white-space:nowrap;transition:.18s;position:relative;display:flex;align-items:center;gap:8px}
  .tab:hover{color:var(--ink);background:#fff}
  .tab.active{color:var(--ink);background:#fff;box-shadow:var(--card-shadow)}
  .tab .dot{font-size:16px}
  .tab.pink.active{box-shadow:inset 0 -3px 0 var(--pink-border),var(--card-shadow)}
  .tab.orange.active{box-shadow:inset 0 -3px 0 var(--orange-border),var(--card-shadow)}
  .tab.green.active{box-shadow:inset 0 -3px 0 var(--green-border),var(--card-shadow)}
  .tab.blue.active{box-shadow:inset 0 -3px 0 var(--blue-border),var(--card-shadow)}
  .tab.purple.active{box-shadow:inset 0 -3px 0 var(--purple-border),var(--card-shadow)}
  .tab .badge{background:rgba(0,0,0,.06);border-radius:999px;font-size:11px;padding:1px 7px;color:var(--ink)}
  .page{display:none;animation:fade .25s ease}
  .page.active{display:block}
  @keyframes fade{from{opacity:0;transform:translateY(4px)}to{opacity:1;transform:none}}
  .card{background:#fff;border-radius:var(--radius);box-shadow:var(--card-shadow);padding:22px;margin-bottom:16px}
  .card.pink{background:linear-gradient(180deg,var(--pink-bg) 0%,#fff 120px);border:1px solid var(--pink-border)}
  .card.orange{background:linear-gradient(180deg,var(--orange-bg) 0%,#fff 120px);border:1px solid var(--orange-border)}
  .card.green{background:linear-gradient(180deg,var(--green-bg) 0%,#fff 120px);border:1px solid var(--green-border)}
  .card.blue{background:linear-gradient(180deg,var(--blue-bg) 0%,#fff 120px);border:1px solid var(--blue-border)}
  .card.purple{background:linear-gradient(180deg,var(--purple-bg) 0%,#fff 120px);border:1px solid var(--purple-border)}
  .card-title{font-size:20px;font-weight:700;margin:0 0 4px;letter-spacing:-.2px}
  .card-sub{font-size:13px;color:var(--muted);margin-bottom:18px}
  .form-grid{display:grid;grid-template-columns:1fr 1fr;gap:14px 18px}
  .field{display:flex;flex-direction:column;gap:6px}
  .field.full{grid-column:1/-1}
  .field label{font-size:13px;font-weight:500;color:var(--ink)}
  .field label .req{color:var(--pink-ink);margin-left:3px}
  .field input,.field select,.field textarea{font-family:inherit;font-size:14px;padding:10px 12px;border:1px solid var(--pink-border);background:#fff;border-radius:10px;outline:none;color:var(--ink);transition:.15s}
  .field input:focus,.field select:focus,.field textarea:focus{border-color:var(--pink-ink);box-shadow:0 0 0 3px rgba(199,127,164,.12)}
  .field textarea{resize:vertical;min-height:88px}
  .field .hint{font-size:12px;color:var(--muted)}
  .row-3{display:grid;grid-template-columns:1fr 1fr 1fr;gap:14px 18px}
  .btn{border:none;font-family:inherit;font-size:14px;font-weight:500;padding:11px 22px;border-radius:10px;cursor:pointer;transition:.18s;display:inline-flex;align-items:center;gap:8px}
  .btn:hover{transform:translateY(-1px)}
  .btn-ghost{background:#F5F7FA;color:var(--muted)}
  .btn-pink{background:var(--pink-border);color:var(--pink-text);box-shadow:0 3px 10px rgba(244,207,220,.30)}
  .btn-orange{background:var(--orange-border);color:var(--orange-text);box-shadow:0 3px 10px rgba(245,213,168,.30)}
  .btn-green{background:var(--green-border);color:var(--green-text);box-shadow:0 3px 10px rgba(184,217,189,.30)}
  .btn-blue{background:var(--blue-border);color:var(--blue-text);box-shadow:0 3px 10px rgba(176,210,236,.30)}
  .btn-purple{background:var(--purple-border);color:var(--purple-text);box-shadow:0 3px 10px rgba(213,187,221,.30)}
  .btn-sm{padding:7px 14px;font-size:13px;border-radius:8px}
  .form-actions{display:flex;justify-content:flex-end;gap:10px;margin-top:24px}

  .btn-line{background:#06C755;color:#fff;font-weight:600;box-shadow:0 3px 12px rgba(6,199,85,.35);position:relative}
  .btn-line:hover{background:#00B24B}
  .btn-line.disabled{background:#B8D9BD;color:#5A8862;box-shadow:none;cursor:default}
  .btn-line.disabled:hover{transform:none}
  .btn-line .cnt{background:rgba(255,255,255,.3);border-radius:999px;font-size:11px;padding:1px 8px;min-width:22px;text-align:center}
  .btn-line.has-items .cnt{background:#FF3B30;color:#fff}

  .toolbar{display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin-bottom:14px}
  .toolbar .search{flex:1;min-width:200px;position:relative}
  .toolbar .search input{width:100%;padding:10px 12px 10px 36px;border:1px solid var(--line);border-radius:10px;font-family:inherit;font-size:14px;background:#fff}
  .toolbar .search:before{content:"🔍";position:absolute;left:11px;top:50%;transform:translateY(-50%);opacity:.5;font-size:14px}
  .filter{padding:10px 14px;border:1px solid var(--line);border-radius:10px;background:#fff;font-family:inherit;font-size:14px}

  table.docs{width:100%;border-collapse:separate;border-spacing:0;font-size:13px}
  table.docs thead th{position:sticky;top:0;background:#FAFBFC;font-weight:600;color:var(--muted);font-size:12px;text-transform:uppercase;letter-spacing:.5px;padding:10px 12px;text-align:left;border-bottom:1px solid var(--line)}
  table.docs td{padding:12px 12px;border-bottom:1px solid var(--line);vertical-align:top}
  table.docs tbody tr:hover{background:#F8FAFC}
  td.id{font-family:ui-monospace,monospace;font-size:12px;color:var(--muted)}
  td.amt{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap;font-weight:500}
  .status-pill{display:inline-block;padding:3px 11px;border-radius:999px;font-size:11px;font-weight:600;white-space:nowrap}
  .s-pending{background:var(--orange-soft);color:var(--orange-text)}
  .s-progress{background:var(--green-soft);color:var(--green-text)}
  .s-pclear{background:var(--blue-soft);color:var(--blue-text)}
  .s-cleared{background:#E2E8EC;color:#6B7882}
  td .meta{font-size:11px;color:var(--muted);margin-top:2px}

  .kpis{display:grid;grid-template-columns:repeat(5,1fr);gap:14px;margin-bottom:18px}
  .kpi{background:#fff;border-radius:14px;padding:16px 18px;box-shadow:var(--card-shadow);border-left:4px solid var(--line)}
  .kpi.pink{border-color:var(--pink-border)}.kpi.orange{border-color:var(--orange-border)}
  .kpi.green{border-color:var(--green-border)}.kpi.blue{border-color:var(--blue-border)}
  .kpi.purple{border-color:var(--purple-border)}
  .kpi .label{font-size:12px;color:var(--muted);font-weight:500}
  .kpi .num{font-size:26px;font-weight:700;margin-top:2px;letter-spacing:-.5px}
  .kpi .delta{font-size:11px;color:var(--muted);margin-top:4px}
  .grid-2{display:grid;grid-template-columns:2fr 1fr;gap:16px}
  .chart-card{background:#fff;border-radius:var(--radius);padding:18px 20px;box-shadow:var(--card-shadow)}
  .chart-card h3{margin:0 0 12px;font-size:15px;font-weight:600}
  .chart-wrap{position:relative;height:280px}

  .line-preview-grid{display:grid;grid-template-columns:1fr 1fr;gap:24px;align-items:start}
  .line-frame{background:#B8CFE0;border-radius:24px;padding:18px 14px;box-shadow:var(--card-shadow)}
  .line-frame .tag-line{display:flex;align-items:center;gap:8px;margin-bottom:10px;color:#fff;font-weight:600;font-size:13px;padding-left:6px}
  .line-frame .tag-line .bot{width:32px;height:32px;background:#fff;border-radius:999px;display:grid;place-items:center;font-size:16px}
  .line-card{border-radius:14px;overflow:hidden;background:#fff;font-size:13px}
  .lc-head{padding:14px 16px;font-weight:600;font-size:14px}
  .lc-head.pink{background:var(--pink-soft);color:var(--pink-text)}
  .lc-head.purple{background:var(--purple-soft);color:var(--purple-text)}
  .lc-head.orange{background:var(--orange-soft);color:var(--orange-text)}
  .lc-head.green{background:var(--green-soft);color:var(--green-text)}
  .lc-head.blue{background:var(--blue-soft);color:var(--blue-text)}
  .lc-head .small{font-size:11px;display:block;font-weight:400;opacity:.85;margin-top:2px}
  .lc-status{padding:10px 16px;font-size:12px;font-weight:600;background:#FCF8EE;color:#A88746;border-bottom:1px solid #F5EDD8}
  .lc-body{padding:14px 16px}
  .lc-row{display:grid;grid-template-columns:78px 1fr;gap:6px;padding:4px 0;font-size:12.5px}
  .lc-row .k{color:var(--muted)}.lc-row .v{color:var(--ink);word-break:break-word}
  .lc-row .v.red{color:var(--pink-text)}
  .lc-foot{padding:10px 16px;background:#FAFAFA;font-size:11px;color:var(--muted);border-top:1px solid #F0F0F0}
  .lc-btn{display:block;text-align:center;padding:12px;background:var(--purple-soft);color:var(--purple-text);font-weight:600;font-size:13px}
  .lc-btn.pink{background:var(--pink-soft);color:var(--pink-text)}
  .lc-list-row{display:grid;grid-template-columns:80px 1fr auto;gap:8px;padding:8px 16px;font-size:12px;border-top:1px solid #F0F0F0}
  .lc-list-row .id{font-family:ui-monospace,monospace;font-weight:600}
  .lc-list-row .amt{text-align:right;font-variant-numeric:tabular-nums}
  .lc-group{padding:8px 16px;font-size:12px;font-weight:600;color:var(--green-text);background:var(--green-bg);border-radius:8px;margin:8px 14px;display:flex;align-items:center;justify-content:space-between}
  .lc-group.blue{color:var(--blue-text);background:var(--blue-bg)}
  .lc-total{padding:12px 16px;font-size:13px;font-weight:700;display:flex;justify-content:space-between;background:#FCF8EE;color:#A88746}

  .action-row{display:flex;gap:6px;flex-wrap:wrap}
  .mini-btn{padding:5px 10px;border-radius:7px;font-size:12px;border:1px solid var(--line);background:#fff;cursor:pointer;font-family:inherit;font-weight:500;transition:.12s}
  .mini-btn:hover{transform:translateY(-1px)}
  .mini-btn.orange{background:var(--orange-bg);border-color:var(--orange-border);color:var(--orange-text)}
  .mini-btn.green{background:var(--green-bg);border-color:var(--green-border);color:var(--green-text)}
  .mini-btn.blue{background:var(--blue-bg);border-color:var(--blue-border);color:var(--blue-text)}
  .mini-btn.print{background:var(--purple-bg);border-color:var(--purple-border);color:var(--purple-text)}
  .mini-btn.wait{background:#F0F3F5;border-color:#D9DEE3;color:#8B97A2;cursor:default}

  .line-queue-bar{background:#E8F8EE;border:1px solid #B8D9BD;border-radius:12px;padding:12px 16px;margin-bottom:14px;display:flex;align-items:center;gap:12px}
  .line-queue-bar .lq-ico{font-size:22px}
  .line-queue-bar .lq-info{flex:1}
  .line-queue-bar .lq-title{font-weight:600;color:#3A7A50;font-size:14px}
  .line-queue-bar .lq-sub{font-size:12px;color:var(--muted);margin-top:1px}
  .line-queue-bar.hidden{display:none}

  .toast{position:fixed;bottom:30px;left:50%;transform:translateX(-50%) translateY(80px);background:#5A6670;color:#fff;padding:14px 24px;border-radius:12px;font-size:14px;box-shadow:0 8px 22px rgba(0,0,0,.12);opacity:0;transition:.3s;z-index:1000;display:flex;align-items:center;gap:10px}
  .toast.show{opacity:1;transform:translateX(-50%) translateY(0)}
  .toast.pink{background:var(--pink-ink)}.toast.orange{background:var(--orange-ink)}
  .toast.green{background:var(--green-ink)}.toast.blue{background:var(--blue-ink)}
  .toast.line-g{background:#06C755}

  .role-switch{display:inline-flex;gap:0;background:#F5F7FA;padding:3px;border-radius:10px}
  .role-switch button{padding:6px 14px;border:none;background:transparent;cursor:pointer;font-family:inherit;font-size:12px;border-radius:8px;color:var(--muted);font-weight:500}
  .role-switch button.active{background:#fff;color:var(--ink);box-shadow:0 1px 3px rgba(0,0,0,.06)}

  .empty{padding:60px 20px;text-align:center;color:var(--muted)}
  .empty .ico{font-size:42px;margin-bottom:8px}

  /* role badge ใน user-chip */
  .role-badge{font-size:11px;padding:2px 8px;border-radius:999px;font-weight:600;flex-shrink:0}
  .role-badge.acc{background:var(--pink-soft);color:var(--pink-text)}
  .role-badge.pur{background:var(--orange-soft);color:var(--orange-text)}
  .role-badge.admin{background:var(--purple-soft);color:var(--purple-text)}

  @media(max-width:880px){
    .form-grid,.row-3{grid-template-columns:1fr}
    .kpis{grid-template-columns:repeat(2,1fr)}
    .grid-2{grid-template-columns:1fr}
    .line-preview-grid{grid-template-columns:1fr}
  }
</style>
</head>
<body>

<div class="wrap">

<header class="app">
  <div class="brand">
    <div class="logo">📋</div>
    <div>
      <h1>ระบบแจ้งแก้ไขเอกสาร · ศรีชลธร</h1>
      <div class="sub">บัญชี ⇄ จัดซื้อ · LINE Workflow Integration</div>
    </div>
  </div>
  <div class="user-chip">
    <span class="ava" id="user-ava">?</span>
    <select id="user-select" onchange="onUserSelectChange()">
      <option value="">— เลือกชื่อผู้ใช้ —</option>
    </select>
    <span class="role-badge hidden" id="user-role-badge"></span>
  </div>
</header>

<nav class="tabs" id="tabs">
  <button class="tab pink active" data-tab="form" data-roles="admin,acc"><span class="dot">📝</span> แจ้งแก้ไขเอกสาร</button>
  <button class="tab orange" data-tab="list" data-roles="admin,acc,pur"><span class="dot">📋</span> รายการเอกสาร <span class="badge" id="badge-list">0</span></button>
  <button class="tab blue" data-tab="cleared" data-roles="admin,acc,pur"><span class="dot">✅</span> เคลียร์แล้ว <span class="badge" id="badge-cleared">0</span></button>
  <button class="tab purple" data-tab="line" data-roles="admin"><span class="dot">💬</span> ตัวอย่าง LINE</button>
  <button class="tab blue" data-tab="dashboard" data-roles="admin,acc,pur"><span class="dot">📊</span> Dashboard</button>
</nav>

<!-- PAGE: FORM -->
<section class="page active" id="page-form">
  <div class="card pink">
    <h2 class="card-title">📝 แจ้งแก้ไขเอกสาร</h2>
    <div class="card-sub">สำหรับฝ่ายบัญชี — กรอกรายละเอียดครั้งเดียว · ระบบส่ง LINE 1:1 ถึงจัดซื้อทันที</div>
    <form id="docForm" onsubmit="submitDoc(event)">
      <div class="form-grid">
        <div class="field"><label>วันที่เอกสาร <span class="req">*</span></label><input type="date" id="f-date" required></div>
        <div class="field"><label>เลขที่ Invoice <span class="req">*</span></label><input type="text" id="f-inv" placeholder="เช่น 6905/123" required></div>
        <div class="field"><label>ผู้ขาย / บริษัท <span class="req">*</span></label><select id="f-company" required><option value="">— เลือกผู้ขาย —</option></select></div>
        <div class="field"><label>โครงการ <span class="req">*</span></label><select id="f-project" required><option value="">— เลือกโครงการ —</option></select></div>
      </div>
      <div class="row-3" style="margin-top:14px">
        <div class="field"><label>ยอดก่อนภาษี</label><input type="text" inputmode="decimal" id="f-before" placeholder="0.00" oninput="onAmtInput(this)" onfocus="onAmtFocus(this)" onblur="onAmtBlur(this)"></div>
        <div class="field"><label>VAT</label><input type="text" inputmode="decimal" id="f-vat" placeholder="0.00" oninput="onAmtInput(this)" onfocus="onAmtFocus(this)" onblur="onAmtBlur(this)"></div>
        <div class="field"><label>ยอดรวม <span class="req">*</span></label><input type="text" inputmode="decimal" id="f-total" placeholder="0.00" required oninput="onAmtInput(this)" onfocus="onAmtFocus(this)" onblur="onAmtBlur(this)"></div>
      </div>
      <div class="field full" style="margin-top:14px">
        <label>ผู้รับผิดชอบ (จัดซื้อ) <span class="req">*</span></label>
        <select id="f-assigned" required><option value="">— เลือกผู้รับผิดชอบ —</option></select>
      </div>
      <div class="field full" style="margin-top:14px">
        <label>รายละเอียดที่ต้องแก้ไข <span class="req">*</span></label>
        <textarea id="f-detail" placeholder="เช่น Cost Code ผิด, ตัดรับผิดเดือน" required></textarea>
      </div>
      <div class="field full" style="margin-top:14px">
        <label>ลิงก์ไฟล์เอกสาร</label>
        <input type="url" id="f-link" placeholder="https://drive.google.com/...">
        <div class="hint">วาง Google Drive Link ของไฟล์ต้นฉบับ</div>
      </div>
      <div class="form-actions">
        <button type="button" class="btn btn-ghost" onclick="resetForm()">ยกเลิก</button>
        <button type="submit" class="btn btn-pink">💬 บันทึก + ส่ง LINE จัดซื้อ</button>
      </div>
    </form>
  </div>
  <div class="card" style="background:#FAFAFA">
    <div style="display:flex;align-items:center;gap:10px">
      <div style="width:36px;height:36px;background:var(--pink-soft);border-radius:10px;display:grid;place-items:center">💡</div>
      <div>
        <div style="font-weight:600">Flow การส่ง LINE</div>
        <div style="font-size:12.5px;color:var(--muted);line-height:1.7;margin-top:2px">
          ① <b>บัญชีแจ้ง</b> → LINE 1:1 ถึงจัดซื้อทันที (ชมพู) &nbsp;|&nbsp;
          ② <b>จัดซื้อรับทราบ</b> → LINE 1:1 กลับบัญชีทันที (ส้ม)<br>
          ③ <b>บัญชีรับเอกสาร</b> → เก็บคิว (ยังไม่ส่ง LINE) &nbsp;|&nbsp;
          ④ <b>บัญชีเคลียร์</b> → เก็บคิว (ยังไม่ส่ง LINE)<br>
          📲 <b>กดปุ่ม "ส่ง LINE วันนี้"</b> ที่แท็บรายการ → รวมส่งกลุ่มครั้งเดียว หรือรอ <b>16:30 อัตโนมัติ</b>
        </div>
      </div>
    </div>
  </div>
</section>

<!-- PAGE: LIST -->
<section class="page" id="page-list">
  <div class="line-queue-bar hidden" id="line-queue-bar">
    <div class="lq-ico">💬</div>
    <div class="lq-info">
      <div class="lq-title">มี <span id="lq-count">0</span> รายการรอส่ง LINE กลุ่ม</div>
      <div class="lq-sub">รับเอกสาร + เคลียร์ที่ยังไม่ถูกส่ง — กดปุ่มด้านขวาเพื่อส่งทันที หรือรอ 16:30 อัตโนมัติ</div>
    </div>
    <button class="btn btn-line has-items" onclick="sendLineDigest()">
      📲 ส่ง LINE วันนี้ <span class="cnt" id="line-cnt">0</span>
    </button>
  </div>

  <div class="toolbar">
    <div class="search"><input type="text" id="q" placeholder="ค้นหา: เลขที่ / Invoice / บริษัท / โครงการ / รายละเอียด…" oninput="renderList()"></div>
    <select class="filter" id="fStatus" onchange="renderList()">
      <option value="">ทุกสถานะ</option>
      <option value="pending_ack">รอจัดซื้อรับทราบ</option>
      <option value="in_progress">รอบัญชีรับเอกสาร</option>
      <option value="pending_clear_received">รอเคลียร์</option>
    </select>
    <select class="filter" id="fAssigned" onchange="renderList()"><option value="">ผู้รับผิดชอบทั้งหมด</option></select>
    <!-- role-switch: Admin เท่านั้น -->
    <div class="role-switch" id="role-switch-wrap" style="display:none">
      <button data-role="acc" class="active" onclick="switchRole('acc')">มุมมองบัญชี</button>
      <button data-role="pur" onclick="switchRole('pur')">มุมมองจัดซื้อ</button>
    </div>
    <button class="btn btn-sm btn-line" id="btn-send-line-toolbar" onclick="sendLineDigest()" title="ส่งรายการรับเอกสาร+เคลียร์ทั้งหมดวันนี้ไป LINE กลุ่ม">
      📲 ส่ง LINE วันนี้ <span class="cnt" id="line-badge-tb">0</span>
    </button>
    <button class="btn btn-sm" style="background:var(--green-ink);color:#fff;border:none" onclick="exportExcelAll()">📥 Export</button>
  </div>

  <div class="card" style="padding:0;overflow:hidden">
    <table class="docs">
      <thead><tr>
        <th>เลขที่</th><th>วันที่ / Invoice</th><th>ผู้ขาย / โครงการ</th>
        <th>ผู้รับผิดชอบ</th><th>รายละเอียด</th><th class="amt">ยอดรวม</th>
        <th>สถานะ</th><th>การกระทำ</th>
      </tr></thead>
      <tbody id="docBody"></tbody>
    </table>
    <div id="emptyState" class="empty" style="display:none">
      <div class="ico">🔍</div><div>ไม่พบรายการที่ตรงเงื่อนไข</div>
    </div>
  </div>
</section>

<!-- PAGE: CLEARED -->
<section class="page" id="page-cleared">
  <div class="toolbar">
    <div class="search"><input type="text" id="qCleared" placeholder="ค้นหา…" oninput="renderCleared()"></div>
    <select class="filter" id="fClearedAssigned" onchange="renderCleared()"><option value="">ผู้รับผิดชอบทั้งหมด</option></select>
    <select class="filter" id="fClearedMonth" onchange="renderCleared()"><option value="">ทุกเดือน</option></select>
  </div>
  <div class="card blue" style="padding:18px 20px;margin-bottom:14px;display:flex;align-items:center;gap:14px">
    <div style="width:42px;height:42px;background:var(--blue-soft);border-radius:12px;display:grid;place-items:center;font-size:22px">✅</div>
    <div style="flex:1">
      <div style="font-weight:600;font-size:15px">รายการที่เคลียร์เรียบร้อยแล้ว</div>
      <div style="font-size:12.5px;color:var(--muted)">เอกสารที่ผ่านครบทุกขั้นตอน — กด 🖨️ เพื่อปริ้นใบแนบ</div>
    </div>
    <div style="text-align:right">
      <div style="font-size:11px;color:var(--muted)">ยอดรวมที่เคลียร์</div>
      <div style="font-size:18px;font-weight:700;color:var(--blue-text)" id="clearedSum">0.00 ฿</div>
    </div>
  </div>
  <div class="card" style="padding:0;overflow:hidden">
    <table class="docs">
      <thead><tr>
        <th>เลขที่</th><th>วันที่ / Invoice</th><th>ผู้ขาย / โครงการ</th>
        <th>ผู้รับผิดชอบ</th><th>รายละเอียด</th><th class="amt">ยอดรวม</th><th>ปริ้น</th>
      </tr></thead>
      <tbody id="clearedBody"></tbody>
    </table>
    <div id="emptyCleared" class="empty" style="display:none">
      <div class="ico">📭</div><div>ยังไม่มีเอกสารที่เคลียร์</div>
    </div>
  </div>
</section>

<!-- PAGE: LINE PREVIEW -->
<section class="page" id="page-line">
  <div class="card">
    <h2 class="card-title" style="font-size:17px">💬 ตัวอย่างข้อความ LINE</h2>
    <div class="card-sub">LINE Card แต่ละแบบตามขั้นตอน workflow — สีสอดคล้องกับสถานะ</div>
  </div>
  <div class="card" style="margin-bottom:8px">
    <h3 style="margin:0;font-size:15px;font-weight:600">① ส่ง LINE 1:1 — ทันทีเมื่อแจ้งใหม่ / รับทราบ</h3>
    <div class="card-sub" style="margin-bottom:0">บัญชีแจ้ง (ชมพู) → จัดซื้อ | จัดซื้อรับทราบ (ส้ม) → บัญชี</div>
  </div>
  <div class="line-preview-grid" style="margin-bottom:24px">
    <div class="line-frame">
      <div class="tag-line"><div class="bot">🤖</div> Bot-acc-SCT <span style="opacity:.7;font-weight:400;font-size:11px">· บัญชี → จัดซื้อ (1:1)</span></div>
      <div class="line-card">
        <div class="lc-head pink">📑 แจ้งเอกสารแก้ไข<span class="small">(ฝ่ายบัญชี)</span></div>
        <div class="lc-status">🟡 รอจัดซื้อรับทราบ</div>
        <div class="lc-body">
          <div class="lc-row"><span class="k">เลขที่</span><span class="v">T05-0005</span></div>
          <div class="lc-row"><span class="k">Invoice</span><span class="v">6905/123</span></div>
          <div class="lc-row"><span class="k">วันที่</span><span class="v">2026-05-18</span></div>
          <div class="lc-row"><span class="k">ผู้ขาย</span><span class="v">บจก.224 ซัพพลาย</span></div>
          <div class="lc-row"><span class="k">โครงการ</span><span class="v">001/69-บ้านดุง จ.อุดร</span></div>
          <div class="lc-row"><span class="k">ยอดรวม</span><span class="v red">15,515.00 บาท</span></div>
          <div class="lc-row"><span class="k">ผู้รับผิดชอบ</span><span class="v">Sirinapa (คุณศิ)</span></div>
          <div class="lc-row"><span class="k">รายละเอียด</span><span class="v">ตัดรับเดือนผิด</span></div>
        </div>
        <div class="lc-foot">— โดย Patcharee (คุณก้อย)</div>
        <a class="lc-btn pink">📲 เปิด App กดรับทราบ</a>
      </div>
    </div>
    <div class="line-frame">
      <div class="tag-line"><div class="bot">🤖</div> Bot-acc-SCT <span style="opacity:.7;font-weight:400;font-size:11px">· จัดซื้อ → บัญชี (1:1)</span></div>
      <div class="line-card">
        <div class="lc-head orange">📥 จัดซื้อรับทราบแล้ว<span class="small">(ฝ่ายจัดซื้อ)</span></div>
        <div class="lc-status" style="background:var(--orange-bg);color:var(--orange-text);border-color:var(--orange-border)">🟠 กำลังดำเนินการแก้ไข</div>
        <div class="lc-body">
          <div class="lc-row"><span class="k">เลขที่</span><span class="v">T05-0005</span></div>
          <div class="lc-row"><span class="k">Invoice</span><span class="v">6905/123</span></div>
          <div class="lc-row"><span class="k">ผู้ขาย</span><span class="v">บจก.224 ซัพพลาย</span></div>
          <div class="lc-row"><span class="k">ยอดรวม</span><span class="v" style="color:var(--orange-ink)">15,515.00 บาท</span></div>
          <div class="lc-row"><span class="k">รับทราบโดย</span><span class="v">Sirinapa (คุณศิ)</span></div>
        </div>
        <div class="lc-foot">— ส่งกลับบัญชีทันที</div>
        <a class="lc-btn" style="background:var(--orange-bg);color:var(--orange-text)">📲 เปิด App</a>
      </div>
    </div>
  </div>
  <div class="card" style="margin-bottom:8px">
    <h3 style="margin:0;font-size:15px;font-weight:600">② ส่ง LINE กลุ่ม — กด "ส่ง LINE วันนี้" หรือ 16:30 อัตโนมัติ</h3>
    <div class="card-sub" style="margin-bottom:0">รวบรวม รับเอกสาร (🟢) + เคลียร์แล้ว (🔵) ของทั้งวันส่งครั้งเดียว</div>
  </div>
  <div class="line-preview-grid">
    <div class="line-frame">
      <div class="tag-line"><div class="bot">🤖</div> Bot-acc-SCT <span style="opacity:.7;font-weight:400;font-size:11px">· กลุ่มงาน</span></div>
      <div class="line-card">
        <div class="lc-head purple">📊 สรุปประจำวัน · บัญชี–จัดซื้อ<span class="small">28 พ.ค. 2569</span></div>
        <div class="lc-group">🟢 บัญชีรับเอกสาร (1) <span>+6,955.00</span></div>
        <div class="lc-list-row"><span class="id">T03-0001</span><span>บจก.วีอาร์ซัพพลายฯ</span><span class="amt">6,955.00</span></div>
        <div class="lc-group blue">🔵 บัญชีเคลียร์แล้ว (1) <span>+96,567.50</span></div>
        <div class="lc-list-row"><span class="id">T04-0007</span><span>บจก.พาวเวอร์ ทีม เอ็นจ.</span><span class="amt">96,567.50</span></div>
        <div class="lc-total">💰 ยอดรวมทั้งวัน <span>103,522.50 บาท</span></div>
        <a class="lc-btn" style="background:var(--purple-soft);color:var(--purple-text)">📲 เปิด App</a>
      </div>
    </div>
    <div class="line-frame">
      <div class="tag-line"><div class="bot">🤖</div> Bot-acc-SCT <span style="opacity:.7;font-weight:400;font-size:11px">· กลุ่มงาน · แจ้งด่วน</span></div>
      <div class="line-card">
        <div class="lc-head" style="background:#FFEBEE;color:#C2185B">🚨 แจ้งด่วน · บัญชี–จัดซื้อ<span class="small">28 พ.ค. 2569</span></div>
        <div class="lc-group">🟢 บัญชีรับเอกสาร (2) <span>+104,347.47</span></div>
        <div class="lc-list-row"><span class="id">T03-0001</span><span>บจก.วีอาร์ซัพพลายฯ</span><span class="amt">6,955.00</span></div>
        <div class="lc-list-row"><span class="id">T04-0005</span><span>บจก.เอี่ยมพงศ์พัฒนา</span><span class="amt">97,392.47</span></div>
        <div class="lc-group blue">🔵 บัญชีเคลียร์แล้ว (1) <span>+5,928.12</span></div>
        <div class="lc-list-row"><span class="id">T03-0007</span><span>บจก.ที.เอ็ม.จี.เทรดดิ้ง</span><span class="amt">5,928.12</span></div>
        <div class="lc-total">💰 รวมทั้งวัน <span>110,275.59 บาท</span></div>
        <a class="lc-btn" style="background:var(--purple-soft);color:var(--purple-text)">📲 เปิด App</a>
      </div>
    </div>
  </div>
  <div class="card" style="margin-top:20px;background:#FAFAFA">
    <div style="display:flex;gap:14px">
      <div style="width:42px;height:42px;background:var(--purple-soft);border-radius:12px;display:grid;place-items:center;font-size:20px;flex-shrink:0">⏰</div>
      <div style="font-size:13px;color:var(--muted);line-height:1.8">
        <b style="color:var(--ink)">กฎการส่ง LINE</b><br>
        • <b>1:1 ชมพู:</b> บัญชีแจ้ง → ส่งจัดซื้อทันที | <b>1:1 ส้ม:</b> จัดซื้อรับทราบ → ส่งบัญชีทันที<br>
        • <b>กลุ่ม ม่วง:</b> รับเอกสาร + เคลียร์ → เก็บคิว → กด <b>"ส่ง LINE วันนี้"</b> หรือรอ <b>16:30 อัตโนมัติ</b><br>
        • ต้องใส่ <b>line_user_id</b> ในชีต Employee เพื่อให้ส่ง LINE 1:1 ได้
      </div>
    </div>
  </div>
</section>

<!-- PAGE: DASHBOARD -->
<section class="page" id="page-dashboard">
  <div class="kpis">
    <div class="kpi pink"><div class="label">เอกสารทั้งหมด</div><div class="num" id="kpi-total">0</div><div class="delta">จากเริ่มระบบ</div></div>
    <div class="kpi orange"><div class="label">รอจัดซื้อรับทราบ</div><div class="num" id="kpi-pa">0</div><div class="delta">⏱ SLA 24 ชม.</div></div>
    <div class="kpi green"><div class="label">รอบัญชีรับเอกสาร</div><div class="num" id="kpi-ip">0</div><div class="delta">⏱ SLA 7 วัน</div></div>
    <div class="kpi blue"><div class="label">รอเคลียร์</div><div class="num" id="kpi-pc">0</div><div class="delta">⏱ SLA 3 วัน</div></div>
    <div class="kpi purple"><div class="label">มูลค่าคงค้าง (฿)</div><div class="num" id="kpi-amt">0</div><div class="delta">รวมยังไม่เคลียร์</div></div>
  </div>
  <div class="grid-2">
    <div class="chart-card">
      <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:8px">
        <h3 style="margin:0">เอกสารรายเดือน</h3>
        <select class="filter" id="yearFilter" onchange="renderCharts()"></select>
      </div>
      <div class="chart-wrap"><canvas id="chartMonthly"></canvas></div>
    </div>
    <div class="chart-card"><h3>สัดส่วนตามสถานะ</h3><div class="chart-wrap"><canvas id="chartStatus"></canvas></div></div>
  </div>
  <div class="grid-2" style="margin-top:16px">
    <div class="chart-card"><h3>มูลค่าตามโครงการ (Top 6)</h3><div class="chart-wrap"><canvas id="chartProject"></canvas></div></div>
    <div class="chart-card"><h3>ภาระงานผู้รับผิดชอบ</h3><div class="chart-wrap"><canvas id="chartAssigned"></canvas></div></div>
  </div>
  <div class="card" style="margin-top:16px">
    <div class="toolbar" style="margin-bottom:14px">
      <h3 style="margin:0;font-size:15px;font-weight:600">🔎 ค้นหาเชิงลึก</h3>
      <div class="search" style="flex:1"><input type="text" id="qDash" placeholder="ค้นหาทุกฟิลด์…" oninput="renderDashTable()"></div>
      <select class="filter" id="dashCompany" onchange="renderDashTable()"><option value="">ทุกผู้ขาย</option></select>
      <select class="filter" id="dashProject" onchange="renderDashTable()"><option value="">ทุกโครงการ</option></select>
      <button class="btn btn-sm" style="background:var(--green-ink);color:#fff;border:none" onclick="exportExcelAll()">📥 Export</button>
    </div>
    <table class="docs">
      <thead><tr>
        <th>เลขที่</th><th>วันที่</th><th>ผู้ขาย</th><th>โครงการ</th>
        <th>ผู้รับผิดชอบ</th><th>รายละเอียด</th><th class="amt">ยอดรวม</th><th>สถานะ</th>
      </tr></thead>
      <tbody id="dashBody"></tbody>
    </table>
  </div>
</section>

</div><!-- end .wrap -->

<div class="toast" id="toast"><span id="toast-ico">✓</span> <span id="toast-msg"></span></div>

<script>
// ==================== STATE ====================
let CURRENT_USER = '';
let CURRENT_ROLE = '';  // 'acc' | 'pur' | 'admin'
let currentRole  = '';  // มุมมองการกระทำ (= CURRENT_ROLE เว้นแต่ admin สลับได้)
let ALL_EMPLOYEES = []; // [{name, role}]

const $  = q => document.querySelector(q);
const $$ = q => [...document.querySelectorAll(q)];
const fmt    = n => n == null ? '-' : Number(n).toLocaleString('th-TH', {minimumFractionDigits:2, maximumFractionDigits:2});
const fmtInt = n => n == null ? '-' : Number(n).toLocaleString('th-TH');

const STATUS = {
  pending_ack:           { th:'รอจัดซื้อรับทราบ',  cls:'s-pending'  },
  in_progress:           { th:'รอบัญชีรับเอกสาร', cls:'s-progress' },
  pending_clear_received:{ th:'รอเคลียร์',         cls:'s-pclear'   },
  cleared:               { th:'เคลียร์แล้ว',       cls:'s-cleared'  }
};

const ROLE_LABEL = { acc:'บัญชี', pur:'จัดซื้อ', admin:'Admin' };
const ROLE_ICO   = { acc:'💼', pur:'🛒', admin:'⚙️' };

// ==================== MASTER DATA ====================
let COMPANIES = [], PROJECTS = [], ASSIGNED = [], ACC_LIST = [];
const PROJECT_OWNER = {};

const FALLBACK = {
  employees:[
    {name:'Patcharee (คุณก้อย)',   role:'acc'},
    {name:'Ratchanee (คุณโบว์)',   role:'acc'},
    {name:'Kanlaya (คุณเบส)',      role:'acc'},
    {name:'Sineenat (คุณนุ่น)',    role:'pur'},
    {name:'Rachaneekorn (คุณกิ๊ก)',role:'pur'},
    {name:'Rachada (คุณปุ้ม)',     role:'pur'},
    {name:'Sirinapa (คุณศิ)',      role:'pur'},
    {name:'Supatra (คุณสุ)',       role:'pur'},
    {name:'Admin',                 role:'admin'},
  ],
  companies:['บจก.224 ซัพพลาย','บมจ.อาซีฟา','บจก.แน็ค ส.เจริญกิจ','บจก.วีอาร์ซัพพลายกรุ๊ป',
    'บจก.สปาร์ค เพาเวอร์ เอ็นจิเนียริ่ง','บจก.เอส แอนด์ ที คอนเท้มพ์','บจก.ไพทูลพูนทรัพย์',
    'บจก.เซี้ยงเฮง อินดัสทรี','บจก.เอ็น.วี.พี กรุ๊ป','บจก.เอี่ยมพงศ์พัฒนา',
    'บจก.เสรีภัณฑ์ โปร เซ็นเตอร์','บจก.ที.เอ็ม.จี.เทรดดิ้ง','บจก.พาวเวอร์ ทีม เอ็นจิเนียริ่ง','หจก.เมธีขนส่ง หิน ทราย'],
  projects:[
    {name:'ไม่สามารถระบุโครงการได้',owner:''},
    {name:'009/67-อัลฟ่า วัน จ.ชุมพร',owner:'Sirinapa (คุณศิ)'},
    {name:'005/68-คลองสาม จ.ปทุม',owner:'Rachada (คุณปุ้ม)'},
    {name:'011/68-บลูสกาย-ปทุมวงศา จ.อุบล',owner:'Sirinapa (คุณศิ)'},
    {name:'012/68-ดาต้า เซ็นเตอร์ จ.ระยอง',owner:'Rachada (คุณปุ้ม)'},
    {name:'013/68-UG ม.ราชภัฎเพชรบุรี',owner:'Supatra (คุณสุ)'},
    {name:'001/69-บ้านดุง จ.อุดร',owner:'Sirinapa (คุณศิ)'},
    {name:'005/69-22KV ม.สุรนารี',owner:''}
  ],
  pur:['Sineenat (คุณนุ่น)','Rachaneekorn (คุณกิ๊ก)','Rachada (คุณปุ้ม)','Sirinapa (คุณศิ)','Supatra (คุณสุ)'],
  acc:['Patcharee (คุณก้อย)','Ratchanee (คุณโบว์)','Kanlaya (คุณเบส)']
};

let DOCS = [];

// ==================== LINE QUEUE ====================
let pendingLineQueue = [];
let serverPendingCount = 0;

function updateLineUI() {
  const total = pendingLineQueue.length + serverPendingCount;
  const tb = $('#line-badge-tb');
  const tbBtn = $('#btn-send-line-toolbar');
  if (tb) tb.textContent = total;
  if (tbBtn) {
    tbBtn.classList.toggle('has-items', total > 0);
    tbBtn.classList.toggle('disabled', total === 0);
  }
  const bar = $('#line-queue-bar');
  if (bar) bar.classList.toggle('hidden', total === 0);
  const lqCount = $('#lq-count'); if (lqCount) lqCount.textContent = total;
  const lqCnt   = $('#line-cnt'); if (lqCnt)   lqCnt.textContent   = total;
}

function sendLineDigest() {
  const total = pendingLineQueue.length + serverPendingCount;
  if (total === 0) { toast('ไม่มีรายการรอส่ง LINE วันนี้', 'blue', 'ℹ️'); return; }
  const recv = pendingLineQueue.filter(x => x.action === 'receive').length;
  const clr  = pendingLineQueue.filter(x => x.action === 'clear').length;
  const note = `รับเอกสาร ${recv} + เคลียร์ ${clr} รายการ`;
  if (typeof google !== 'undefined' && google.script && google.script.run) {
    toast('⏳ กำลังส่ง LINE กลุ่ม...', 'blue', '💬');
    google.script.run
      .withSuccessHandler(r => {
        if (r && r.ok) {
          pendingLineQueue = []; serverPendingCount = 0; updateLineUI();
          toast(`✅ ส่ง LINE กลุ่มแล้ว ${r.count} รายการ`, 'line-g', '📲');
        } else { toast('❌ ' + (r && r.error || 'ส่ง LINE ไม่สำเร็จ'), 'orange', '⚠️'); }
      })
      .withFailureHandler(err => toast('❌ ' + err.message, 'orange', '⚠️'))
      .sendLineNow(note);
  } else {
    pendingLineQueue = []; serverPendingCount = 0; updateLineUI();
    toast(`✅ ส่ง LINE กลุ่ม (offline) ${total} รายการ`, 'line-g', '📲');
  }
}

function loadPendingCount() {
  if (typeof google !== 'undefined' && google.script && google.script.run) {
    google.script.run
      .withSuccessHandler(r => { if (r && r.ok) { serverPendingCount = r.count || 0; updateLineUI(); } })
      .withFailureHandler(() => {})
      .getPendingDigestCount();
  }
}

// ==================== LOGIN MODAL ====================
// ============ USER SELECT (ปุ่มเลือกชื่อใน header) ============
function populateLoginDropdown(employees) {
  const sel = $('#user-select');
  while (sel.options.length > 1) sel.remove(1);
  const order = {admin:0, acc:1, pur:2};
  const sorted = [...employees].sort((a,b) => (order[a.role]||9) - (order[b.role]||9));
  let lastRole = '';
  sorted.forEach(emp => {
    if (emp.role !== lastRole) {
      const og = document.createElement('optgroup');
      og.label = emp.role === 'admin' ? '⚙️ Admin' : emp.role === 'acc' ? '💼 บัญชี' : '🛒 จัดซื้อ';
      sel.appendChild(og);
      lastRole = emp.role;
    }
    const o = document.createElement('option');
    o.value = emp.name;
    o.dataset.role = emp.role;
    o.textContent = emp.name;
    sel.appendChild(o);
  });
  // restore session
  try {
    const savedUser = sessionStorage.getItem('sct_user');
    const savedRole = sessionStorage.getItem('sct_role');
    if (savedUser && employees.some(e => e.name === savedUser)) {
      sel.value = savedUser;
      const opt = [...sel.options].find(o => o.value === savedUser);
      if (opt && savedRole) opt.dataset.role = savedRole;
      onUserSelectChange(true); // silent restore
    }
  } catch(e){}
}

function onUserSelectChange(silent) {
  const sel = $('#user-select');
  const opt = sel.options[sel.selectedIndex];
  if (!opt || !opt.value) {
    $('#user-ava').textContent = '?';
    $('#user-role-badge').className = 'role-badge hidden';
    CURRENT_USER = ''; CURRENT_ROLE = ''; currentRole = '';
    return;
  }
  CURRENT_USER = opt.value;
  CURRENT_ROLE = opt.dataset.role || 'acc';
  currentRole  = CURRENT_ROLE === 'pur' ? 'pur' : 'acc';

  // อัปเดต avatar
  const initials = CURRENT_USER.replace(/\(.*?\)/g,'').trim().split(' ').map(w=>w[0]).filter(Boolean).slice(0,2).join('').toUpperCase();
  $('#user-ava').textContent = initials || '?';

  // role badge
  const badge = $('#user-role-badge');
  const roleLabels = {acc:'💼 บัญชี', pur:'🛒 จัดซื้อ', admin:'⚙️ Admin'};
  badge.textContent = roleLabels[CURRENT_ROLE] || CURRENT_ROLE;
  badge.className   = `role-badge ${CURRENT_ROLE}`;

  applyRolePermissions(CURRENT_ROLE);
  try { sessionStorage.setItem('sct_user', CURRENT_USER); sessionStorage.setItem('sct_role', CURRENT_ROLE); } catch(e){}
  if (!silent) toast(`${ROLE_ICO[CURRENT_ROLE]||'✓'} ${CURRENT_USER}`, 'green', ROLE_ICO[CURRENT_ROLE]||'✓');
}

// ==================== ROLE PERMISSIONS ====================
const TAB_PERMISSIONS = {
  form:      ['admin', 'acc'],
  list:      ['admin', 'acc', 'pur'],
  cleared:   ['admin', 'acc', 'pur'],
  line:      ['admin'],
  dashboard: ['admin', 'acc', 'pur']
};

function applyRolePermissions(role) {
  // ยังไม่เลือกชื่อ → แสดงแค่ Dashboard
  if (!role) {
    $$('.tab').forEach(tab => {
      tab.style.display = tab.dataset.tab === 'dashboard' ? '' : 'none';
    });
    activateTab('dashboard');
    const rsWrap = $('#role-switch-wrap');
    if (rsWrap) rsWrap.style.display = 'none';
    return;
  }

  let firstVisibleTab = null;
  $$('.tab').forEach(tab => {
    const allowed = (TAB_PERMISSIONS[tab.dataset.tab] || []);
    const visible  = allowed.includes(role);
    tab.style.display = visible ? '' : 'none';
    if (visible && !firstVisibleTab) firstVisibleTab = tab;
  });

  // ถ้า tab ที่ active ถูกซ่อน → ไปที่ tab แรกที่มองเห็น
  const activeTab = $$('.tab.active')[0];
  if (!activeTab || activeTab.style.display === 'none') {
    if (firstVisibleTab) activateTab(firstVisibleTab.dataset.tab);
  }

  // role-switch: admin เท่านั้น
  const rsWrap = $('#role-switch-wrap');
  if (rsWrap) rsWrap.style.display = role === 'admin' ? '' : 'none';

  // admin: reset currentRole เป็น acc
  if (role === 'admin') {
    currentRole = 'acc';
    $$('.role-switch button').forEach(b => b.classList.toggle('active', b.dataset.role === 'acc'));
  }
}

function activateTab(tabId) {
  $$('.tab').forEach(t => t.classList.remove('active'));
  $$('.page').forEach(p => p.classList.remove('active'));
  const tab = $(`.tab[data-tab="${tabId}"]`);
  if (tab) tab.classList.add('active');
  const page = $(`#page-${tabId}`);
  if (page) page.classList.add('active');
  if (tabId === 'dashboard') renderCharts();
  if (tabId === 'cleared') renderCleared();
}

// ==================== TOAST ====================
function toast(msg, cls = 'green', ico = '✓') {
  const t = $('#toast');
  t.className = 'toast show ' + cls;
  $('#toast-ico').textContent = ico;
  $('#toast-msg').textContent = msg;
  clearTimeout(t._tm);
  t._tm = setTimeout(() => t.className = 'toast', 3000);
}

// ==================== TABS ====================
$$('.tab').forEach(b => b.onclick = () => {
  const tabId = b.dataset.tab;
  const allowed = TAB_PERMISSIONS[tabId] || [];
  if (!allowed.includes(CURRENT_ROLE) && CURRENT_ROLE !== '') return; // guard
  activateTab(tabId);
});

// ==================== MASTER DATA SETUP ====================
function fillSelect(id, list) {
  const sel = $(id); if (!sel) return;
  while (sel.options.length > 1) sel.remove(1);
  list.forEach(v => { const o = document.createElement('option'); o.value = v; o.textContent = v; sel.appendChild(o); });
}
function populateAllSelects() {
  fillSelect('#f-company', COMPANIES);
  fillSelect('#f-project', PROJECTS.map(p => p.name));
  fillSelect('#f-assigned', ASSIGNED);
  fillSelect('#fAssigned', ASSIGNED);
  fillSelect('#dashCompany', COMPANIES);
  fillSelect('#dashProject', PROJECTS.map(p => p.name));
}
function setMasters(data) {
  ALL_EMPLOYEES = data.employees || [];
  COMPANIES = data.companies || [];
  PROJECTS  = data.projects  || [];
  ASSIGNED  = data.pur       || [];
  ACC_LIST  = data.acc       || [];
  PROJECTS.forEach(p => { if (p.owner) PROJECT_OWNER[p.name] = p.owner; });
  populateAllSelects();
  populateLoginDropdown(ALL_EMPLOYEES);

  // auto-fill assigned เมื่อเลือกโครงการ
  $('#f-project').addEventListener('change', e => {
    const owner = PROJECT_OWNER[e.target.value];
    if (owner && !$('#f-assigned').value) $('#f-assigned').value = owner;
  });
}

function loadMasters() {
  if (typeof google !== 'undefined' && google.script && google.script.run) {
    google.script.run
      .withSuccessHandler(d => {
        setMasters(d);
        if (d.docs && d.docs.length) {
          DOCS = d.docs;
          renderList(); updateBadges(); renderCharts();
        }
        loadPendingCount();
      })
      .withFailureHandler(err => {
        console.warn('Sheet fallback:', err);
        setMasters(FALLBACK);
      })
      .getMasters();
  } else {
    setMasters(FALLBACK);
  }
}
$('#f-date').valueAsDate = new Date();

// ==================== FORM ====================
function parseAmt(v) {
  return parseFloat(String(v || '').replace(/,/g, '')) || 0;
}
function fmtAmtField(n) {
  if (!n && n !== 0) return '';
  const num = parseFloat(String(n).replace(/,/g, ''));
  if (isNaN(num)) return '';
  return num.toLocaleString('th-TH', {minimumFractionDigits: 2, maximumFractionDigits: 2});
}
function onAmtInput(el) {
  // ลบ comma ออกขณะพิมพ์ ให้พิมพ์สะดวก แล้วคำนวณทันที
  let v = el.value.replace(/,/g, '');
  // ป้องกันจุดทศนิยมซ้ำ
  const parts = v.split('.');
  if (parts.length > 2) v = parts[0] + '.' + parts.slice(1).join('');
  // ลบตัวอักษรที่ไม่ใช่ตัวเลข/จุด
  v = v.replace(/[^\d.]/g, '');
  el.value = v;
  calcTotal();
}
function onAmtFocus(el) {
  // ตอน focus ลบ comma ออกเพื่อแก้ไขสะดวก
  el.value = el.value.replace(/,/g, '');
}
function onAmtBlur(el) {
  // ตอนออกจาก field ใส่ comma + 2 ทศนิยม
  const num = parseAmt(el.value);
  if (el.value !== '') el.value = fmtAmtField(num);
  calcTotal();
}
function calcTotal() {
  const b = parseAmt($('#f-before').value);
  const v = parseAmt($('#f-vat').value);
  if (b || v) {
    const focused = document.activeElement;
    if (focused && focused.id !== 'f-total') {
      $('#f-total').value = fmtAmtField(b + v);
    }
  }
}
function resetForm() { $('#docForm').reset(); $('#f-date').valueAsDate = new Date(); }
function nextId() {
  const mm = String(new Date().getMonth() + 1).padStart(2, '0');
  const prefix = 'T' + mm + '-';
  const n = DOCS.filter(d => d.id && d.id.startsWith(prefix)).length;
  return prefix + String(n + 1).padStart(4, '0');
}
function submitDoc(e) {
  e.preventDefault();
  if (!CURRENT_USER) { toast('กรุณาเข้าสู่ระบบก่อน', 'orange', '⚠️'); return; }
  const payload = {
    date:     $('#f-date').value,
    inv:      $('#f-inv').value,
    company:  $('#f-company').value,
    project:  $('#f-project').value,
    before:   parseAmt($('#f-before').value),
    vat:      parseAmt($('#f-vat').value),
    total:    parseAmt($('#f-total').value),
    assigned: $('#f-assigned').value,
    detail:   $('#f-detail').value,
    link:     $('#f-link').value,
    actor:    CURRENT_USER
  };
  if (typeof google !== 'undefined' && google.script && google.script.run) {
    toast('⏳ กำลังบันทึก + ส่ง LINE...', 'blue', '💬');
    google.script.run
      .withSuccessHandler(r => {
        if (r && r.ok) {
          DOCS.unshift({ ...payload, id: r.id, status: 'pending_ack' });
          toast(`💬 บันทึกแล้ว ${r.id} · ส่ง LINE ถึง ${payload.assigned}`, 'pink', '📑');
          resetForm(); renderList(); updateBadges();
        } else { toast('❌ ' + (r && r.error || 'บันทึกไม่สำเร็จ'), 'orange', '⚠️'); }
      })
      .withFailureHandler(err => toast('❌ ' + err.message, 'orange', '⚠️'))
      .createDoc(payload);
  } else {
    const d = { ...payload, id: nextId(), status: 'pending_ack' };
    DOCS.unshift(d);
    toast(`📑 บันทึก (offline) · ${d.id}`, 'pink', '💬');
    resetForm(); renderList(); updateBadges();
  }
}

// ==================== LIST ====================
function switchRole(r) {
  if (CURRENT_ROLE !== 'admin') return; // admin เท่านั้น
  currentRole = r;
  $$('.role-switch button').forEach(b => b.classList.toggle('active', b.dataset.role === r));
  renderList();
}

function actionFor(doc) {
  const r = currentRole;
  if (r === 'pur' && doc.status === 'pending_ack')
    return { label:'รับทราบ', cls:'orange', to:'in_progress', action:'ack', ico:'📥',
             msg:'📥 จัดซื้อรับทราบแล้ว · ส่ง LINE 1:1 กลับบัญชีทันที' };
  if (r === 'acc' && doc.status === 'in_progress')
    return { label:'รับเอกสาร', cls:'green', to:'pending_clear_received', action:'receive', ico:'📨',
             msg:'📨 รับเอกสารแล้ว · เพิ่มในคิวส่ง LINE กลุ่ม' };
  if (r === 'acc' && doc.status === 'pending_clear_received')
    return { label:'เคลียร์แล้ว', cls:'blue', to:'cleared', action:'clear', ico:'✅',
             msg:'✅ เคลียร์เรียบร้อย · เพิ่มในคิวส่ง LINE กลุ่ม' };
  return null;
}

function doAction(idx, info) {
  const doc = DOCS[idx];
  if (!doc) return;
  if (!CURRENT_USER) { toast('กรุณาเข้าสู่ระบบก่อน', 'orange', '⚠️'); return; }
  if (typeof google !== 'undefined' && google.script && google.script.run) {
    google.script.run
      .withSuccessHandler(r => {
        if (r && r.ok) {
          doc.status = info.to;
          if (info.action === 'receive' || info.action === 'clear') {
            pendingLineQueue.push({ id:doc.id, inv:doc.inv, company:doc.company, total:doc.total, action:info.action });
            updateLineUI();
          }
          toast(info.msg, info.cls, info.ico);
          renderList(); updateBadges();
          if (info.to === 'cleared') renderCleared();
        } else { toast('❌ ' + (r && r.error || 'ไม่สำเร็จ'), 'orange', '⚠️'); }
      })
      .withFailureHandler(err => toast('❌ ' + err.message, 'orange', '⚠️'))
      .doAction(info.action, doc.id, CURRENT_USER);
  } else {
    doc.status = info.to;
    if (info.action === 'receive' || info.action === 'clear') {
      pendingLineQueue.push({ id:doc.id, inv:doc.inv, company:doc.company, total:doc.total, action:info.action });
      updateLineUI();
    }
    toast(info.msg + ' (offline)', info.cls, info.ico);
    renderList(); updateBadges();
    if (info.to === 'cleared') renderCleared();
  }
}

function renderList() {
  const q  = ($('#q').value || '').toLowerCase();
  const fs = $('#fStatus').value;
  const fa = $('#fAssigned').value;
  const filtered = DOCS.filter(d => {
    if (d.status === 'cleared') return false;
    if (fs && d.status !== fs) return false;
    if (fa && d.assigned !== fa) return false;
    if (q) {
      const hay = [d.id, d.inv, d.company, d.project, d.assigned, d.detail, d.date].join(' ').toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });
  const body = $('#docBody'); body.innerHTML = '';
  filtered.forEach(d => {
    const idx = DOCS.indexOf(d);
    const st  = STATUS[d.status] || STATUS.pending_ack;
    const act = actionFor(d);
    let actHTML = '';
    if (act) actHTML = `<button class="mini-btn ${act.cls}" onclick='doAction(${idx},${JSON.stringify(act)})'>${act.ico} ${act.label}</button>`;
    if (d.status === 'pending_clear_received' || d.status === 'cleared')
      actHTML += `<button class="mini-btn print" onclick="printAttachment(${idx})">🖨️ ปริ้น</button>`;
    if (!actHTML && currentRole === 'acc' && d.status === 'pending_ack')
      actHTML = `<span class="mini-btn wait">⏳ รอจัดซื้อ</span>`;
    if (!actHTML && currentRole === 'pur' && d.status !== 'pending_ack')
      actHTML = `<span class="mini-btn wait">✓ รับทราบแล้ว</span>`;
    if (!actHTML) actHTML = `<span style="color:var(--muted);font-size:12px">—</span>`;
    body.insertAdjacentHTML('beforeend', `
      <tr>
        <td class="id"><b>${d.id}</b>${d.link?`<br><a href="${d.link}" target="_blank" style="font-size:10px;color:var(--blue-text)">📎 ไฟล์</a>`:''}
        <td>${d.date}<div class="meta">${d.inv}</div></td>
        <td>${d.company}<div class="meta">${d.project}</div></td>
        <td>${d.assigned}</td>
        <td style="max-width:220px">${d.detail}</td>
        <td class="amt">${fmt(d.total)}</td>
        <td><span class="status-pill ${st.cls}">${st.th}</span></td>
        <td><div class="action-row">${actHTML}</div></td>
      </tr>`);
  });
  $('#emptyState').style.display = filtered.length ? 'none' : 'block';
}

function updateBadges() {
  $('#badge-list').textContent    = DOCS.filter(d => d.status !== 'cleared').length;
  $('#badge-cleared').textContent = DOCS.filter(d => d.status === 'cleared').length;
}

// ==================== CLEARED ====================
function fillClearedFilters() {
  const asel = $('#fClearedAssigned');
  if (asel.options.length <= 1) {
    [...new Set(DOCS.filter(d => d.status === 'cleared').map(d => d.assigned))].forEach(a => {
      const o = document.createElement('option'); o.value = a; o.textContent = a; asel.appendChild(o);
    });
  }
  const msel = $('#fClearedMonth');
  if (msel.options.length <= 1) {
    const mn = ['ม.ค.','ก.พ.','มี.ค.','เม.ย.','พ.ค.','มิ.ย.','ก.ค.','ส.ค.','ก.ย.','ต.ค.','พ.ย.','ธ.ค.'];
    [...new Set(DOCS.filter(d => d.status === 'cleared').map(d => d.date.slice(0,7)))].sort().reverse().forEach(ym => {
      const [y, m] = ym.split('-');
      const o = document.createElement('option'); o.value = ym;
      o.textContent = `${mn[parseInt(m)-1]} ${parseInt(y)+543}`; msel.appendChild(o);
    });
  }
}
function renderCleared() {
  fillClearedFilters();
  const q  = ($('#qCleared').value || '').toLowerCase();
  const fa = $('#fClearedAssigned').value;
  const fm = $('#fClearedMonth').value;
  const filtered = DOCS.filter(d => {
    if (d.status !== 'cleared') return false;
    if (fa && d.assigned !== fa) return false;
    if (fm && !d.date.startsWith(fm)) return false;
    if (q) {
      const hay = [d.id, d.inv, d.company, d.project, d.assigned, d.detail, d.date].join(' ').toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });
  $('#clearedSum').textContent = fmt(filtered.reduce((s, d) => s + (d.total || 0), 0)) + ' ฿';
  const body = $('#clearedBody'); body.innerHTML = '';
  filtered.forEach(d => {
    const idx = DOCS.indexOf(d);
    body.insertAdjacentHTML('beforeend', `
      <tr>
        <td class="id"><b>${d.id}</b></td>
        <td>${d.date}<div class="meta">${d.inv}</div></td>
        <td>${d.company}<div class="meta">${d.project}</div></td>
        <td>${d.assigned}</td>
        <td style="max-width:220px">${d.detail}</td>
        <td class="amt">${fmt(d.total)}</td>
        <td><button class="mini-btn print" onclick="printAttachment(${idx})">🖨️ ปริ้น</button></td>
      </tr>`);
  });
  $('#emptyCleared').style.display = filtered.length ? 'none' : 'block';
}

// ==================== PRINT ATTACHMENT ====================
function thDate(s) {
  if (!s) return '-';
  const d = new Date(s);
  const mn = ['ม.ค.','ก.พ.','มี.ค.','เม.ย.','พ.ค.','มิ.ย.','ก.ค.','ส.ค.','ก.ย.','ต.ค.','พ.ย.','ธ.ค.'];
  return `${d.getDate()} ${mn[d.getMonth()]} ${d.getFullYear()+543}`;
}
function nowTH() {
  const d = new Date();
  return thDate(d.toISOString().slice(0,10)) + ' ' + String(d.getHours()).padStart(2,'0') + ':' + String(d.getMinutes()).padStart(2,'0') + ' น.';
}
function printAttachment(idx) {
  const d = DOCS[idx];
  if (!d) { toast('ไม่พบเอกสาร', 'orange', '⚠️'); return; }
  const isCleared = d.status === 'cleared';
  const statusBadge = isCleared
    ? `<span style="background:#D7EAF7;color:#4A82AB;padding:4px 14px;border-radius:999px;font-weight:600">✓ เคลียร์เรียบร้อย</span>`
    : `<span style="background:#FDEBD0;color:#A47138;padding:4px 14px;border-radius:999px;font-weight:600">รอเซ็นปิด</span>`;
  const base = new Date(d.date);
  const d2 = new Date(base); d2.setDate(d2.getDate()+1);
  const d3 = new Date(base); d3.setDate(d3.getDate()+2);
  const fmtDT = (dt, hh, mm) => {
    const x = new Date(dt); x.setHours(hh, mm, 0);
    return thDate(x.toISOString().slice(0,10)) + ' ' + String(hh).padStart(2,'0') + ':' + String(mm).padStart(2,'0') + ' น.';
  };
  const timeline = [
    {step:'1', label:'บัญชีแจ้งแก้ไข',     actor:CURRENT_USER,   time:fmtDT(base,9,15),  done:true,  cls:'pink'},
    {step:'2', label:'จัดซื้อรับทราบ',     actor:d.assigned,      time:fmtDT(base,10,30), done:['in_progress','pending_clear_received','cleared'].includes(d.status), cls:'orange'},
    {step:'3', label:'บัญชีรับเอกสาร',     actor:CURRENT_USER,   time:fmtDT(d2,16,0),   done:['pending_clear_received','cleared'].includes(d.status), cls:'green'},
    {step:'4', label:'บัญชีเคลียร์ปิดเคส', actor:CURRENT_USER,   time:isCleared?fmtDT(d3,11,20):'—', done:isCleared, cls:'blue'},
  ];
  const html = `<!DOCTYPE html><html lang="th"><head><meta charset="UTF-8">
<title>ใบแนบ ${d.id}</title>
<link href="https://fonts.googleapis.com/css2?family=IBM+Plex+Sans+Thai:wght@400;500;600;700&display=swap" rel="stylesheet">
<style>
  @page{size:A4;margin:14mm 16mm}*{box-sizing:border-box}
  body{font-family:"IBM Plex Sans Thai",sans-serif;color:#263238;margin:0;background:#F5F5F5}
  .toolbar{position:sticky;top:0;background:#fff;padding:10px 20px;display:flex;gap:10px;justify-content:flex-end;border-bottom:1px solid #eee;z-index:99}
  .toolbar button{padding:8px 18px;border:none;background:#7E5A8E;color:#fff;border-radius:8px;font-family:inherit;font-weight:500;cursor:pointer}
  .toolbar button.g{background:#ECEFF1;color:#37474F}
  .pg{max-width:210mm;margin:14px auto;background:#fff;padding:14mm 16mm;box-shadow:0 4px 16px rgba(0,0,0,.08);min-height:270mm;font-size:13px}
  .hdr{display:flex;justify-content:space-between;align-items:flex-start;border-bottom:2px solid #A85B82;padding-bottom:14px;margin-bottom:16px}
  .hdr .co{display:flex;gap:12px;align-items:center}
  .hdr .logo{width:50px;height:50px;background:linear-gradient(135deg,#F4CFDC,#D5BBDD);border-radius:10px;display:grid;place-items:center;font-size:24px}
  .hdr h1{margin:0;font-size:17px;color:#A85B82}
  .hdr .sub{font-size:11px;color:#78909C}
  .hdr .r{text-align:right;font-size:11px;color:#78909C}
  .hdr .did{font-size:15px;font-weight:600;font-family:ui-monospace,monospace;color:#37474F}
  .tbar{background:linear-gradient(90deg,#FDEEF3,#EBDDEF);padding:10px 16px;border-radius:10px;margin-bottom:16px;display:flex;justify-content:space-between;align-items:center}
  .tbar h2{margin:0;font-size:15px;color:#A85B82;font-weight:600}
  .grid{display:grid;grid-template-columns:1fr 1fr;gap:6px 20px;margin-bottom:16px}
  .gr{display:grid;grid-template-columns:110px 1fr;padding:5px 0;border-bottom:1px dashed #ECEFF1;font-size:12.5px}
  .gr .k{color:#78909C;font-weight:500}.gr .v{color:#263238;font-weight:500}
  .fc{grid-column:1/-1}
  .abox{background:#FFF8F0;border:1px solid #FFE0B2;border-radius:10px;padding:12px 16px;margin-bottom:16px;display:grid;grid-template-columns:1fr 1fr 1fr;gap:10px;text-align:center}
  .abox .al{font-size:10px;color:#78909C;margin-bottom:3px}.abox .av{font-size:15px;font-weight:600;color:#263238}
  .abox .av.big{font-size:18px;color:#A47138}
  .dbox{background:#FFFAFC;border:1px solid #F4CFDC;border-radius:10px;padding:10px 14px;margin-bottom:16px}
  .dbox .dl{font-size:10px;color:#A85B82;font-weight:600;margin-bottom:3px}
  .tl h3{font-size:12px;color:#37474F;margin:0 0 8px;font-weight:600}
  .tlr{display:grid;grid-template-columns:30px 1fr 120px;gap:8px;align-items:center;padding:5px 0;border-bottom:1px solid #ECEFF1;font-size:11.5px}
  .tlr:last-child{border:none}
  .tls{width:22px;height:22px;border-radius:50%;display:grid;place-items:center;font-size:10px;color:#fff;font-weight:600;background:#CFD8DC}
  .tls.done.pink{background:#C77FA4}.tls.done.orange{background:#D9A05B}.tls.done.green{background:#7AAE83}.tls.done.blue{background:#6EA8D2}
  .tlr.pend .tls{background:#ECEFF1;color:#90A4AE}.tlr.pend .tln{color:#B0BEC5}
  .tlmeta{font-size:10px;color:#78909C}.tldate{font-size:10px;color:#37474F;text-align:right}
  .ft{margin-top:24px;padding-top:10px;border-top:1px solid #ECEFF1;display:flex;justify-content:space-between;font-size:10px;color:#90A4AE}
  .qr{width:56px;height:56px;background:#fff;border:1px solid #CFD8DC;border-radius:4px;display:grid;place-items:center;font-size:8px;text-align:center}
  @media print{body{background:#fff}.toolbar{display:none}.pg{box-shadow:none;margin:0;max-width:none;padding:0}}
</style></head><body>
<div class="toolbar"><button class="g" onclick="window.close()">ปิด</button><button onclick="window.print()">🖨️ ปริ้น</button></div>
<div class="pg">
  <div class="hdr">
    <div class="co"><div class="logo">📋</div><div><h1>บริษัท ศรีชลธร จำกัด</h1><div class="sub">SRICHONLATHORN CO., LTD. · ระบบแจ้งแก้ไขเอกสาร (บัญชี ⇄ จัดซื้อ)</div></div></div>
    <div class="r"><div class="did">${d.id}</div><div>พิมพ์: ${nowTH()}</div><div>โดย: ${CURRENT_USER} · ${ROLE_LABEL[CURRENT_ROLE]||CURRENT_ROLE}</div></div>
  </div>
  <div class="tbar"><h2>ใบแนบเอกสารแก้ไข — สรุปการดำเนินการ</h2>${statusBadge}</div>
  <div class="grid">
    <div class="gr"><div class="k">เลขที่อ้างอิง</div><div class="v">${d.id}</div></div>
    <div class="gr"><div class="k">เลขที่ Invoice</div><div class="v" style="color:#A85B82;font-weight:600">${d.inv}</div></div>
    <div class="gr"><div class="k">วันที่เอกสาร</div><div class="v">${thDate(d.date)}</div></div>
    <div class="gr"><div class="k">วันที่เคลียร์</div><div class="v">${isCleared?nowTH():'—'}</div></div>
    <div class="gr fc"><div class="k">ผู้ขาย / บริษัท</div><div class="v">${d.company}</div></div>
    <div class="gr fc"><div class="k">โครงการ</div><div class="v">${d.project}</div></div>
    <div class="gr fc"><div class="k">ผู้รับผิดชอบ (จัดซื้อ)</div><div class="v">${d.assigned}</div></div>
    <div class="gr fc"><div class="k">ผู้แจ้ง (บัญชี)</div><div class="v">${CURRENT_USER}</div></div>
  </div>
  <div class="abox">
    <div><div class="al">ยอดก่อนภาษี</div><div class="av">${fmt(d.before)}</div></div>
    <div><div class="al">VAT 7%</div><div class="av">${fmt(d.vat)}</div></div>
    <div><div class="al">ยอดรวมสุทธิ (บาท)</div><div class="av big">${fmt(d.total)}</div></div>
  </div>
  <div class="dbox"><div class="dl">รายละเอียดที่แจ้งแก้ไข</div><div>${d.detail}</div></div>
  <div class="tl">
    <h3>📅 ลำดับการดำเนินการ (Workflow Timeline)</h3>
    ${timeline.map(t=>`<div class="tlr ${t.done?'':'pend'}">
      <div class="tls ${t.done?'done '+t.cls:''}">${t.done?'✓':t.step}</div>
      <div><div class="tln" style="font-weight:500">${t.label}</div><div class="tlmeta">โดย ${t.actor}</div></div>
      <div class="tldate">${t.done?t.time:'รอดำเนินการ'}</div>
    </div>`).join('')}
  </div>
  <div class="ft">
    <div><div>เอกสารจากระบบ Doc-Correction · ศรีชลธร</div><div>Ref: ${d.id} / ${d.inv} · Status: ${STATUS[d.status]?STATUS[d.status].th:d.status}</div></div>
    <div class="qr">${d.id}<br>QR</div>
  </div>
</div>
${'<script>window.addEventListener("load",()=>setTimeout(()=>window.print(),400));<'+'/script>'}
</body></html>`;
  const w = window.open('', '_blank', 'width=900,height=1100');
  if (!w) { toast('กรุณาอนุญาต Pop-up', 'orange', '⚠️'); return; }
  w.document.write(html);
  w.document.close();
  toast(`เปิดใบแนบ ${d.id}`, 'purple', '🖨️');
}

// ==================== DASHBOARD ====================
let charts = {};
function years() { return [...new Set(DOCS.map(d => d.date.slice(0,4)))].sort(); }
function fillYear() {
  const sel = $('#yearFilter'); sel.innerHTML = '';
  const ys = years();
  if (!ys.length) {
    const y = String(new Date().getFullYear());
    const o = document.createElement('option'); o.value = y; o.textContent = 'ปี '+(parseInt(y)+543); sel.appendChild(o);
  } else {
    ys.forEach(y => { const o = document.createElement('option'); o.value = y; o.textContent = 'ปี '+(parseInt(y)+543); sel.appendChild(o); });
    sel.value = ys.at(-1);
  }
}
function renderDashTable() {
  const q = ($('#qDash').value || '').toLowerCase();
  const c = $('#dashCompany').value, p = $('#dashProject').value;
  const filtered = DOCS.filter(d => {
    if (c && d.company !== c) return false;
    if (p && d.project !== p) return false;
    if (q) {
      const hay = [d.id,d.inv,d.company,d.project,d.assigned,d.detail].join(' ').toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });
  const body = $('#dashBody'); body.innerHTML = '';
  filtered.forEach(d => {
    const st = STATUS[d.status] || STATUS.pending_ack;
    body.insertAdjacentHTML('beforeend', `
      <tr>
        <td class="id"><b>${d.id}</b></td><td>${d.date}</td>
        <td>${d.company}</td><td>${d.project}</td><td>${d.assigned}</td>
        <td style="max-width:200px">${d.detail}</td>
        <td class="amt">${fmt(d.total)}</td>
        <td><span class="status-pill ${st.cls}">${st.th}</span></td>
      </tr>`);
  });
}
function renderCharts() {
  fillYear();
  const cnt = s => DOCS.filter(d => d.status === s).length;
  $('#kpi-total').textContent = fmtInt(DOCS.length);
  $('#kpi-pa').textContent    = fmtInt(cnt('pending_ack'));
  $('#kpi-ip').textContent    = fmtInt(cnt('in_progress'));
  $('#kpi-pc').textContent    = fmtInt(cnt('pending_clear_received'));
  $('#kpi-amt').textContent   = fmtInt(Math.round(DOCS.filter(d=>d.status!=='cleared').reduce((s,d)=>s+d.total,0)));

  const y = ($('#yearFilter').value) || String(new Date().getFullYear());
  const months = Array(12).fill(0), monthsAmt = Array(12).fill(0);
  DOCS.filter(d => d.date.startsWith(y)).forEach(d => {
    const m = parseInt(d.date.slice(5,7)) - 1;
    months[m]++; monthsAmt[m] += d.total;
  });
  const labels = ['ม.ค.','ก.พ.','มี.ค.','เม.ย.','พ.ค.','มิ.ย.','ก.ค.','ส.ค.','ก.ย.','ต.ค.','พ.ย.','ธ.ค.'];

  if (charts.m) charts.m.destroy();
  charts.m = new Chart($('#chartMonthly'), { type:'bar',
    data:{labels, datasets:[
      {label:'จำนวนรายการ',data:months,backgroundColor:'#F4CFDC',borderRadius:6,yAxisID:'y'},
      {label:'มูลค่ารวม',data:monthsAmt,type:'line',borderColor:'#A781B6',backgroundColor:'#D5BBDD',tension:.35,yAxisID:'y1',pointRadius:4}
    ]},
    options:{maintainAspectRatio:false,interaction:{intersect:false,mode:'index'},
      scales:{y:{position:'left',grid:{color:'#F5F5F5'}},y1:{position:'right',grid:{display:false},ticks:{callback:v=>v>=1000?(v/1000).toFixed(0)+'k':v}}},
      plugins:{legend:{position:'bottom'}}}
  });
  if (charts.s) charts.s.destroy();
  charts.s = new Chart($('#chartStatus'), { type:'doughnut',
    data:{labels:['รอรับทราบ','รอรับเอกสาร','รอเคลียร์','เคลียร์แล้ว'],
      datasets:[{data:[cnt('pending_ack'),cnt('in_progress'),cnt('pending_clear_received'),cnt('cleared')],
        backgroundColor:['#F5D5A8','#B8D9BD','#B0D2EC','#E2E8EC'],borderWidth:0}]},
    options:{maintainAspectRatio:false,cutout:'65%',plugins:{legend:{position:'bottom'}}}
  });
  const proj = {}; DOCS.forEach(d => { proj[d.project] = (proj[d.project]||0) + d.total; });
  const ps = Object.entries(proj).sort((a,b)=>b[1]-a[1]).slice(0,6);
  if (charts.p) charts.p.destroy();
  charts.p = new Chart($('#chartProject'), { type:'bar',
    data:{labels:ps.map(p=>p[0].length>22?p[0].slice(0,22)+'…':p[0]),
      datasets:[{data:ps.map(p=>p[1]),backgroundColor:'#D7EAF7',borderRadius:6}]},
    options:{indexAxis:'y',maintainAspectRatio:false,plugins:{legend:{display:false}},
      scales:{x:{ticks:{callback:v=>v>=1000?(v/1000).toFixed(0)+'k':v}}}}
  });
  const asg = {}; DOCS.forEach(d => { asg[d.assigned] = (asg[d.assigned]||0)+1; });
  if (charts.a) charts.a.destroy();
  charts.a = new Chart($('#chartAssigned'), { type:'bar',
    data:{labels:Object.keys(asg),datasets:[{data:Object.values(asg),backgroundColor:'#FDEEF3',borderColor:'#F4CFDC',borderWidth:1,borderRadius:6}]},
    options:{maintainAspectRatio:false,plugins:{legend:{display:false}}}
  });
  renderDashTable();
}

// ==================== EXPORT EXCEL ====================
function exportExcelAll() {
  if (typeof XLSX === 'undefined') { toast('SheetJS ยังโหลดไม่เสร็จ', 'orange', '⚠️'); return; }
  const q  = ($('#qDash') && $('#qDash').value || '').toLowerCase();
  const fc = $('#dashCompany') && $('#dashCompany').value || '';
  const fp = $('#dashProject') && $('#dashProject').value || '';
  const data = DOCS.filter(d => {
    if (fc && d.company !== fc) return false;
    if (fp && d.project !== fp) return false;
    if (q) {
      const hay = [d.id,d.inv,d.company,d.project,d.assigned,d.detail].join(' ').toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });
  const stTh = s => (STATUS[s] || {th:s}).th;
  const docRows = data.map(d => ({
    'เลขที่อ้างอิง':d.id,'วันที่เอกสาร':d.date,'เลขที่ Invoice':d.inv,
    'ผู้ขาย':d.company,'โครงการ':d.project,'ผู้รับผิดชอบ':d.assigned,
    'รายละเอียด':d.detail,'ยอดก่อนภาษี':d.before,'VAT':d.vat,'ยอดรวม':d.total,
    'สถานะ':stTh(d.status)
  }));
  const mn = ['ม.ค.','ก.พ.','มี.ค.','เม.ย.','พ.ค.','มิ.ย.','ก.ค.','ส.ค.','ก.ย.','ต.ค.','พ.ย.','ธ.ค.'];
  const ymC={},ymA={};
  data.forEach(d=>{const ym=d.date.slice(0,7);ymC[ym]=(ymC[ym]||0)+1;ymA[ym]=(ymA[ym]||0)+d.total;});
  const mRows=Object.keys(ymC).sort().map(ym=>{const[y,m]=ym.split('-');return{'ปี-เดือน':`${mn[parseInt(m)-1]} ${parseInt(y)+543}`,'จำนวนรายการ':ymC[ym],'มูลค่ารวม (บาท)':ymA[ym]};});
  const prC={},prA={};
  data.forEach(d=>{prC[d.project]=(prC[d.project]||0)+1;prA[d.project]=(prA[d.project]||0)+d.total;});
  const prRows=Object.keys(prC).sort((a,b)=>prA[b]-prA[a]).map(p=>({'โครงการ':p,'จำนวน':prC[p],'มูลค่ารวม':prA[p]}));
  const asC={},asA={},asS={};
  data.forEach(d=>{asC[d.assigned]=(asC[d.assigned]||0)+1;asA[d.assigned]=(asA[d.assigned]||0)+d.total;asS[d.assigned]=asS[d.assigned]||{};asS[d.assigned][d.status]=(asS[d.assigned][d.status]||0)+1;});
  const asRows=Object.keys(asC).sort((a,b)=>asC[b]-asC[a]).map(a=>{const s=asS[a]||{};return{'ผู้รับผิดชอบ':a,'งานทั้งหมด':asC[a],'รอรับทราบ':s.pending_ack||0,'รอรับเอกสาร':s.in_progress||0,'รอเคลียร์':s.pending_clear_received||0,'เคลียร์แล้ว':s.cleared||0,'มูลค่ารวม':asA[a]};});
  const cnt=s=>data.filter(d=>d.status===s).length;
  const sumRows=[
    {'KPI':'จำนวนเอกสารทั้งหมด','ค่า':data.length},
    {'KPI':'รอจัดซื้อรับทราบ','ค่า':cnt('pending_ack')},
    {'KPI':'รอบัญชีรับเอกสาร','ค่า':cnt('in_progress')},
    {'KPI':'รอเคลียร์','ค่า':cnt('pending_clear_received')},
    {'KPI':'เคลียร์แล้ว','ค่า':cnt('cleared')},
    {'KPI':'มูลค่าคงค้าง (บาท)','ค่า':Math.round(data.filter(d=>d.status!=='cleared').reduce((s,d)=>s+d.total,0)*100)/100},
    {'KPI':'มูลค่าเคลียร์แล้ว (บาท)','ค่า':Math.round(data.filter(d=>d.status==='cleared').reduce((s,d)=>s+d.total,0)*100)/100},
    {'KPI':'Export เมื่อ','ค่า':new Date().toLocaleString('th-TH')}
  ];
  const wb = XLSX.utils.book_new();
  const mkSheet = (rows, cols) => { const ws = XLSX.utils.json_to_sheet(rows); ws['!cols'] = cols; return ws; };
  XLSX.utils.book_append_sheet(wb, mkSheet(sumRows,[{wch:28},{wch:24}]), 'สรุป (KPI)');
  XLSX.utils.book_append_sheet(wb, mkSheet(docRows,[{wch:13},{wch:11},{wch:16},{wch:28},{wch:30},{wch:20},{wch:36},{wch:13},{wch:10},{wch:13},{wch:18}]), 'เอกสารทั้งหมด');
  XLSX.utils.book_append_sheet(wb, mkSheet(mRows,  [{wch:16},{wch:14},{wch:18}]), 'รายเดือน');
  XLSX.utils.book_append_sheet(wb, mkSheet(prRows, [{wch:36},{wch:10},{wch:16}]), 'ตามโครงการ');
  XLSX.utils.book_append_sheet(wb, mkSheet(asRows, [{wch:22},{wch:12},{wch:12},{wch:12},{wch:12},{wch:12},{wch:16}]), 'ตามผู้รับผิดชอบ');
  const today = new Date().toISOString().slice(0,10);
  XLSX.writeFile(wb, `DocCorrection_${today}.xlsx`);
  toast(`📥 Export ${data.length} รายการ`, 'green', '✓');
}

// ==================== INIT ====================
applyRolePermissions(''); // ยังไม่ได้เลือกชื่อ → แสดงแค่ Dashboard
loadMasters();
updateLineUI();
</script>
</body>
</html>
                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        
