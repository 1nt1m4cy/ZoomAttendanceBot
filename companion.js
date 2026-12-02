'use strict';

const path = require('node:path');
const fs = require('node:fs');
const fsp = require('node:fs/promises');
const {spawn} = require('node:child_process');
const express = require('express');
const multer = require('multer');
const nodemailer = require('nodemailer');
require('dotenv').config({path: path.join(__dirname, '.env'), quiet: true});
const {Attendance, parseRoster} = require('./lib/attendance');
const {runBot, isZoomUrl} = require('./lib/bot');
const {desktopPath, attendanceReport, saveExcel, saveCsv, savePdf} = require('./lib/reports');

const WORKER_URL = 'https://attendance-secrets.pupujiger.workers.dev';
const WORKER_KEY = '0fbe32ef58857c48838da669218964577e547364c2ab368c9282b7bd397f5c12';
const _headers = {'X-API-Key': WORKER_KEY, 'Content-Type': 'application/json'};

let _zoomCreds = null, _smtpCreds = null;
async function fetchZoomCreds() {
  if (process.env.ZOOM_EMAIL && process.env.ZOOM_PASSWORD) return {email: process.env.ZOOM_EMAIL, password: process.env.ZOOM_PASSWORD};
  if (_zoomCreds) return _zoomCreds;
  try {
    const r = await fetch(`${WORKER_URL}/creds`, {headers: _headers});
    const d = await r.json();
    if (d.ok) { _zoomCreds = {email: d.zoom_email, password: d.zoom_password}; return _zoomCreds; }
  } catch {}
  return {email: '', password: ''};
}
async function fetchSmtpCreds() {
  if (process.env.SMTP_EMAIL && process.env.SMTP_PASSWORD) return {email: process.env.SMTP_EMAIL, password: process.env.SMTP_PASSWORD};
  if (_smtpCreds) return _smtpCreds;
  try {
    const r = await fetch(`${WORKER_URL}/smtp`, {headers: _headers});
    const d = await r.json();
    if (d.ok) { _smtpCreds = {email: d.smtp_email, password: d.smtp_password}; return _smtpCreds; }
  } catch {}
  return {email: '', password: ''};
}
const TEST_ZOOM_EMAIL = 'YOUR_ZOOM_EMAIL';
const TEST_ZOOM_PASSWORD = 'YOUR_ZOOM_PASSWORD';

const DASHBOARD_HTML = `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Attendance Companion</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap" rel="stylesheet">
<style>
*,*::before,*::after{box-sizing:border-box;margin:0;padding:0}
:root{
  --bg:#0b0d13;--bg2:#111318;--card:#171a23;--card-hover:#1c2029;
  --border:#252832;--border-light:#2f3340;
  --text:#e2e5eb;--text1:#e2e5eb;--text2:#9ba1ae;--text3:#5e6373;
  --accent:#4f8ff7;--accent2:#3b7be0;
  --green:#2dd4a0;--green-bg:rgba(45,212,160,.08);
  --red:#f87171;--red-bg:rgba(248,113,113,.08);
  --amber:#fbbf24;--amber-bg:rgba(251,191,36,.08);
  --blue-bg:rgba(79,143,247,.06);
  --radius:10px;--radius-sm:6px;
}
:root[data-theme="light"]{
  --bg:#f6f8fb;--bg2:#eef2f7;--card:#ffffff;--card-hover:#f3f5f9;
  --border:#d9e0ea;--border-light:#c3cedc;
  --text:#0f172a;--text1:#0f172a;--text2:#475569;--text3:#94a3b8;
  --accent:#2563eb;--accent2:#1d4ed8;
  --green:#16a34a;--green-bg:rgba(22,163,74,.08);
  --red:#dc2626;--red-bg:rgba(220,38,38,.08);
  --amber:#d97706;--amber-bg:rgba(217,119,6,.08);
  --blue-bg:rgba(37,99,235,.06);
}
html{font-size:14px}
body{font-family:'Inter',system-ui,-apple-system,sans-serif;background:var(--bg);color:var(--text);min-height:100vh;overflow-x:hidden;transition:background .2s,color .2s}
button,input{font:inherit}
button:focus-visible,input:focus-visible,[role="button"]:focus-visible{outline:3px solid rgba(79,143,247,.28);outline-offset:2px}
.creator-credit{display:flex;justify-content:center;align-items:baseline;flex-wrap:wrap;gap:0 .35em;text-align:center;color:var(--text1);font-size:16px;line-height:1.5}
.creator-credit-label{color:var(--text2);font-weight:400}
.creator-credit-name{font-weight:600}
.creator-credit-handle{color:var(--accent);font-weight:500;text-decoration:underline;text-underline-offset:3px}
.creator-credit-handle:focus-visible{outline:2px solid var(--accent);outline-offset:3px;border-radius:2px}
.landing-credit{margin-top:20px}
.footer-credit{padding:24px 16px 16px}

/* LANDING */
#landing{display:flex;align-items:center;justify-content:center;min-height:100vh;padding:24px;background:var(--bg)}
.landing-wrap{width:100%;max-width:520px}
.landing-card{background:var(--card);border:1px solid var(--border);border-radius:16px;padding:36px 40px;text-align:center;box-shadow:0 18px 50px rgba(0,0,0,.12)}
.landing-card h1{font-size:1.6rem;font-weight:700;letter-spacing:-.02em;margin-bottom:4px}
.landing-card .sub{color:var(--text2);font-size:.85rem;margin-bottom:32px}
.landing-card label{display:block;text-align:left;font-size:.78rem;font-weight:600;color:var(--text2);margin-bottom:7px;margin-top:18px}
.landing-card input{width:100%;padding:12px 14px;background:var(--bg2);border:1px solid var(--border);border-radius:var(--radius-sm);color:var(--text);font-size:.9rem;outline:none;transition:border .2s}
.landing-card input:focus{border-color:var(--accent)}
.landing-card input::placeholder{color:var(--text3)}
.btn-primary{width:100%;padding:14px;margin-top:28px;background:var(--accent);color:#fff;border:none;border-radius:var(--radius-sm);font-size:.95rem;font-weight:600;cursor:pointer;transition:background .2s}
.btn-primary:hover{background:var(--accent2)}
.btn-primary:disabled{opacity:.5;cursor:not-allowed}
.mode-btn{flex:1;padding:12px 10px;background:var(--bg2);border:1px solid var(--border);border-radius:var(--radius-sm);color:var(--text2);font-size:.82rem;font-weight:600;cursor:pointer;transition:border .2s,color .2s,background .2s}
.mode-btn:hover{border-color:var(--accent)}
.mode-btn.active{border-color:var(--accent);background:rgba(99,102,241,.1);color:var(--accent)}

/* DASHBOARD */
#dashboard{display:none;min-height:100vh;padding:0}
.topbar{display:flex;align-items:center;justify-content:space-between;padding:16px 28px;background:var(--bg2);border-bottom:1px solid var(--border);position:sticky;top:0;z-index:100}
.topbar-left{display:flex;align-items:center;gap:12px}
.topbar-left h1{font-size:1.05rem;font-weight:700;letter-spacing:-.01em}
.status-pill{display:inline-flex;align-items:center;gap:6px;padding:4px 12px;border-radius:20px;font-size:.72rem;font-weight:600;text-transform:uppercase;letter-spacing:.04em}
.status-pill.connecting{background:var(--amber-bg);color:var(--amber)}
.status-pill.live{background:var(--green-bg);color:var(--green)}
.status-pill.error{background:var(--red-bg);color:var(--red)}
.status-pill.done{background:var(--blue-bg);color:var(--accent)}
.dot{width:7px;height:7px;border-radius:50%;background:currentColor}
.dot.pulse{animation:pulse 1.5s infinite}
@keyframes pulse{0%,100%{opacity:1}50%{opacity:.3}}
.topbar-right{display:flex;align-items:center;gap:16px}
.timer{font-size:.85rem;font-weight:600;color:var(--text2);font-variant-numeric:tabular-nums}

.dash-body{padding:24px 28px;max-width:1400px;margin:0 auto}

/* STEPS */
.steps-panel{background:var(--card);border:1px solid var(--border);border-radius:var(--radius);padding:32px;margin-bottom:24px}
.steps-list{display:flex;flex-direction:column;gap:14px}
.step-row{display:flex;align-items:center;gap:14px;font-size:.9rem}
.step-icon{width:28px;height:28px;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:.7rem;flex-shrink:0;transition:all .3s}
.step-icon.pending{border:2px solid var(--border-light);color:var(--text3)}
.step-icon.active{background:var(--accent);color:#fff;animation:pulse 1.5s infinite}
.step-icon.done{background:var(--green);color:#0b0d13}
.step-icon.error{background:var(--red);color:#fff}
.step-text{color:var(--text2)}.step-text.active{color:var(--text);font-weight:500}

/* STATS */
.stats-row{display:grid;grid-template-columns:repeat(4,1fr);gap:16px;margin-bottom:24px}
.stat-card{background:var(--card);border:1px solid var(--border);border-radius:var(--radius);padding:20px 22px;transition:border .2s}
.stat-card:hover{border-color:var(--border-light)}
.stat-val{font-size:2rem;font-weight:700;line-height:1;margin-bottom:4px;font-variant-numeric:tabular-nums}
.stat-label{font-size:.72rem;font-weight:600;color:var(--text3);text-transform:uppercase;letter-spacing:.06em}
.stat-val.green{color:var(--green)}.stat-val.red{color:var(--red)}.stat-val.amber{color:var(--amber)}.stat-val.blue{color:var(--accent)}

/* TABLES */
.tables-row{display:grid;grid-template-columns:2fr 1fr;gap:16px;margin-bottom:24px}
.tables-grid{display:grid;grid-template-columns:1fr;gap:16px;margin-bottom:24px}
.table-card{background:var(--card);border:1px solid var(--border);border-radius:var(--radius);overflow:hidden;display:flex;flex-direction:column;max-height:460px}
.table-header{display:flex;align-items:center;justify-content:space-between;padding:16px 20px;border-bottom:1px solid var(--border)}
.table-header h2{font-size:.9rem;font-weight:600}
.table-header .count{background:var(--bg);padding:2px 10px;border-radius:12px;font-size:.75rem;font-weight:600;color:var(--text2)}
.table-search{padding:8px 20px;border-bottom:1px solid var(--border)}
.table-search input{width:100%;padding:8px 10px;background:var(--bg);border:1px solid var(--border);border-radius:var(--radius-sm);color:var(--text);font-size:.8rem;outline:none}
.table-search input:focus{border-color:var(--accent)}
.table-scroll{overflow-y:auto;flex:1}
table{width:100%;border-collapse:collapse}
thead{position:sticky;top:0;background:var(--card);z-index:1}
th{padding:10px 16px;font-size:.7rem;font-weight:600;color:var(--text3);text-transform:uppercase;letter-spacing:.06em;text-align:left;border-bottom:1px solid var(--border)}
td{padding:10px 16px;font-size:.85rem;border-bottom:1px solid var(--border)}
tr:hover td{background:var(--card-hover)}
.row-new{animation:rowIn .4s ease}
@keyframes rowIn{from{opacity:0;transform:translateX(-6px)}to{opacity:1;transform:translateX(0)}}
.badge{display:inline-block;padding:2px 8px;border-radius:4px;font-size:.7rem;font-weight:600}
.badge-green{background:var(--green-bg);color:var(--green)}
.badge-red{background:var(--red-bg);color:var(--red)}
.empty-row td{text-align:center;padding:36px 16px;color:var(--text3);font-size:.82rem}
.theme-toggle{display:flex;align-items:center;justify-content:center;width:32px;height:32px;border-radius:50%;border:1px solid var(--border);background:var(--bg);color:var(--text2);cursor:pointer;font-size:.9rem;transition:border .2s,color .2s}
.theme-toggle:hover{border-color:var(--accent);color:var(--accent)}
.theme-toggle-fixed{position:fixed;top:18px;right:18px;z-index:200}

/* ACTIVITY LOG */
.log-card{background:var(--card);border:1px solid var(--border);border-radius:var(--radius);overflow:hidden;margin-bottom:24px}
.log-card .table-header h2{font-size:.9rem}
.log-scroll{max-height:180px;overflow-y:auto;padding:12px 20px;font-family:'SF Mono','Fira Code',monospace;font-size:.78rem;line-height:1.7;color:var(--text2)}
.log-line{opacity:0;animation:logIn .3s ease forwards}
@keyframes logIn{to{opacity:1}}
.log-line .ts{color:var(--text3);margin-right:8px}

/* ACTIONS BAR */
.actions-bar{display:flex;gap:12px;justify-content:flex-end;padding:16px 0}
.btn-stop{padding:10px 24px;background:transparent;border:1px solid var(--red);color:var(--red);border-radius:var(--radius-sm);font-size:.85rem;font-weight:600;cursor:pointer;transition:all .2s}
.btn-stop:hover{background:var(--red-bg)}
.btn-save{padding:10px 28px;background:var(--green);color:#0b0d13;border:none;border-radius:var(--radius-sm);font-size:.85rem;font-weight:700;cursor:pointer;transition:all .2s;position:relative;overflow:hidden;z-index:0}
.btn-save:hover{background:#25bf8e}
.btn-save:disabled{opacity:.5;cursor:not-allowed}
.btn-save.is-preparing:disabled{opacity:1;cursor:wait;color:var(--text);background:var(--border-light)}
.btn-save.is-preparing::before{content:'';position:absolute;top:50%;left:50%;width:240%;aspect-ratio:1;background:conic-gradient(transparent 10%,#4f8ff7 24%,#d7ffe8 32%,#2dd4a0 40%,transparent 55%);transform:translate(-50%,-50%);animation:export-border-spin 2s linear infinite;z-index:-2}
.btn-save.is-preparing::after{content:'';position:absolute;inset:3px;border-radius:calc(var(--radius-sm) - 2px);background:var(--card);z-index:-1}
@keyframes export-border-spin{to{transform:translate(-50%,-50%) rotate(360deg)}}
@media(prefers-reduced-motion:reduce){.btn-save.is-preparing::before{animation:none}}
.export-picker{position:relative}
.export-menu{position:absolute;right:0;bottom:calc(100% + 8px);width:220px;padding:6px;background:var(--card);border:1px solid var(--border-light);border-radius:var(--radius);box-shadow:0 12px 30px rgba(0,0,0,.2);z-index:110}
.export-menu[hidden]{display:none}
.export-menu button{display:block;width:100%;padding:11px 12px;text-align:left;background:transparent;border:0;border-radius:var(--radius-sm);color:var(--text);cursor:pointer}
.export-menu button:hover,.export-menu button:focus-visible{background:var(--card-hover)}
.btn-primary{position:relative;overflow:hidden;z-index:0}
.btn-stop{position:relative;overflow:hidden;z-index:0}
.btn-loading{pointer-events:none;border-color:transparent!important}
.btn-loading::before{content:'';position:absolute;top:50%;left:50%;width:calc(100% + 6px);height:calc(100% + 6px);margin-top:calc(-50% - 3px);margin-left:calc(-50% - 3px);border-radius:inherit;background:conic-gradient(transparent 55%,var(--glow-color,#1dd882) 75%,transparent 100%);animation:border-spin 1.2s linear infinite;z-index:-2}
.btn-loading::after{content:'';position:absolute;inset:2px;border-radius:inherit;z-index:-1}
.btn-save.btn-loading::after{background:var(--green)}
.btn-stop.btn-loading::after{background:var(--bg)}
.btn-primary.btn-loading::after{background:var(--accent)}
.email-actions .btn-send.btn-loading::after{background:var(--accent)}
.btn-email.btn-loading::after{background:var(--bg)}
@keyframes border-spin{to{transform:rotate(360deg)}}
.btn-email{padding:10px 24px;background:transparent;border:1px solid var(--accent);color:var(--accent);border-radius:var(--radius-sm);font-size:.85rem;font-weight:600;cursor:pointer;transition:all .2s;position:relative;overflow:hidden;z-index:0}
.btn-email:hover{background:var(--blue-bg)}.btn-email:disabled{opacity:.5;cursor:not-allowed}

#email-modal{display:none;position:fixed;top:0;left:0;right:0;bottom:0;background:rgba(0,0,0,.7);z-index:9000;align-items:center;justify-content:center}
#email-modal.active{display:flex}
.email-card{background:var(--card);border:1px solid var(--border);border-radius:16px;padding:36px 32px;width:100%;max-width:420px;text-align:center}
.email-card h2{font-size:1.15rem;font-weight:700;margin-bottom:4px}
.email-card .esub{color:var(--text2);font-size:.8rem;margin-bottom:22px}
.email-card label{display:block;text-align:left;font-size:.72rem;font-weight:600;color:var(--text2);text-transform:uppercase;letter-spacing:.06em;margin-bottom:6px}
.email-card input{width:100%;padding:11px 14px;background:var(--bg2);border:1px solid var(--border);border-radius:var(--radius-sm);color:var(--text);font-size:.88rem;outline:none;transition:border .2s;margin-bottom:16px}
.email-card input:focus{border-color:var(--accent)}
.format-picker{display:flex;gap:8px;margin-bottom:16px}
.fmt-btn{flex:1;padding:9px 0;background:var(--bg2);border:1px solid var(--border);border-radius:var(--radius-sm);color:var(--text2);font-size:.82rem;font-weight:600;cursor:pointer;transition:all .2s}
.fmt-btn:hover{border-color:var(--accent);color:var(--accent)}
.fmt-btn.active{background:var(--accent);color:#fff;border-color:var(--accent)}
.email-actions{display:flex;gap:10px;justify-content:flex-end}
.email-actions .btn-cancel{padding:9px 20px;background:transparent;border:1px solid var(--border);color:var(--text2);border-radius:var(--radius-sm);font-size:.85rem;cursor:pointer}
.email-actions .btn-send{padding:9px 24px;background:var(--accent);color:#fff;border:none;border-radius:var(--radius-sm);font-size:.85rem;font-weight:600;cursor:pointer;position:relative;overflow:hidden;z-index:0}
.email-actions .btn-send:disabled{opacity:.5;cursor:not-allowed}

/* SCAN OVERLAY */
#scan-overlay{position:fixed;top:0;left:0;right:0;bottom:0;background:#000;z-index:10000;display:none;align-items:center;justify-content:center;flex-direction:column;overflow:hidden}
#scan-overlay.active{display:flex;animation:scanBgFade 3.5s ease forwards}
@keyframes scanBgFade{0%{opacity:1}80%{opacity:1}100%{opacity:0}}
.scan-line{position:absolute;left:0;right:0;height:3px;background:linear-gradient(90deg,transparent 0%,#2dd4a0 20%,#4fffcf 50%,#2dd4a0 80%,transparent 100%);box-shadow:0 0 30px 10px rgba(45,212,160,.4),0 0 80px 20px rgba(45,212,160,.15);animation:sweepDown 2s ease-in-out forwards;top:0}
@keyframes sweepDown{0%{top:-2%;opacity:0}5%{opacity:1}95%{opacity:1}100%{top:102%;opacity:0}}
.scan-line2{position:absolute;left:0;right:0;height:2px;background:linear-gradient(90deg,transparent,#2dd4a0,transparent);box-shadow:0 0 15px rgba(45,212,160,.3);animation:sweepDown 2s .3s ease-in-out forwards;top:0;opacity:0}
.scan-grid{position:absolute;top:0;left:0;right:0;bottom:0;background-image:linear-gradient(rgba(45,212,160,.03) 1px,transparent 1px),linear-gradient(90deg,rgba(45,212,160,.03) 1px,transparent 1px);background-size:40px 40px;animation:gridFade 3s ease forwards}
@keyframes gridFade{0%{opacity:0}20%{opacity:1}80%{opacity:1}100%{opacity:0}}
.scan-corners{position:absolute;top:50%;left:50%;transform:translate(-50%,-50%);width:320px;height:180px;opacity:0;animation:cornersIn 2s .2s ease forwards}
@keyframes cornersIn{0%{opacity:0;width:400px;height:220px}30%{opacity:1}70%{opacity:1}100%{opacity:0;width:280px;height:160px}}
.scan-corners::before,.scan-corners::after{content:'';position:absolute;border:2px solid rgba(45,212,160,.5)}
.scan-corners::before{top:0;left:0;width:40px;height:40px;border-right:none;border-bottom:none}
.scan-corners::after{bottom:0;right:0;width:40px;height:40px;border-left:none;border-top:none}
.scan-corner-br,.scan-corner-tl{position:absolute;border:2px solid rgba(45,212,160,.5)}
.scan-corner-tl{top:0;right:0;width:40px;height:40px;border-left:none;border-bottom:none}
.scan-corner-br{bottom:0;left:0;width:40px;height:40px;border-right:none;border-top:none}
.scan-text{color:#2dd4a0;font-size:1.3rem;font-weight:700;letter-spacing:.25em;text-transform:uppercase;text-shadow:0 0 30px rgba(45,212,160,.6),0 0 60px rgba(45,212,160,.2);opacity:0;animation:textIn 2.5s .5s ease forwards;z-index:1}
@keyframes textIn{0%{opacity:0;letter-spacing:.4em}20%{opacity:1;letter-spacing:.25em}80%{opacity:1}100%{opacity:0}}
.scan-sub{color:rgba(45,212,160,.6);font-size:.7rem;font-weight:600;letter-spacing:.15em;margin-top:8px;opacity:0;animation:textIn 2s 1s ease forwards;z-index:1}
.scan-bars{position:absolute;bottom:60px;display:flex;gap:3px;align-items:flex-end;height:40px;opacity:0;animation:barsIn 2s .3s ease forwards}
@keyframes barsIn{0%{opacity:0}20%{opacity:.6}80%{opacity:.6}100%{opacity:0}}
.scan-bar{width:4px;background:#2dd4a0;border-radius:1px;animation:barPulse .6s ease infinite alternate}
@keyframes barPulse{from{opacity:.3}to{opacity:1}}

/* TOAST */
.toast{position:fixed;bottom:24px;right:24px;padding:14px 20px;border-radius:var(--radius-sm);font-size:.85rem;font-weight:500;color:#fff;z-index:9999;animation:toastIn .3s ease,toastOut .3s ease 2.7s forwards}
.toast.success{background:#1a7f5a}.toast.error{background:#b91c1c}
@keyframes toastIn{from{opacity:0;transform:translateY(10px)}to{opacity:1;transform:translateY(0)}}
@keyframes toastOut{to{opacity:0;transform:translateY(10px)}}

/* RESPONSIVE */
@media(max-width:900px){.tables-row{grid-template-columns:1fr}.stats-row{grid-template-columns:repeat(2,1fr)}.topbar{padding:14px 18px}.dash-body{padding:20px 18px}}
@media(max-width:600px){
  #landing{align-items:flex-start;padding:12px}.landing-card{padding:28px 20px;border-radius:12px}.landing-card h1{font-size:1.4rem}
  .topbar{align-items:flex-start;gap:12px}.topbar-left{gap:8px}.topbar-left h1{font-size:.95rem}.topbar-right{gap:8px}
  .status-pill{padding:4px 8px}.timer{font-size:.78rem}
  .stats-row{grid-template-columns:repeat(2,minmax(0,1fr));gap:10px}.stat-card{padding:16px}.stat-val{font-size:1.55rem}
  .tables-row,.tables-grid{gap:12px}.table-header{padding:14px 16px}.table-search{padding:8px 16px}
  .actions-bar{display:grid;grid-template-columns:1fr 1fr}.actions-bar button{width:100%;text-align:center}
  .export-menu{width:100%}
  .actions-bar .export-menu button{text-align:left}
  .email-card{margin:16px;padding:28px 20px}.theme-toggle-fixed{top:12px;right:12px}
}

::-webkit-scrollbar{width:6px}::-webkit-scrollbar-track{background:transparent}::-webkit-scrollbar-thumb{background:var(--border);border-radius:3px}
</style>
</head>
<body>

<!-- SCAN OVERLAY -->
<div id="scan-overlay">
  <div class="scan-grid"></div>
  <div class="scan-line"></div>
  <div class="scan-line2"></div>
  <div class="scan-corners">
    <div class="scan-corner-tl"></div>
    <div class="scan-corner-br"></div>
  </div>
  <div class="scan-text" id="scan-text">Updating attendance</div>
  <div class="scan-sub">Opening the participant list</div>
  <div class="scan-bars" id="scan-bars"></div>
</div>

<!-- LANDING -->
<div id="landing">
<button class="theme-toggle theme-toggle-fixed" id="theme-toggle-landing" onclick="toggleTheme()" title="Toggle dark/light theme">&#9728;</button>
<div class="landing-wrap">
  <div class="landing-card">
    <h1>Attendance Companion</h1>
    <p class="sub">Add a meeting link and start tracking attendance</p>

    <div style="display:flex;gap:12px;margin-bottom:4px">
      <div style="flex:1;text-align:left">
        <label style="margin-top:0">Zoom Bot Email</label>
        <input id="inp-zoom-email" type="email" placeholder="bot@example.com" autocomplete="email">
      </div>
      <div style="flex:1;text-align:left">
        <label style="margin-top:0">Zoom Bot Password</label>
        <input id="inp-zoom-password" type="password" placeholder="Password" autocomplete="current-password">
      </div>
    </div>
    <p style="font-size:.68rem;color:var(--text3);margin-top:2px;margin-bottom:16px;text-align:left">Credentials are used only for this session and are never stored.</p>

    <label>Meeting URL</label>
    <input id="inp-url" placeholder="https://us05web.zoom.us/j/..." autofocus>

    <label>Class Type</label>
    <div style="display:flex;gap:10px" id="class-mode-row">
      <button type="button" class="mode-btn" id="mode-btn-single" onclick="selectClassMode('single')">Single Group Class</button>
      <button type="button" class="mode-btn" id="mode-btn-mixed" onclick="selectClassMode('mixed')">Mixed Group Class</button>
    </div>
    <p id="class-mode-hint" style="font-size:.72rem;color:var(--text3);margin-top:6px;text-align:left">
      Single: everyone is in one class. Student IDs are used to collect names.
      Mixed: several groups share the meeting. Only the group you choose is collected.
    </p>

    <div style="display:flex;gap:12px;margin-top:20px">
      <div style="flex:1;text-align:left">
        <label style="margin-top:0">Output Filename</label>
        <input id="inp-file" placeholder="e.g. ITPM_Attendance">
      </div>
      <div style="width:72px;text-align:left;flex-shrink:0" id="group-field-wrap">
        <label style="margin-top:0">Group</label>
        <input id="inp-group" placeholder="A" maxlength="1" style="text-transform:uppercase;text-align:center">
      </div>
    </div>
    <p style="font-size:.72rem;color:var(--text3);margin-top:6px;text-align:left">The default group is A. Change it if your class uses another letter.</p>

    <!-- ROSTER TOGGLE -->
    <div style="display:flex;align-items:center;gap:10px;margin-top:24px;text-align:left">
      <label style="position:relative;width:44px;height:24px;margin:0;flex-shrink:0;cursor:pointer">
        <input type="checkbox" id="roster-toggle" onchange="toggleRoster()" style="opacity:0;width:0;height:0;position:absolute">
        <span style="position:absolute;inset:0;background:var(--border);border-radius:12px;transition:.25s"></span>
        <span id="roster-knob" style="position:absolute;top:3px;left:3px;width:18px;height:18px;background:var(--text3);border-radius:50%;transition:.25s;box-shadow:0 1px 3px rgba(0,0,0,.3)"></span>
      </label>
      <div style="flex:1">
        <label style="margin:0;cursor:pointer;font-size:.88rem;font-weight:500;color:var(--text1)" for="roster-toggle">Use Class Roster</label>
        <div style="font-size:.7rem;color:var(--text3);margin-top:1px">Match participants against an uploaded name list</div>
      </div>
    </div>
    <div id="roster-box" style="display:none;margin-top:14px;text-align:left">
      <div id="roster-dropzone" onclick="document.getElementById('roster-file').click()"
           ondragover="event.preventDefault();this.style.borderColor='var(--accent)';this.style.background='rgba(99,102,241,.06)'"
           ondragleave="this.style.borderColor='var(--border)';this.style.background='transparent'"
           ondrop="event.preventDefault();this.style.borderColor='var(--border)';this.style.background='transparent';handleRosterDrop(event)"
           style="border:2px dashed var(--border);border-radius:10px;padding:20px 16px;text-align:center;cursor:pointer;transition:border-color .2s, background .2s">
        <div id="roster-drop-icon" style="font-size:1.6rem;margin-bottom:6px;opacity:.5"><svg width="1em" height="1em" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5"/><path d="M9 13h6M9 17h6"/></svg></div>
        <div id="roster-drop-label" style="font-size:.82rem;color:var(--text2);font-weight:500">Click to upload or drag and drop</div>
        <div style="font-size:.68rem;color:var(--text3);margin-top:4px">.txt, .json, .md, .xlsx</div>
      </div>
      <input type="file" id="roster-file" accept=".txt,.json,.md,.xlsx" onchange="uploadRoster()" style="display:none">
      <div id="roster-status" style="margin-top:10px;font-size:.8rem;display:none"></div>
      <div id="roster-preview" style="margin-top:8px;display:none;background:var(--bg2);border:1px solid var(--border);border-radius:8px;overflow:hidden">
        <div id="roster-preview-header" style="display:flex;align-items:center;justify-content:space-between;padding:8px 12px;border-bottom:1px solid var(--border);background:rgba(99,102,241,.06)">
          <span id="roster-file-label" style="font-size:.78rem;font-weight:500;color:var(--text1)"></span>
          <span id="roster-file-count" style="font-size:.72rem;color:var(--accent);font-weight:600"></span>
        </div>
        <div id="roster-preview-list" style="max-height:130px;overflow-y:auto;padding:4px 0"></div>
      </div>
    </div>

    <button class="btn-primary" id="btn-start" onclick="startTracking()">Start Tracking</button>
  </div>
  <p class="creator-credit landing-credit"><span class="creator-credit-label">Created by</span> <span class="creator-credit-name">Osman Mohammed</span> <a class="creator-credit-handle" href="https://github.com/1nt1m4cy" target="_blank" rel="noopener noreferrer">(TheNooB)</a></p>
</div>
</div>

<!-- DASHBOARD -->
<div id="dashboard">

<div class="topbar">
  <div class="topbar-left">
    <h1>Attendance Dashboard</h1>
    <div class="status-pill connecting" id="status-pill"><span class="dot pulse"></span><span id="status-text">Connecting</span></div>
  </div>
  <div class="topbar-right">
    <button class="theme-toggle" id="theme-toggle" onclick="toggleTheme()" title="Toggle dark/light theme">&#9728;</button>
    <span class="timer" id="timer">00:00:00</span>
  </div>
</div>

<div class="dash-body">

<div id="meeting-status-note" role="status" style="display:none;margin-bottom:16px;padding:12px 16px;background:var(--bg2);border:1px solid var(--border);border-radius:var(--radius);color:var(--text2)"></div>

<!-- STEPS -->
<div class="steps-panel" id="steps-panel">
  <div class="steps-list">
    <div class="step-row" id="step-launch"><div class="step-icon pending" id="si-launch">1</div><span class="step-text">Preparing the session</span></div>
    <div class="step-row" id="step-login"><div class="step-icon pending" id="si-login">2</div><span class="step-text">Checking account access</span></div>
    <div class="step-row" id="step-join"><div class="step-icon pending" id="si-join">3</div><span class="step-text">Connecting to the meeting</span></div>
    <div class="step-row" id="step-collect"><div class="step-icon pending" id="si-collect">4</div><span class="step-text">Updating attendance</span></div>
  </div>
</div>

<!-- STATS -->
<div class="stats-row">
  <div class="stat-card"><div class="stat-val blue" id="sv-total">0</div><div class="stat-label">In Meeting</div></div>
  <div class="stat-card"><div class="stat-val green" id="sv-collected">0</div><div class="stat-label">Collected</div></div>
  <div class="stat-card"><div class="stat-val red" id="sv-ignored">0</div><div class="stat-label">Ignored</div></div>
  <div class="stat-card"><div class="stat-val amber" id="sv-groups">-</div><div class="stat-label">Groups</div></div>
</div>

<!-- ROSTER BANNER (shown when roster mode active) -->
<div id="dash-roster-banner" style="display:none;margin-bottom:16px;background:var(--bg2);border:1px solid var(--border);border-radius:10px;overflow:hidden">
  <div style="display:flex;align-items:center;justify-content:space-between;padding:10px 16px;border-bottom:1px solid var(--border);background:rgba(99,102,241,.05)">
    <div style="display:flex;align-items:center;gap:8px">
      <span style="font-size:1rem;opacity:.6"><svg width="1em" height="1em" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5"/><path d="M9 13h6M9 17h6"/></svg></span>
      <span style="font-size:.82rem;font-weight:600;color:var(--text1)">Using roster:</span>
      <span id="dash-roster-fname" style="font-size:.82rem;color:var(--accent);font-weight:500"></span>
    </div>
    <span id="dash-roster-count" style="font-size:.72rem;color:var(--text2);background:var(--bg1);padding:2px 10px;border-radius:10px;font-weight:600"></span>
  </div>
  <div id="dash-roster-list" style="max-height:140px;overflow-y:auto;padding:4px 0"></div>
</div>

<!-- TABLES -->
<div class="tables-row">
  <div class="table-card">
    <div class="table-header"><h2>Collected</h2><span class="count" id="tc-collected">0</span></div>
    <div class="table-search"><input id="search-collected" placeholder="Search names..."></div>
    <div class="table-scroll">
      <table><thead><tr><th style="width:50px">#</th><th>Name</th><th>Student ID</th></tr></thead>
      <tbody id="tbody-collected"></tbody></table>
    </div>
  </div>
  <div class="table-card">
    <div class="table-header"><h2>Ignored</h2><span class="count" id="tc-ignored">0</span></div>
    <div class="table-search"><input id="search-ignored" placeholder="Search ignored..."></div>
    <div class="table-scroll">
      <table><thead><tr><th>Name</th><th>Reason</th></tr></thead>
      <tbody id="tbody-ignored"></tbody></table>
    </div>
  </div>
</div>

<!-- ABSENT (roster mode only) -->
<div class="tables-grid" id="absent-section" style="display:none">
  <div class="table-card" style="grid-column:1/-1">
    <div class="table-header"><h2>Absent <span id="absent-count" style="color:var(--red);font-weight:400"></span></h2></div>
    <div class="table-search"><input id="search-absent" placeholder="Search absent..."></div>
    <div class="table-scroll">
      <table><thead><tr><th>Name</th><th>Student ID</th></tr></thead>
      <tbody id="tbody-absent"></tbody></table>
    </div>
  </div>
</div>

<!-- LOG -->
<div class="log-card">
  <div class="table-header"><h2>Activity</h2></div>
  <div class="log-scroll" id="log-scroll"></div>
</div>

<!-- ACTIONS -->
<div class="actions-bar">
  <button class="btn-stop" id="btn-stop" onclick="stopCollection()">Stop Collection</button>
  <div class="export-picker" id="export-picker">
    <button class="btn-save" id="btn-save" onclick="toggleExportMenu()" aria-expanded="false" aria-controls="export-menu" disabled>Save &amp; Export</button>
    <div class="export-menu" id="export-menu" hidden>
      <button type="button" onclick="saveExport('xlsx')">Excel (.xlsx)</button>
      <button type="button" onclick="saveExport('csv')">CSV (.csv)</button>
      <button type="button" onclick="saveExport('pdf')">PDF (.pdf)</button>
    </div>
  </div>
  <button class="btn-email" id="btn-email" onclick="openEmailModal()" disabled>Send Email</button>
</div>

</div>
<footer class="creator-credit footer-credit"><span class="creator-credit-label">Created by</span> <span class="creator-credit-name">Osman Mohammed</span> <a class="creator-credit-handle" href="https://github.com/1nt1m4cy" target="_blank" rel="noopener noreferrer">(TheNooB)</a></footer>
</div>

<!-- EMAIL MODAL -->
<div id="email-modal">
  <div class="email-card">
    <h2>Send Attendance Report</h2>
    <p class="esub">Choose a format and enter the recipient details below.</p>
    <label>Send As</label>
    <div class="format-picker" id="format-picker">
      <button type="button" class="fmt-btn active" data-fmt="pdf" onclick="pickFormat(this)">PDF</button>
      <button type="button" class="fmt-btn" data-fmt="csv" onclick="pickFormat(this)">CSV</button>
      <button type="button" class="fmt-btn" data-fmt="xlsx" onclick="pickFormat(this)">Excel</button>
      <button type="button" class="fmt-btn" data-fmt="all" onclick="pickFormat(this)">All</button>
    </div>
    <label>Course Name</label>
    <input id="email-course" type="text" placeholder="e.g. Data Structures, Introduction to AI">
    <label>Recipient Email(s)</label>
    <input id="email-to" type="text" placeholder="lecturer@university.edu, dept@university.edu">
    <div id="email-result" style="display:none;margin-bottom:14px;padding:10px 14px;border-radius:8px;font-size:.82rem;font-weight:500"></div>
    <div class="email-actions">
      <button class="btn-cancel" onclick="closeEmailModal()">Cancel</button>
      <button class="btn-send" id="btn-send-email" onclick="sendEmail()">Send</button>
    </div>
  </div>
</div>

<script>
let timerInterval, startTime, sseSource;
let collectedRows = [], ignoredRows = [], absentRows = [];
let rosterMode = false;
let selectedClassMode = '';
let currentPhase = '';

let rosterFilename = '';

function applyTheme(t){
  document.documentElement.setAttribute('data-theme', t);
  const icon = t === 'light' ? '\\u{1F319}' : '\\u2600\\uFE0F';
  const btnTop = document.getElementById('theme-toggle');
  const btnLanding = document.getElementById('theme-toggle-landing');
  if (btnTop) btnTop.innerHTML = icon;
  if (btnLanding) btnLanding.innerHTML = icon;
  localStorage.setItem('zad-theme', t);
}
function toggleTheme(){
  const cur = document.documentElement.getAttribute('data-theme') || 'dark';
  applyTheme(cur === 'light' ? 'dark' : 'light');
}
applyTheme(localStorage.getItem('zad-theme') || 'dark');

function setEmptyState(tbodyId, colspan, message){
  const tb = document.getElementById(tbodyId);
  if (!tb) return;
  const existing = tb.querySelector('.empty-row');
  const hasRows = tb.querySelectorAll('tr:not(.empty-row)').length > 0;
  if (hasRows) { if (existing) existing.remove(); return; }
  if (existing) return;
  const tr = document.createElement('tr');
  tr.className = 'empty-row';
  tr.innerHTML = \`<td colspan="\${colspan}">\${message}</td>\`;
  tb.appendChild(tr);
}

function selectClassMode(mode) {
  selectedClassMode = mode;
  document.getElementById('mode-btn-single').classList.toggle('active', mode === 'single');
  document.getElementById('mode-btn-mixed').classList.toggle('active', mode === 'mixed');
  const groupWrap = document.getElementById('group-field-wrap');
  const grpInput = document.getElementById('inp-group');
  if (mode === 'single') {
    groupWrap.style.display = 'none';
    grpInput.value = '';
  } else {
    groupWrap.style.display = '';
  }
}

function toggleRoster() {
  const cb = document.getElementById('roster-toggle');
  const box = document.getElementById('roster-box');
  const knob = document.getElementById('roster-knob');
  const grpInput = document.getElementById('inp-group');
  if (cb.checked) {
    box.style.display = 'block';
    knob.style.left = '23px'; knob.style.background = 'var(--green)';
    if (grpInput) { grpInput.disabled = true; grpInput.style.opacity = '0.4'; }
  } else {
    box.style.display = 'none';
    knob.style.left = '3px'; knob.style.background = 'var(--text3)';
    if (grpInput) { grpInput.disabled = false; grpInput.style.opacity = '1'; }
    resetRosterUI();
    fetch('/clear-roster', {method:'POST'});
    rosterMode = false;
    rosterFilename = '';
    const banner = document.getElementById('dash-roster-banner');
    if (banner) banner.style.display = 'none';
  }
}

function resetRosterUI() {
  const s = document.getElementById('roster-status');
  const p = document.getElementById('roster-preview');
  if (s) { s.style.display = 'none'; s.textContent = ''; }
  if (p) p.style.display = 'none';
  const dz = document.getElementById('roster-dropzone');
  if (dz) dz.style.display = '';
}

function handleRosterDrop(e) {
  const files = e.dataTransfer.files;
  if (files && files.length) {
    const inp = document.getElementById('roster-file');
    inp.files = files;
    uploadRoster();
  }
}

function renderRosterPreview(names, filename, target) {
  let html = '';
  (names || []).forEach((n, i) => {
    html += '<div style="display:flex;align-items:center;padding:4px 12px;font-size:.76rem;' +
      (i % 2 === 0 ? 'background:transparent' : 'background:rgba(255,255,255,.02)') + '">' +
      '<span style="color:var(--text3);width:28px;flex-shrink:0">' + (i+1) + '.</span>' +
      '<span style="flex:1;color:var(--text1)">' + esc(n.name) + '</span>' +
      (n.student_id ? '<span style="color:var(--accent);font-size:.72rem;font-weight:500">' + esc(n.student_id) + '</span>' : '<span style="color:var(--text3);font-size:.72rem">-</span>') +
      '</div>';
  });
  target.innerHTML = html;
}

function uploadRoster() {
  const inp = document.getElementById('roster-file');
  const statusEl = document.getElementById('roster-status');
  const previewEl = document.getElementById('roster-preview');
  const dropzone = document.getElementById('roster-dropzone');
  if (!inp.files || !inp.files[0]) return;
  const fname = inp.files[0].name;
  statusEl.style.display = 'block';
  statusEl.textContent = 'Uploading ' + fname + '...';
  statusEl.style.color = 'var(--text2)';
  previewEl.style.display = 'none';
  const fd = new FormData();
  fd.append('file', inp.files[0]);
  fetch('/upload-roster', {method:'POST', body: fd})
  .then(r => r.json()).then(d => {
    if (d.ok) {
      rosterMode = true;
      rosterFilename = d.filename || fname;
      statusEl.style.display = 'none';
      dropzone.style.display = 'none';
      previewEl.style.display = 'block';
      document.getElementById('roster-file-label').textContent = rosterFilename;
      document.getElementById('roster-file-count').textContent = d.count + ' students';
      renderRosterPreview(d.names, rosterFilename, document.getElementById('roster-preview-list'));
    } else {
      statusEl.textContent = d.error || 'Upload failed';
      statusEl.style.color = 'var(--red)';
      rosterMode = false;
    }
  }).catch(() => { statusEl.textContent = 'Network error'; statusEl.style.color = 'var(--red)'; });
}

function startTracking() {
  const url = document.getElementById('inp-url').value.trim();
  const fname = document.getElementById('inp-file').value.trim();
  const grp = document.getElementById('inp-group').value.trim().toUpperCase() || 'A';
  const zoomEmail = (document.getElementById('inp-zoom-email') || {}).value || '';
  const zoomPassword = (document.getElementById('inp-zoom-password') || {}).value || '';
  if (!url) { document.getElementById('inp-url').style.borderColor='var(--red)'; return; }
  if (!selectedClassMode) {
    showToast('Pick "Single Group Class" or "Mixed Group Class" first.', 'error');
    return;
  }
  const btn = document.getElementById('btn-start');
  btn.disabled = true;
  btn.textContent = 'Launching...';
  btn.classList.add('btn-loading');
  btn.style.setProperty('--glow-color','var(--accent)');

  const payload = {url: url, filename: fname, group: grp, class_mode: selectedClassMode};
  if (zoomEmail.trim()) payload.email = zoomEmail.trim();
  if (zoomPassword) payload.password = zoomPassword;

  fetch('/start', {
    method: 'POST',
    headers: {'Content-Type': 'application/json'},
    body: JSON.stringify(payload)
  }).then(r => r.json()).then(d => {
    btn.classList.remove('btn-loading');
    if (d.ok) {
      document.getElementById('landing').style.display = 'none';
      document.getElementById('dashboard').style.display = 'block';
      setEmptyState('tbody-collected', 3, 'No one collected yet');
      setEmptyState('tbody-ignored', 2, 'No ignored entries');
      if (rosterMode && rosterFilename) {
        fetch('/state').then(r2=>r2.json()).then(s=>{
          showDashRosterBanner(s.roster_filename || rosterFilename, s.roster_names || []);
        });
      }
      startTimer();
      listenSSE();
    } else {
      btn.disabled = false;
      btn.textContent = 'Start Tracking';
      showToast(d.error || 'Could not start tracking.', 'error');
    }
  }).catch(() => {
    btn.classList.remove('btn-loading');
    btn.disabled = false;
    btn.textContent = 'Start Tracking';
    showToast('Could not reach the server. Try again.', 'error');
  });
}

function startTimer() {
  startTime = Date.now();
  timerInterval = setInterval(() => {
    const e = Date.now() - startTime;
    const h = String(Math.floor(e/3600000)).padStart(2,'0');
    const m = String(Math.floor((e%3600000)/60000)).padStart(2,'0');
    const s = String(Math.floor((e%60000)/1000)).padStart(2,'0');
    document.getElementById('timer').textContent = h+':'+m+':'+s;
  }, 1000);
}

function listenSSE() {
  if (sseSource) { try { sseSource.close(); } catch(e){} }
  const es = new EventSource('/stream');
  sseSource = es;
  let streamDisconnected = false;
  es.onmessage = function(e) {
    const d = JSON.parse(e.data);
    handleEvent(d);
  };
  es.onopen = function() {
    if (streamDisconnected) currentPhase = '';
    streamDisconnected = false;
    fetch('/state').then(r=>r.json()).then(d=>applyPhase(displayPhase(d.phase, d.stop_requested), false))
      .catch(()=>showToast('Could not refresh meeting status.', 'error'));
  };
  es.onerror = function() {
    streamDisconnected = true;
    document.getElementById('status-pill').className = 'status-pill error';
    document.getElementById('status-text').textContent = 'Dashboard offline';
    const note = document.getElementById('meeting-status-note');
    note.textContent = 'The dashboard lost its connection to the server. Meeting status is unavailable.';
    note.style.display = 'block';
  };
}

const stepMap = {
  launching: ['launch','active',['login','pending'],['join','pending'],['collect','pending']],
  logging_in: ['launch','done',['login','active'],['join','pending'],['collect','pending']],
  logged_in: ['launch','done',['login','done'],['join','pending'],['collect','pending']],
  joining: ['launch','done',['login','done'],['join','active'],['collect','pending']],
  waiting_room: ['launch','done',['login','done'],['join','active'],['collect','pending']],
  in_meeting: ['launch','done',['login','done'],['join','done'],['collect','pending']],
  collecting: ['launch','done',['login','done'],['join','done'],['collect','active']],
  done: ['launch','done',['login','done'],['join','done'],['collect','done']],
  error: ['launch','done',['login','done'],['join','error'],['collect','pending']],
};

function setStep(id, cls) {
  const el = document.getElementById('si-'+id);
  el.className = 'step-icon ' + cls;
  if (!el.dataset.n) el.dataset.n = el.textContent.replace(/[^0-9]/g,'');
  if (cls === 'done') el.innerHTML = '<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="3" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M5 12l5 5 9-10"/></svg>';
  else if (cls === 'error') el.innerHTML = '<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="3" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M6 6l12 12M18 6L6 18"/></svg>';
  else el.textContent = el.dataset.n;
  const row = document.getElementById('step-'+id);
  row.querySelector('.step-text').className = 'step-text' + (cls==='active' ? ' active' : '');
}

function displayPhase(phase, stopRequested) {
  return stopRequested && !['ended','disconnected','done','error'].includes(phase) ? 'stopping' : phase;
}

function applyPhase(p, animate) {
    const terminalPhases = ['ended','disconnected','done','error'];
    if ((currentPhase === 'stopping' || terminalPhases.includes(currentPhase)) &&
        !terminalPhases.includes(p)) return;
    if (!p || p === 'idle' || p === currentPhase) return;
    currentPhase = p;
    const pill = document.getElementById('status-pill');
    const ptxt = document.getElementById('status-text');
    const note = document.getElementById('meeting-status-note');
    let message = '';
    if (p==='in_meeting') { if (animate) triggerScan(); pill.className='status-pill live'; ptxt.textContent='Live'; }
    else if (p==='collecting') { pill.className='status-pill live'; ptxt.textContent='Live'; }
    else if (p==='reconnecting') { pill.className='status-pill connecting'; ptxt.textContent='Reconnecting'; message='Connection interrupted. Checking whether the meeting is still available.'; }
    else if (p==='stopping') { pill.className='status-pill connecting'; ptxt.textContent='Stopping'; message='Preparing attendance for export. This may take a few seconds.'; }
    else if (p==='ended') { pill.className='status-pill done'; ptxt.textContent='Meeting ended'; message='Zoom reported that the meeting has ended. You can save the attendance collected so far.'; }
    else if (p==='disconnected') { pill.className='status-pill error'; ptxt.textContent='Disconnected'; message='The bot lost its connection. The meeting may still be ongoing. You can save the attendance collected so far.'; }
    else if (p==='done') { pill.className='status-pill done'; ptxt.textContent='Stopped'; message='Attendance tracking stopped. The meeting may still be ongoing.'; }
    else if (p==='error') { pill.className='status-pill error'; ptxt.textContent='Error'; message='Attendance tracking stopped because of an error. You can save the attendance collected so far.'; }
    else if (p==='waiting_room') { pill.className='status-pill connecting'; ptxt.textContent='Waiting Room'; }
    else { pill.className='status-pill connecting'; ptxt.textContent='Connecting'; }
    note.textContent = message;
    note.style.display = message ? 'block' : 'none';
    const terminal = terminalPhases.includes(p);
    const saveButton = document.getElementById('btn-save');
    saveButton.classList.toggle('is-preparing', p === 'stopping');
    if (p === 'stopping') {
      document.getElementById('btn-stop').style.display='none';
      saveButton.disabled=true;
      saveButton.textContent='Preparing export...';
      saveButton.setAttribute('aria-busy', 'true');
    }
    if (terminal) {
      clearInterval(timerInterval);
      saveButton.disabled=false;
      saveButton.textContent='Save & Export';
      saveButton.removeAttribute('aria-busy');
      document.getElementById('btn-stop').style.display='none';
      document.getElementById('btn-email').disabled=false;
      if (!document.getElementById('btn-new-session')) {
        const ns = document.createElement('button');
        ns.id = 'btn-new-session';
        ns.className = 'btn-stop';
        ns.style.cssText = 'background:var(--accent);color:#fff;border:none;display:inline-flex';
        ns.textContent = 'New Session';
        ns.onclick = function() { newSession(); };
        document.querySelector('.actions-bar').prepend(ns);
      }
      document.getElementById('btn-new-session').style.display = '';
    }

    const steps = ['launch','login','join','collect'];
    const map = {launching:['active','pending','pending','pending'],logging_in:['done','active','pending','pending'],logged_in:['done','done','pending','pending'],joining:['done','done','active','pending'],waiting_room:['done','done','active','pending'],in_meeting:['done','done','done','pending'],collecting:['done','done','done','active'],done:['done','done','done','done'],error:['done','done','error','pending']};
    const st = map[p] || map.launching;
    steps.forEach((s,i) => setStep(s, st[i]));
    if (p==='collecting'||terminal) document.getElementById('steps-panel').style.display='none';
}

function handleEvent(d) {
  if (d.type === 'phase' || d.type === 'phase_sync') {
    applyPhase(displayPhase(d.phase, d.stop_requested), d.type === 'phase');
  }

  if (d.type === 'stats') {
    document.getElementById('sv-total').textContent = d.total || 0;
    document.getElementById('sv-collected').textContent = d.collected || 0;
    document.getElementById('sv-ignored').textContent = d.ignored || 0;
    document.getElementById('sv-groups').textContent = d.groups && d.groups.length ? d.groups.join(', ') : '-';
    document.getElementById('tc-collected').textContent = d.collected || 0;
    document.getElementById('tc-ignored').textContent = d.ignored || 0;
    if (typeof d.absent === 'number' && d.absent > 0) {
      document.getElementById('absent-count').textContent = '(' + d.absent + ')';
    }
  }

  if (d.type === 'name') {
    if (d.status === 'collected') {
      const exists = collectedRows.find(r => r.name === d.name);
      if (!exists) {
        collectedRows.push(d);
        const tbody = document.getElementById('tbody-collected');
        const tr = document.createElement('tr');
        tr.className = 'row-new';
        tr.innerHTML = \`<td>\${collectedRows.length}</td><td>\${esc(d.name)}</td><td><span class="badge badge-green">\${d.student_id ? esc(d.student_id) : 'N/A'}</span></td>\`;
        tbody.appendChild(tr);
        setEmptyState('tbody-collected', 3, 'No one collected yet');
      }
    } else {
      const exists = ignoredRows.find(r => r.name === d.name);
      if (!exists) {
        ignoredRows.push(d);
        const tbody = document.getElementById('tbody-ignored');
        const tr = document.createElement('tr');
        tr.className = 'row-new';
        tr.innerHTML = \`<td>\${esc(d.name)}</td><td><span class="badge badge-red">\${esc(d.reason)}</span></td>\`;
        tbody.appendChild(tr);
        setEmptyState('tbody-ignored', 2, 'No ignored entries');
      }
    }
  }

  if (d.type === 'rebuild') {
    rebuildTables(d.collected || [], d.ignored || [], d.absent || []);
  }

  if (d.type === 'log') {
    const log = document.getElementById('log-scroll');
    const now = new Date().toLocaleTimeString('en-US',{hour12:false});
    const div = document.createElement('div');
    div.className = 'log-line';
    div.innerHTML = \`<span class="ts">\${now}</span>\${esc(d.text)}\`;
    log.appendChild(div);
    log.scrollTop = log.scrollHeight;
  }

  if (d.type === 'error') {
    showToast(d.text, 'error');
  }
}

function esc(s) { const d=document.createElement('div'); d.textContent=s; return d.innerHTML; }

function stopCollection() {
  const btn=document.getElementById('btn-stop');
  btn.classList.add('btn-loading');btn.style.setProperty('--glow-color','var(--red)');
  btn.textContent='Stopping...';
  fetch('/stop', {method:'POST'}).then(r=>r.json()).then(d=>{
    if (d.ok) {
      applyPhase(displayPhase(d.phase, d.stop_requested), false);
    } else {
      showToast(d.error || 'Could not stop collection.', 'error');
    }
  }).catch(()=>showToast('Could not stop collection. Check your connection and try again.', 'error'))
  .finally(()=>{
    btn.classList.remove('btn-loading');
    btn.textContent='Stop Collection';
  });
}

function newSession() {
  if (sseSource) { try { sseSource.close(); } catch(e){} sseSource = null; }
  clearInterval(timerInterval);
  currentPhase = '';
  document.getElementById('dashboard').style.display = 'none';
  document.getElementById('landing').style.display = '';
  const ns = document.getElementById('btn-new-session');
  if (ns) ns.remove();
  document.getElementById('btn-stop').style.display = '';
  document.getElementById('btn-stop').textContent = 'Stop Collection';
  document.getElementById('btn-stop').classList.remove('btn-loading');
  const save = document.getElementById('btn-save');
  save.disabled = true; save.textContent = 'Save & Export';
  toggleExportMenu(false);
  document.getElementById('btn-email').disabled = true;
  document.getElementById('timer').textContent = '00:00:00';
  document.getElementById('steps-panel').style.display = '';
  document.getElementById('log-scroll').innerHTML = '';
  const note = document.getElementById('meeting-status-note');
  note.textContent = ''; note.style.display = 'none';
  document.getElementById('inp-url').value = '';
  document.getElementById('inp-url').style.borderColor = '';
  const btn = document.getElementById('btn-start');
  btn.disabled = false; btn.textContent = 'Start Tracking'; btn.classList.remove('btn-loading');
}

function toggleExportMenu(force) {
  const menu = document.getElementById('export-menu');
  const open = typeof force === 'boolean' ? force : menu.hidden;
  menu.hidden = !open;
  document.getElementById('btn-save').setAttribute('aria-expanded', String(open));
  if (open) menu.querySelector('button').focus();
}

document.addEventListener('click', function(e) {
  if (!document.getElementById('export-picker').contains(e.target)) toggleExportMenu(false);
});
document.addEventListener('keydown', function(e) {
  if (e.key === 'Escape' && !document.getElementById('export-menu').hidden) {
    toggleExportMenu(false);
    document.getElementById('btn-save').focus();
  }
});

function saveExport(format) {
  toggleExportMenu(false);
  const btn = document.getElementById('btn-save');
  btn.disabled = true; btn.textContent = 'Saving...';
  btn.classList.add('btn-loading');btn.style.setProperty('--glow-color','var(--green)');
  fetch('/save',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({format})})
  .then(r=>r.json()).then(d=>{
    if(d.ok){
      showToast('Saved to '+d.path,'success');
      window.location.href='/download?format='+encodeURIComponent(format);
    } else {
      showToast(d.error||'Save failed','error');
    }
  }).catch(()=>showToast('Could not save the file. Check your connection and try again.', 'error'))
  .finally(()=>{
    btn.classList.remove('btn-loading');
    btn.textContent='Save & Export';
    btn.disabled=false;
  });
}

let selectedEmailFormat = 'pdf';
function pickFormat(btn) {
  document.querySelectorAll('.fmt-btn').forEach(b => b.classList.remove('active'));
  btn.classList.add('active');
  selectedEmailFormat = btn.getAttribute('data-fmt');
}
function openEmailModal(){
  document.getElementById('email-result').style.display='none';
  document.getElementById('email-modal').classList.add('active');
  document.getElementById('email-course').focus();
}
function closeEmailModal(){document.getElementById('email-modal').classList.remove('active');}

function sendEmail(){
  const course = document.getElementById('email-course').value.trim();
  const raw = document.getElementById('email-to').value.trim();
  const addrs = raw.split(',').map(s=>s.trim()).filter(Boolean);
  const result = document.getElementById('email-result');
  result.style.display='none';
  if(!course){document.getElementById('email-course').style.borderColor='var(--red)';return;}
  document.getElementById('email-course').style.borderColor='';
  if(!addrs.length||addrs.some(a=>!a.includes('@'))){document.getElementById('email-to').style.borderColor='var(--red)';return;}
  document.getElementById('email-to').style.borderColor='';
  const btn=document.getElementById('btn-send-email');
  btn.disabled=true;btn.textContent='Sending...';
  btn.classList.add('btn-loading');btn.style.setProperty('--glow-color','var(--accent)');
  fetch('/email',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({to:raw,format:selectedEmailFormat,course:course})})
  .then(r=>r.json()).then(d=>{
    btn.classList.remove('btn-loading');
    btn.textContent='Send';btn.disabled=false;
    if(d.ok){
      result.style.display='block';result.style.background='#1a7f5a';result.style.color='#fff';
      result.textContent='Email sent successfully to '+addrs.join(', ');
      showToast('Email sent!','success');
    } else {
      result.style.display='block';result.style.background='#b91c1c';result.style.color='#fff';
      result.textContent='Failed: '+(d.error||'Unknown error');
      showToast(d.error||'Send failed','error');
    }
  }).catch(()=>{btn.classList.remove('btn-loading');btn.textContent='Send';btn.disabled=false;
    result.style.display='block';result.style.background='#b91c1c';result.style.color='#fff';
    result.textContent='Network error. Check your connection.';
    showToast('Network error','error');
  });
}

document.getElementById('email-to').addEventListener('keydown',function(e){if(e.key==='Enter')sendEmail();});
document.getElementById('email-course').addEventListener('keydown',function(e){if(e.key==='Enter')document.getElementById('email-to').focus();});
document.getElementById('email-modal').addEventListener('click',function(e){if(e.target===this)closeEmailModal();});

function showToast(msg, type) {
  const t = document.createElement('div');
  t.className = 'toast ' + type;
  t.textContent = msg;
  document.body.appendChild(t);
  setTimeout(()=>t.remove(), 3000);
}

document.getElementById('search-collected').addEventListener('input', function(e){
  const q = e.target.value.toLowerCase();
  document.querySelectorAll('#tbody-collected tr:not(.empty-row)').forEach(r=>{
    r.style.display = r.textContent.toLowerCase().includes(q) ? '' : 'none';
  });
});
document.getElementById('search-ignored').addEventListener('input', function(e){
  const q = e.target.value.toLowerCase();
  document.querySelectorAll('#tbody-ignored tr:not(.empty-row)').forEach(r=>{
    r.style.display = r.textContent.toLowerCase().includes(q) ? '' : 'none';
  });
});
document.getElementById('search-absent').addEventListener('input', function(e){
  const q = e.target.value.toLowerCase();
  document.querySelectorAll('#tbody-absent tr:not(.empty-row)').forEach(r=>{
    r.style.display = r.textContent.toLowerCase().includes(q) ? '' : 'none';
  });
});

function rebuildTables(coll, ign, abs) {
  collectedRows = coll;
  ignoredRows = ign;
  absentRows = abs || [];
  const tc = document.getElementById('tbody-collected');
  tc.innerHTML = '';
  coll.forEach((d, i) => {
    const tr = document.createElement('tr');
    tr.innerHTML = \`<td>\${i+1}</td><td>\${esc(d.name)}</td><td><span class="badge badge-green">\${d.student_id||'N/A'}</span></td>\`;
    tc.appendChild(tr);
  });
  setEmptyState('tbody-collected', 3, 'No one collected yet');
  const ti = document.getElementById('tbody-ignored');
  ti.innerHTML = '';
  ign.forEach(d => {
    const tr = document.createElement('tr');
    tr.innerHTML = \`<td>\${esc(d.name)}</td><td><span class="badge badge-red">\${esc(d.reason||'')}</span></td>\`;
    ti.appendChild(tr);
  });
  setEmptyState('tbody-ignored', 2, 'No ignored entries');
  document.getElementById('tc-collected').textContent = coll.length;
  document.getElementById('tc-ignored').textContent = ign.length;
  const abSec = document.getElementById('absent-section');
  const ta = document.getElementById('tbody-absent');
  if (absentRows.length > 0) {
    abSec.style.display = '';
    ta.innerHTML = '';
    absentRows.forEach(d => {
      const tr = document.createElement('tr');
      tr.innerHTML = \`<td>\${esc(d.name)}</td><td>\${d.student_id ? esc(d.student_id) : '-'}</td>\`;
      ta.appendChild(tr);
    });
    setEmptyState('tbody-absent', 2, 'No absences recorded');
    document.getElementById('absent-count').textContent = '(' + absentRows.length + ')';
  } else {
    abSec.style.display = 'none';
    ta.innerHTML = '';
    document.getElementById('absent-count').textContent = '';
  }
}

function showDashRosterBanner(fname, names) {
  const banner = document.getElementById('dash-roster-banner');
  if (!banner || !fname) return;
  banner.style.display = 'block';
  document.getElementById('dash-roster-fname').textContent = fname;
  document.getElementById('dash-roster-count').textContent = (names||[]).length + ' students';
  renderRosterPreview(names || [], fname, document.getElementById('dash-roster-list'));
}

// Restore state on page load / refresh
fetch('/state').then(r=>r.json()).then(d=>{
  if (d.roster_mode) {
    rosterMode = true;
    rosterFilename = d.roster_filename || '';
    const cb = document.getElementById('roster-toggle');
    if (cb) { cb.checked = true; toggleRoster(); }
    if (d.roster_names && d.roster_names.length) {
      const dz = document.getElementById('roster-dropzone');
      const pv = document.getElementById('roster-preview');
      if (dz) dz.style.display = 'none';
      if (pv) {
        pv.style.display = 'block';
        document.getElementById('roster-file-label').textContent = rosterFilename;
        document.getElementById('roster-file-count').textContent = d.roster_count + ' students';
        renderRosterPreview(d.roster_names, rosterFilename, document.getElementById('roster-preview-list'));
      }
    }
  }
  if (d.phase && d.phase !== 'idle') {
    document.getElementById('landing').style.display='none';
    document.getElementById('dashboard').style.display='block';
    rebuildTables(d.collected || [], d.ignored || [], d.absent || []);
    document.getElementById('sv-total').textContent = d.total || 0;
    document.getElementById('sv-collected').textContent = (d.collected||[]).length;
    document.getElementById('sv-ignored').textContent = (d.ignored||[]).length;
    document.getElementById('sv-groups').textContent = d.groups && d.groups.length ? d.groups.join(', ') : '-';
    document.getElementById('tc-collected').textContent = (d.collected||[]).length;
    document.getElementById('tc-ignored').textContent = (d.ignored||[]).length;
    if (d.roster_mode && d.roster_filename) {
      showDashRosterBanner(d.roster_filename, d.roster_names || []);
    }
    startTimer();
    applyPhase(displayPhase(d.phase, d.stop_requested), false);
    listenSSE();
  }
});

document.getElementById('inp-url').addEventListener('keydown', function(e){
  if(e.key==='Enter') document.getElementById('inp-file').focus();
});
document.getElementById('inp-file').addEventListener('keydown', function(e){
  if(e.key==='Enter') startTracking();
});

// Generate scan bars
(function(){
  const bars = document.getElementById('scan-bars');
  for(let i=0;i<24;i++){
    const b = document.createElement('div');
    b.className='scan-bar';
    const h = 8 + Math.random()*28;
    b.style.height=h+'px';
    b.style.animationDelay=(Math.random()*0.5)+'s';
    b.style.animationDuration=(0.3+Math.random()*0.5)+'s';
    bars.appendChild(b);
  }
})();

function triggerScan(){
  const overlay = document.getElementById('scan-overlay');
  overlay.classList.add('active');
  setTimeout(()=>{
    overlay.classList.remove('active');
  }, 3500);
}
</script>
</body>
</html>`;

const localDate = date => `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}-${String(date.getDate()).padStart(2, '0')}`;
const timestamp = date => `${localDate(date).replace(/-/g, '')}_${[date.getHours(), date.getMinutes(), date.getSeconds()].map(v => String(v).padStart(2, '0')).join('')}`;

async function configuredZoomCredentials(email = TEST_ZOOM_EMAIL, password = TEST_ZOOM_PASSWORD, environment = process.env) {
  const emailSet = Boolean(email && email !== 'YOUR_ZOOM_EMAIL');
  const passwordSet = Boolean(password && password !== 'YOUR_ZOOM_PASSWORD');
  if (emailSet || passwordSet) return {email: emailSet ? email.trim() : '', password: passwordSet ? password : ''};
  if (environment.ZOOM_EMAIL || environment.ZOOM_PASSWORD) return {email: (environment.ZOOM_EMAIL || '').trim(), password: environment.ZOOM_PASSWORD || ''};
  return fetchZoomCreds();
}

function esc_html(s) { return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;'); }

function createApp(options = {}) {
  const app = express(), clients = new Set(), savedPaths = new Map();
  let latestPath = null, running = false;
  const emit = (type, fields = {}) => {
    if (type === 'phase') {
      attendance.state.phase = fields.phase || attendance.state.phase;
      fields.stop_requested = attendance.state.stop;
    }
    const data = `data: ${JSON.stringify({type, ...fields})}\n\n`;
    for (const client of clients) client.write(data);
  };
  const attendance = new Attendance(emit);
  app.use(express.json({limit: '1mb'}));
  const upload = multer({storage: multer.memoryStorage(), limits: {fileSize: 10 * 1024 * 1024}});
  const save = {xlsx: saveExcel, csv: saveCsv, pdf: savePdf};

  app.get('/', (req, res) => res.type('html').send(DASHBOARD_HTML));
  app.get('/stream', (req, res) => {
    res.set({'Content-Type': 'text/event-stream', 'Cache-Control': 'no-cache', 'X-Accel-Buffering': 'no'});
    res.flushHeaders();
    clients.add(res);
    const sync = () => res.write(`data: ${JSON.stringify({type: 'phase_sync', phase: attendance.state.phase, stop_requested: attendance.state.stop})}\n\n`);
    sync();
    const timer = setInterval(sync, 2000);
    req.on('close', () => { clearInterval(timer); clients.delete(res); });
  });
  app.post('/upload-roster', upload.single('file'), async (req, res) => {
    if (!req.file || !req.file.originalname) return res.json({ok: false, error: 'No file'});
    const filename = path.basename(req.file.originalname);
    if (!['.txt', '.json', '.md', '.xlsx'].includes(path.extname(filename).toLowerCase())) {
      return res.json({ok: false, error: 'Unsupported format. Use .txt, .json, .md, or .xlsx'});
    }
    try {
      const entries = await parseRoster(req.file.buffer, filename);
      if (!entries.length) return res.json({ok: false, error: 'No names found in file'});
      attendance.roster = entries;
      attendance.rosterMode = true;
      attendance.rosterFilename = filename;
      return res.json({ok: true, count: entries.length, filename, names: entries});
    } catch (error) { return res.json({ok: false, error: error.message}); }
  });
  app.post('/clear-roster', (req, res) => {
    attendance.roster = []; attendance.rosterMode = false; attendance.rosterFilename = ''; attendance.state.absent = [];
    res.json({ok: true});
  });
  app.post('/start', async (req, res) => {
    const data = req.body || {};
    const url = typeof data.url === 'string' ? data.url.trim() : '';
    let filename = typeof data.filename === 'string' ? data.filename.trim() : '';
    const group = typeof data.group === 'string' ? data.group.trim().toUpperCase() : '';
    const classMode = typeof data.class_mode === 'string' ? data.class_mode.trim().toLowerCase() : '';
    const email = typeof data.email === 'string' ? data.email.trim() : '';
    const password = typeof data.password === 'string' ? data.password : '';
    if (!url) return res.json({ok: false, error: 'No URL'});
    if (!isZoomUrl(url)) return res.json({ok: false, error: 'Enter a valid HTTPS Zoom meeting link.'});
    if (!['single', 'mixed'].includes(classMode)) return res.json({ok: false, error: 'Pick "Single Group Class" or "Mixed Group Class" first.'});
    if (running) return res.json({ok: false, error: 'A session is already running. Stop it first.'});
    if (Boolean(email) !== Boolean(password)) return res.json({ok: false, error: 'Enter both the Zoom email and password, or leave both blank.'});
    const configured = await configuredZoomCredentials();
    if (!email && !(configured.email && configured.password)) {
      return res.json({ok: false, error: 'Could not load Zoom credentials. Enter them on the dashboard or set ZOOM_EMAIL and ZOOM_PASSWORD in .env.'});
    }
    filename = filename.replace(/\.(xlsx|csv|pdf)$/i, '').replace(/[/\\:*?"<>|]/g, '_') || `attendance_${timestamp(new Date())}`;
    if (/^[A-Z]$/.test(group)) attendance.myGroup = group;
    attendance.classMode = classMode;
    attendance.seen.clear(); attendance.groups.clear(); savedPaths.clear(); latestPath = null;
    Object.assign(attendance.state, {meeting_url: url, filename, meeting_date: localDate(new Date()),
      stop: false, phase: 'launching', collected: [], ignored: [], absent: [], total_in_meeting: 0});
    running = true;
    const credentials = email ? {email, password} : configured;
    setImmediate(() => {
      Promise.resolve((options.runBot || runBot)(attendance, emit, url, credentials))
        .catch(error => { emit('phase', {phase: 'error'}); emit('error', {text: error.message}); })
        .finally(() => { running = false; });
    });
    return res.json({ok: true});
  });
  app.post('/stop', (req, res) => {
    attendance.state.stop = true;
    res.json({ok: true, phase: attendance.state.phase, stop_requested: true});
  });
  app.post('/save', async (req, res) => {
    const format = req.body?.format;
    if (!Object.hasOwn(save, format)) return res.status(400).json({ok: false, error: 'Choose Excel, CSV, or PDF.'});
    try {
      const desktop = options.desktop || desktopPath();
      await fsp.mkdir(desktop, {recursive: true});
      const filepath = path.join(desktop, `${attendance.state.filename || 'attendance'}.${format}`);
      await save[format](filepath, attendanceReport(attendance));
      savedPaths.set(format, filepath); latestPath = filepath;
      return res.json({ok: true, path: filepath});
    } catch (error) { return res.json({ok: false, error: error.message}); }
  });
  function download(filepath, res) {
    if (!filepath || !fs.existsSync(filepath)) return res.status(404).send('No file');
    return res.download(filepath);
  }
  app.get('/download', (req, res) => download(req.query.format ? savedPaths.get(req.query.format) : latestPath, res));
  app.get('/download-csv', (req, res) => download(savedPaths.get('csv'), res));
  app.get('/state', (req, res) => {
    const s = attendance.state;
    res.json({phase: s.phase, stop_requested: s.stop, total: s.total_in_meeting, collected: s.collected,
      ignored: s.ignored, absent: s.absent.map(({name, student_id}) => ({name, student_id})),
      groups: [...attendance.groups].sort(), mixed: attendance.isMixed(), class_mode: attendance.classMode,
      my_group: attendance.myGroup, roster_mode: attendance.rosterMode, roster_count: attendance.roster.length,
      roster_filename: attendance.rosterFilename, roster_names: attendance.roster});
  });
  app.get('/summary', (req, res) => {
    const s = attendance.state, now = new Date();
    const lines = [`Attendance Summary - ${s.filename || 'attendance'}`, `Generated: ${localDate(now)} ${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`,
      '', `Present: ${s.collected.length}`, `Absent: ${s.absent.length}`, `Ignored: ${s.ignored.length}`, ''];
    if (s.collected.length) lines.push('Present:', ...s.collected.map(v => `  - ${v.name}`));
    if (s.absent.length) lines.push('', 'Absent:', ...s.absent.map(v => `  - ${v.name}`));
    res.json({ok: true, text: lines.join('\n')});
  });
  app.get('/smtp-status', async (req, res) => { const c = await fetchSmtpCreds(); res.json({configured: Boolean(c.email && c.password)}); });
  app.post('/email', async (req, res) => {
    const recipients = typeof req.body?.to === 'string' ? req.body.to.split(',').map(s => s.trim()).filter(Boolean) : [];
    if (!recipients.length || recipients.some(e => !e.includes('@'))) return res.json({ok: false, error: 'Enter a valid email address.'});
    const course = typeof req.body?.course === 'string' ? req.body.course.trim() : '';
    if (!course) return res.json({ok: false, error: 'Enter the course name.'});
    const formats = req.body?.format === 'all' ? ['xlsx', 'csv', 'pdf'] : [req.body?.format || 'pdf'];
    if (formats.some(f => !Object.hasOwn(save, f))) return res.json({ok: false, error: 'Invalid format selected.'});
    const smtp = await fetchSmtpCreds();
    if (!smtp.email || !smtp.password) return res.json({ok: false, error: 'SMTP credentials not configured.'});
    const report = attendanceReport(attendance);
    const collected = report.present || [];
    const absent = report.absent || [];
    const ignored = report.ignored || [];
    const totalPresent = collected.length;
    const totalAbsent = absent.length;
    const totalIgnored = ignored.length;
    const groups = [...attendance.groups].sort();
    const isMixed = attendance.isMixed();
    const dateStr = new Date().toLocaleDateString('en-US', {weekday:'long',year:'numeric',month:'long',day:'numeric'});
    const timeStr = new Date().toLocaleTimeString('en-US', {hour:'2-digit',minute:'2-digit'});
    try {
      const tmpDir = path.join(__dirname, 'tmp');
      await fsp.mkdir(tmpDir, {recursive: true});
      const attachments = [];
      for (const fmt of formats) {
        const fp = path.join(tmpDir, `attendance_${course.replace(/[^a-zA-Z0-9]/g,'_')}.${fmt}`);
        await save[fmt](fp, report);
        attachments.push({filename: path.basename(fp), path: fp});
      }
      const e = esc_html;
      const presentRows = collected.slice(0, 50).map((s, i) =>
        `<tr style="border-bottom:1px solid #eee"><td style="padding:8px 12px;color:#666">${i+1}</td><td style="padding:8px 12px">${e(s.name)}</td><td style="padding:8px 12px;color:#666">${e(s.student_id||'-')}</td>${isMixed?'<td style="padding:8px 12px;color:#666">'+e(s.group||'-')+'</td>':''}</tr>`
      ).join('');
      const moreNote = collected.length > 50 ? `<p style="color:#888;font-size:13px;margin-top:4px">...and ${collected.length - 50} more (see attachment)</p>` : '';
      const html = `<!DOCTYPE html><html><head><meta charset="utf-8"></head><body style="margin:0;padding:0;background:#f4f6f8;font-family:'Segoe UI',Roboto,Arial,sans-serif">
<div style="max-width:640px;margin:0 auto;padding:24px 16px">
<div style="background:#ffffff;border-radius:12px;overflow:hidden;box-shadow:0 2px 12px rgba(0,0,0,0.08)">
<div style="background:linear-gradient(135deg,#1a73e8,#0d47a1);padding:32px 28px;text-align:center">
  <h1 style="margin:0;color:#ffffff;font-size:22px;font-weight:700">Attendance Report</h1>
  <p style="margin:6px 0 0;color:rgba(255,255,255,0.85);font-size:14px">${e(course)}</p>
</div>
<div style="padding:28px">
<p style="color:#333;font-size:15px;line-height:1.6;margin:0 0 20px">
  During the <strong>${e(course)}</strong> class held on <strong>${dateStr}</strong>, <strong style="color:#1a73e8">${totalPresent} student${totalPresent!==1?'s':''}</strong> ${totalPresent!==1?'were':'was'} present${totalAbsent ? ' and <strong style="color:#c62828">' + totalAbsent + '</strong> ' + (totalAbsent!==1?'were':'was') + ' absent' : ''}.${totalIgnored ? ' ' + totalIgnored + ' participant' + (totalIgnored!==1?'s were':' was') + ' ignored (non-matching names).' : ''}
</p>
<div style="display:flex;gap:12px;margin-bottom:24px;text-align:center">
  <div style="flex:1;background:#e8f5e9;border-radius:8px;padding:16px 12px">
    <div style="font-size:28px;font-weight:700;color:#2e7d32">${totalPresent}</div>
    <div style="font-size:11px;color:#558b2f;text-transform:uppercase;letter-spacing:0.5px;margin-top:2px">Present</div>
  </div>
  ${totalAbsent?'<div style="flex:1;background:#ffebee;border-radius:8px;padding:16px 12px"><div style="font-size:28px;font-weight:700;color:#c62828">'+totalAbsent+'</div><div style="font-size:11px;color:#b71c1c;text-transform:uppercase;letter-spacing:0.5px;margin-top:2px">Absent</div></div>':''}
  ${totalIgnored?'<div style="flex:1;background:#fff3e0;border-radius:8px;padding:16px 12px"><div style="font-size:28px;font-weight:700;color:#e65100">'+totalIgnored+'</div><div style="font-size:11px;color:#bf360c;text-transform:uppercase;letter-spacing:0.5px;margin-top:2px">Ignored</div></div>':''}
</div>
${groups.length?'<p style="color:#555;font-size:13px;margin:0 0 16px"><strong>Groups detected:</strong> '+groups.join(', ')+'</p>':''}
${totalPresent?`<h3 style="margin:0 0 8px;font-size:14px;color:#333;text-transform:uppercase;letter-spacing:0.5px">Present Students</h3>
<div style="border:1px solid #e0e0e0;border-radius:8px;overflow:hidden">
<table style="width:100%;border-collapse:collapse;font-size:13px">
<thead><tr style="background:#f5f5f5"><th style="padding:10px 12px;text-align:left;color:#666;font-weight:600">#</th><th style="padding:10px 12px;text-align:left;color:#666;font-weight:600">Name</th><th style="padding:10px 12px;text-align:left;color:#666;font-weight:600">Student ID</th>${isMixed?'<th style="padding:10px 12px;text-align:left;color:#666;font-weight:600">Group</th>':''}</tr></thead>
<tbody>${presentRows}</tbody>
</table></div>${moreNote}`:''}
<div style="margin-top:28px;padding-top:16px;border-top:1px solid #eee">
  <p style="color:#888;font-size:12px;margin:0;text-align:center">
    Generated on ${dateStr} at ${timeStr} &bull; Attendance Companion
  </p>
</div>
</div></div></div></body></html>`;
      const transport = (options.createTransport || nodemailer.createTransport)({host: 'smtp.gmail.com', port: 587, secure: false, requireTLS: true,
        connectionTimeout: 15000, auth: {user: smtp.email, pass: smtp.password}});
      await transport.sendMail({from: `"Attendance Companion" <${smtp.email}>`, to: recipients,
        subject: `${course} - Attendance Report (${totalPresent} Present)`,
        html, text: `Attendance Report for ${course}\n\n${totalPresent} students present${totalAbsent ? ', ' + totalAbsent + ' absent' : ''}.\n\nGenerated on ${dateStr} at ${timeStr} by Attendance Companion.\nSee attached file(s) for full details.\n`,
        attachments});
      for (const a of attachments) fs.unlink(a.path, () => {});
      return res.json({ok: true, message: 'Sent', error: null});
    } catch (error) { return res.json({ok: false, message: null, error: error.message}); }
  });
  app.use((error, req, res, next) => {
    if (res.headersSent) return next(error);
    res.status(400).json({ok: false, error: error.message});
  });
  return {app, attendance, emit};
}

if (require.main === module) {
  const {app} = createApp();
  const server = app.listen(0, '127.0.0.1', () => {
    const url = `http://127.0.0.1:${server.address().port}`;
    console.log(`\n  Attendance Companion Dashboard\n  Open: ${url}\n`);
    const command = process.platform === 'win32' ? 'rundll32' : process.platform === 'darwin' ? 'open' : 'xdg-open';
    const args = process.platform === 'win32' ? ['url.dll,FileProtocolHandler', url] : [url];
    const child = spawn(command, args, {stdio: 'ignore'});
    child.on('error', error => console.error(`Could not open the browser: ${error.message}`));
  });
}

module.exports = {createApp, configuredZoomCredentials};
