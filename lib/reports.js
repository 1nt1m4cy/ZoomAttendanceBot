'use strict';

const fs = require('node:fs/promises');
const path = require('node:path');
const os = require('node:os');
const ExcelJS = require('exceljs');
const {chromium} = require('playwright');
const {stripAvatarInitials} = require('./attendance');

function desktopPath() {
  const home = os.homedir(), desktop = path.join(home, 'Desktop');
  if (require('node:fs').existsSync(desktop)) return desktop;
  if (process.platform === 'win32') return path.join(home, 'OneDrive', 'Desktop');
  return home;
}

function attendanceReport(attendance) {
  const date = attendance.state.meeting_date || new Date().toLocaleDateString('en-CA');
  const [year, month, day] = date.split('-').map(Number);
  return {
    date: new Intl.DateTimeFormat('en-GB', {day: 'numeric', month: 'long', year: 'numeric'}).format(new Date(year, month - 1, day)),
    present: attendance.state.collected.map(entry => ({
      ...entry, name: attendance.rosterMode ? entry.name.trim().replace(/\s+/g, ' ') : stripAvatarInitials(entry.name.trim().replace(/\s+/g, ' ')),
    })),
    absent: attendance.state.absent.map(entry => ({...entry})),
  };
}

async function saveExcel(filepath, report) {
  const workbook = new ExcelJS.Workbook(), sheet = workbook.addWorksheet('Attendance');
  sheet.columns = [{width: 8}, {width: 42}, {width: 22}];
  sheet.mergeCells('A1:C1');
  sheet.getCell('A1').value = 'Attendance';
  sheet.getCell('A1').font = {bold: true, size: 20, color: {argb: 'FF17365D'}};
  sheet.getRow(1).height = 30;
  sheet.mergeCells('A2:C2');
  sheet.getCell('A2').value = `Date: ${report.date}`;
  sheet.getCell('A2').font = {size: 11, color: {argb: 'FF526579'}};
  sheet.views = [{state: 'frozen', ySplit: 5}];
  sheet.pageSetup = {fitToPage: true, fitToWidth: 1, fitToHeight: 0};
  function section(title, rows) {
    sheet.addRow([]);
    const heading = sheet.addRow([title]);
    sheet.mergeCells(heading.number, 1, heading.number, 3);
    heading.getCell(1).font = {bold: true, size: 12, color: {argb: 'FF17365D'}};
    const header = sheet.addRow(['No', 'Name', 'Student ID']);
    header.eachCell(cell => {
      cell.font = {bold: true, color: {argb: 'FFFFFFFF'}};
      cell.fill = {type: 'pattern', pattern: 'solid', fgColor: {argb: 'FF254C73'}};
      cell.alignment = {vertical: 'middle'};
    });
    rows.forEach((entry, i) => {
      const row = sheet.addRow([i + 1, String(entry.name), String(entry.student_id || '')]);
      row.eachCell({includeEmpty: true}, cell => {
        cell.border = {bottom: {style: 'thin', color: {argb: 'FFDFE5EB'}}};
        cell.alignment = {vertical: 'middle', wrapText: true};
        if (i % 2 === 1) cell.fill = {type: 'pattern', pattern: 'solid', fgColor: {argb: 'FFF3F6F9'}};
      });
    });
  }
  section('Present', report.present);
  if (report.absent.length) section('Absent', report.absent);
  await workbook.xlsx.writeFile(filepath);
}

function csvCell(value) {
  let text = String(value ?? '');
  if (/^[\t\r\n]/.test(text) || /^[\s]*[=+\-@]/.test(text)) text = `'${text}`;
  return /[",\r\n]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
}
async function saveCsv(filepath, report) {
  const rows = [['Attendance', '', ''], ['Date', report.date, '']];
  for (const [title, entries] of [['Present', report.present], ['Absent', report.absent]]) {
    if (title === 'Absent' && !entries.length) continue;
    rows.push(['', '', ''], [title, '', ''], ['No', 'Name', 'Student ID']);
    entries.forEach((entry, i) => rows.push([i + 1, entry.name, entry.student_id || '']));
  }
  await fs.writeFile(filepath, '\uFEFF' + rows.map(row => row.map(csvCell).join(',')).join('\r\n') + '\r\n', 'utf8');
}

const escape = s => String(s).replace(/[&<>"']/g, c => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'}[c]));
async function savePdf(filepath, report) {
  const section = (title, entries) => {
    const rows = entries.map((entry, i) => `<tr><td>${i + 1}</td><td>${escape(entry.name)}</td><td>${escape(entry.student_id || '')}</td></tr>`).join('') ||
      '<tr><td colspan="3" class="empty">No participants recorded.</td></tr>';
    return `<section><h2>${title} <span>${entries.length}</span></h2><table><thead><tr><th>No</th><th>Name</th><th>Student ID</th></tr></thead><tbody>${rows}</tbody></table></section>`;
  };
  const html = `<!doctype html><html lang="en"><head><meta charset="utf-8"><style>
    *{box-sizing:border-box} body{font-family:Arial,sans-serif;color:#1c3045;font-size:10pt}
    h1{font-size:25pt;margin:0 0 5pt;color:#17365d} .date{color:#526579;margin:0 0 22pt}
    h2{font-size:13pt;margin:18pt 0 8pt;color:#17365d;break-after:avoid}
    h2 span{font-size:9pt;color:#60758a;font-weight:normal;margin-left:5pt}
    table{width:100%;border-collapse:collapse;table-layout:fixed} thead{display:table-header-group} tr{break-inside:avoid}
    th{background:#254c73;color:white;text-align:left;font-size:9pt}
    th,td{padding:8pt;border-bottom:1px solid #dfe5eb;overflow-wrap:anywhere}
    th:first-child{width:10%} th:last-child{width:27%} tbody tr:nth-child(even){background:#f3f6f9} .empty{color:#60758a}
    </style></head><body><h1>Attendance</h1><p class="date">Date: ${escape(report.date)}</p>
    ${section('Present', report.present)}${report.absent.length ? section('Absent', report.absent) : ''}</body></html>`;
  const browser = await chromium.launch({headless: true, args: ['--no-sandbox', '--disable-dev-shm-usage']});
  try {
    const page = await browser.newPage();
    await page.setContent(html, {waitUntil: 'load'});
    await page.pdf({path: filepath, format: 'A4', printBackground: true,
      margin: {top: '20mm', right: '18mm', bottom: '20mm', left: '18mm'},
      displayHeaderFooter: true, headerTemplate: '<span></span>',
      footerTemplate: '<div style="font-size:8px;color:#60758a;width:100%;text-align:center">Page <span class="pageNumber"></span> of <span class="totalPages"></span></div>'});
  } finally { await browser.close(); }
}

module.exports = {desktopPath, attendanceReport, saveExcel, saveCsv, savePdf};
