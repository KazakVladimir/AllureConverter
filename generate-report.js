#!/usr/bin/env node
/**
 * Генератор кастомного отчёта из необработанных файлов allure-results.
 * Аналог Python-версии на Node.js.
 *
 * Использование:
 *   1) Указать пути в константах RESULTS_DIR и OUT_DIR внизу файла.
 *   2) node generate-report.js
 *
 * Результат:
 *   - report.html  — интерактивный HTML-отчёт
 *   - report.xlsx  — Excel с листами: Сводка, Все тесты, Проблемные,
 *                    По фичам, Топ-20 медленных
 */

const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');

// ---------- Утилиты ----------

function msToDate(ms) {
    if (!ms) return null;
    return new Date(ms);
}

function fmtDuration(ms) {
    if (ms === null || ms === undefined) return '—';
    const sec = ms / 1000;
    if (sec < 60) return `${sec.toFixed(2)} c`;
    let m = Math.floor(sec / 60);
    const s = Math.round(sec % 60);
    if (m < 60) return `${m} мин ${s} с`;
    const h = Math.floor(m / 60);
    m = m % 60;
    return `${h} ч ${m} мин`;
}

function extractLabels(labels, name) {
    return (labels || [])
      .filter(l => l.name === name)
      .map(l => l.value || '');
}

function countSteps(steps) {
    if (!steps) return 0;
    let total = 0;
    for (const st of steps) {
        total += 1;
        total += countSteps(st.steps);
    }
    return total;
}

// ---------- Чтение данных ----------

function loadResults(resultsDir) {
    const dir = path.resolve(resultsDir);
    if (!fs.existsSync(dir)) {
        console.error(`[!] Каталог не существует: ${dir}`);
        return [];
    }

    let files;
    try {
        files = fs.readdirSync(dir)
          .filter(f => f.endsWith('-result.json'))
          .sort()
          .map(f => path.join(dir, f));
    } catch (e) {
        console.error(`[!] Ошибка чтения каталога: ${e.message}`);
        return [];
    }

    if (files.length === 0) {
        console.error(`[!] В каталоге ${dir} не найдено *-result.json`);
        try {
            const sample = fs.readdirSync(dir).slice(0, 10);
            if (sample.length) {
                console.error(`    Первые файлы в каталоге: ${JSON.stringify(sample)}`);
            }
        } catch (_) { /* ignore */ }
        return [];
    }

    const results = [];
    for (const file of files) {
        try {
            const raw = fs.readFileSync(file, 'utf8');
            results.push(JSON.parse(raw));
        } catch (e) {
            console.error(`[!] Пропуск ${path.basename(file)}: ${e.message}`);
        }
    }
    return results;
}

function flatten(results) {
    return results.map(r => {
        const labels = r.labels || [];
        const statusDetails = r.statusDetails || {};
        const startMs = r.start;
        const stopMs = r.stop;
        const duration = (startMs && stopMs) ? (stopMs - startMs) : null;

        return {
            name: r.name || '',
            fullName: r.fullName || '',
            status: r.status || 'unknown',
            status_message: statusDetails.message || '',
            status_trace: statusDetails.trace || '',
            start: msToDate(startMs),
            stop: msToDate(stopMs),
            duration_ms: duration,
            duration_human: fmtDuration(duration),
            feature: extractLabels(labels, 'feature').join(', '),
            story: extractLabels(labels, 'story').join(', '),
            epic: extractLabels(labels, 'epic').join(', '),
            severity: extractLabels(labels, 'severity').join(', '),
            owner: extractLabels(labels, 'owner').join(', '),
            tags: extractLabels(labels, 'tag').join(', '),
            suite: extractLabels(labels, 'suite').join(', '),
            host: extractLabels(labels, 'host').join(', '),
            thread: extractLabels(labels, 'thread').join(', '),
            historyId: r.historyId || '',
            attachments_count: (r.attachments || []).length,
            steps_count: countSteps(r.steps || []),
        };
    });
}

// ---------- Excel ----------

async function buildExcel(rows, outPath) {
    const dir = path.dirname(path.resolve(outPath));
    fs.mkdirSync(dir, { recursive: true });

    const workbook = new ExcelJS.Workbook();

    const total = rows.length;
    const byStatus = {};
    rows.forEach(r => { byStatus[r.status] = (byStatus[r.status] || 0) + 1; });

    // Лист 1: Сводка
    const summarySheet = workbook.addWorksheet('Сводка');
    summarySheet.columns = [
      { header: 'Метрика', key: 'metric', width: 30 },
      { header: 'Значение', key: 'value', width: 20 },
    ];
    const totalDuration = rows.reduce((s, r) => s + (r.duration_ms || 0), 0);
    const durations = rows.map(r => r.duration_ms).filter(d => d !== null && d !== undefined);
    const medianDuration = durations.length
      ? durations.sort((a, b) => a - b)[Math.floor(durations.length / 2)]
      : null;

    summarySheet.addRows([
      { metric: 'Всего тестов', value: total },
      { metric: 'Passed', value: byStatus['passed'] || 0 },
      { metric: 'Failed', value: byStatus['failed'] || 0 },
      { metric: 'Broken', value: byStatus['broken'] || 0 },
      { metric: 'Skipped', value: byStatus['skipped'] || 0 },
      { metric: 'Unknown', value: byStatus['unknown'] || 0 },
      { metric: 'Успешность, %', value: total ? ((byStatus['passed'] || 0) / total * 100).toFixed(2) : 0 },
      { metric: 'Суммарная длительность', value: fmtDuration(totalDuration) },
      { metric: 'Медианная длительность', value: medianDuration !== null ? fmtDuration(medianDuration) : '—' },
      { metric: 'Сформировано', value: new Date().toISOString().slice(0, 19).replace('T', ' ') },
    ]);

    // Лист 2: Все тесты
    const allSheet = workbook.addWorksheet('Все тесты');
    allSheet.columns = [
      { header: 'name', key: 'name', width: 40 },
      { header: 'status', key: 'status', width: 10 },
      { header: 'duration_human', key: 'duration_human', width: 15 },
      { header: 'feature', key: 'feature', width: 20 },
      { header: 'story', key: 'story', width: 20 },
      { header: 'epic', key: 'epic', width: 20 },
      { header: 'severity', key: 'severity', width: 12 },
      { header: 'owner', key: 'owner', width: 15 },
      { header: 'start', key: 'start', width: 20 },
      { header: 'tags', key: 'tags', width: 15 },
      { header: 'suite', key: 'suite', width: 15 },
      { header: 'host', key: 'host', width: 12 },
      { header: 'steps_count', key: 'steps_count', width: 10 },
      { header: 'attachments_count', key: 'attachments_count', width: 12 },
      { header: 'status_message', key: 'status_message', width: 40 },
      { header: 'fullName', key: 'fullName', width: 50 },
    ];
    allSheet.addRows(rows.map(r => ({
      ...r,
            start: r.start ? r.start.toISOString().slice(0, 19).replace('T', ' ') : '',
            })));

// Лист 3: Проблемные
const failedRows = rows.filter(r => r.status === 'failed' || r.status === 'broken');
if (failedRows.length) {
    const failedSheet = workbook.addWorksheet('Проблемные');
    failedSheet.columns = [
      { header: 'name', key: 'name', width: 40 },
      { header: 'status', key: 'status', width: 10 },
      { header: 'status_message', key: 'status_message', width: 50 },
      { header: 'status_trace', key: 'status_trace', width: 50 },
      { header: 'feature', key: 'feature', width: 20 },
      { header: 'owner', key: 'owner', width: 15 },
      { header: 'duration_human', key: 'duration_human', width: 15 },
      { header: 'fullName', key: 'fullName', width: 50 },
    ];
    failedSheet.addRows(failedRows);
}

// Лист 4: По фичам
const featureMap = {};
rows.forEach(r => {
    const f = r.feature || '(без фичи)';
    if (!featureMap[f]) featureMap[f] = {};
    featureMap[f][r.status] = (featureMap[f][r.status] || 0) + 1;
});
if (Object.keys(featureMap).length) {
    const featSheet = workbook.addWorksheet('По фичам');
    const statuses = [...new Set(rows.map(r => r.status))];
    featSheet.columns = [
      { header: 'feature', key: 'feature', width: 30 },
      ...statuses.map(s => ({ header: s, key: s, width: 10 })),
    ];
    for (const [feat, counts] of Object.entries(featureMap)) {
      const row = { feature: feat };
statuses.forEach(s => { row[s] = counts[s] || 0; });
featSheet.addRow(row);
}
}

// Лист 5: Топ-20 медленных
  const slow = [...rows]
    .filter(r => r.duration_ms !== null && r.duration_ms !== undefined)
    .sort((a, b) => b.duration_ms - a.duration_ms)
    .slice(0, 20);
if (slow.length) {
    const slowSheet = workbook.addWorksheet('Топ-20 медленных');
    slowSheet.columns = [
      { header: 'name', key: 'name', width: 40 },
      { header: 'duration_human', key: 'duration_human', width: 15 },
      { header: 'status', key: 'status', width: 10 },
      { header: 'feature', key: 'feature', width: 20 },
      { header: 'fullName', key: 'fullName', width: 50 },
    ];
    slowSheet.addRows(slow);
}

await workbook.xlsx.writeFile(outPath);
}

// ---------- HTML ----------

function esc(s) {
    if (s === null || s === undefined) return '';
    return String(s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
}

function buildHtml(rows, outPath) {
    const dir = path.dirname(path.resolve(outPath));
    fs.mkdirSync(dir, { recursive: true });

    const total = rows.length;
    const byStatus = {};
    rows.forEach(r => { byStatus[r.status] = (byStatus[r.status] || 0) + 1; });

    const passed = byStatus['passed'] || 0;
    const failed = byStatus['failed'] || 0;
    const broken = byStatus['broken'] || 0;
    const skipped = byStatus['skipped'] || 0;
    const rate = total ? (passed / total * 100).toFixed(1) : 0;
    const totalTime = fmtDuration(rows.reduce((s, r) => s + (r.duration_ms || 0), 0));

    const statuses = [...new Set(rows.map(r => r.status))].sort();
    const statusOptions = statuses.map(s =>
        `<option value="${esc(s)}">${esc(s)}</option>`
    ).join('');

    const featureSet = new Set();
    rows.forEach(r => {
        String(r.feature || '').split(',').forEach(p => {
            const t = p.trim();
            if (t) featureSet.add(t);
        });
    });
    const featureOptions = [...featureSet].sort().map(f =>
        `<option value="${esc(f)}">${esc(f)}</option>`
    ).join('');

    const rowsHtml = rows.map(r => {
        const st = r.status;
        const err = r.status_message || r.status_trace || '';
        const featList = String(r.feature || '').split(',').map(s => s.trim()).filter(Boolean);
        const searchHay = [
          r.name, r.feature, r.owner, r.epic, r.story, r.fullName
        ].join(' ').toLowerCase();

        return `<tr data-status="${esc(st)}" data-feature="${esc(featList.join('|||'))}" `
          + `data-name="${esc(r.name)}" data-duration_human="${esc(r.duration_human)}" `
          + `data-search="${esc(searchHay)}">`
          + `<td title="${esc(r.fullName)}">${esc(r.name)}</td>`
          + `<td><span class="badge b-${esc(st)}">${esc(st)}</span></td>`
          + `<td>${esc(r.duration_human)}</td>`
          + `<td>${esc(r.feature)}</td>`
          + `<td>${esc(r.owner)}</td>`
          + `<td class="err">${esc(err.slice(0, 400))}</td>`
          + `</tr>`;
    }).join('\n');

    const html = `<!DOCTYPE html>
<html lang="ru">
<head>
<meta charset="utf-8">
<title>Отчёт по тестам (allure-results)</title>
<style>
  body { font-family: -apple-system, Segoe UI, Roboto, Arial, sans-serif;
         margin: 0; padding: 24px; background:#f5f6f8; color:#222; }
  h1 { font-size:22px; margin-top:0; }
  .summary { display:flex; gap:16px; flex-wrap:wrap; margin-bottom:20px; }
  .card { background:#fff; border-radius:8px; padding:14px 20px; min-width:140px;
           box-shadow:0 1px 3px rgba(0,0,0,.08); }
  .card .label { font-size:12px; color:#666; text-transform:uppercase; }
  .card .value { font-size:24px; font-weight:600; margin-top:4px; }
  .passed { color:#2e7d32; } .failed { color:#c62828; }
  .broken { color:#ef6c00; } .skipped { color:#6d4c41; }
  .controls { display:flex; gap:10px; flex-wrap:wrap; margin-bottom:12px; }
  input, select { padding:8px 10px; border:1px solid #ccd; border-radius:6px;
                  font-size:14px; background:#fff; }
  table { border-collapse:collapse; width:100%; background:#fff;
          box-shadow:0 1px 3px rgba(0,0,0,.08); border-radius:8px; overflow:hidden; }
  th, td { padding:8px 10px; border-bottom:1px solid #eef; text-align:left;
           font-size:13px; vertical-align:top; }
  th { background:#eef1f6; position:sticky; top:0; cursor:pointer; user-select:none; }
  tr:hover td { background:#fafbff; }
  .badge { display:inline-block; padding:2px 8px; border-radius:10px;
           font-size:11px; font-weight:600; color:#fff; text-transform:uppercase; }
  .b-passed { background:#2e7d32; } .b-failed { background:#c62828; }
  .b-broken { background:#ef6c00; } .b-skipped { background:#6d4c41; }
  .b-unknown { background:#555; }
  .err { color:#b71c1c; font-family:ui-monospace, monospace; font-size:12px;
         white-space:pre-wrap; max-width:420px; }
  .muted { color:#888; }
</style>
</head>
<body>
<h1>Отчёт по тестам</h1>
<div class="muted">Сформировано: ${new Date().toISOString().slice(0, 19).replace('T', ' ')}</div>

<div class="summary">
  <div class="card"><div class="label">Всего</div><div class="value">${total}</div></div>
  <div class="card"><div class="label">Passed</div><div class="value passed">${passed}</div></div>
  <div class="card"><div class="label">Failed</div><div class="value failed">${failed}</div></div>
  <div class="card"><div class="label">Broken</div><div class="value broken">${broken}</div></div>
  <div class="card"><div class="label">Skipped</div><div class="value skipped">${skipped}</div></div>
  <div class="card"><div class="label">Успешность</div><div class="value">${rate}%</div></div>
  <div class="card"><div class="label">Суммарно</div><div class="value" style="font-size:18px">${totalTime}</div></div>
</div>

<div class="controls">
  <input id="q" type="search" placeholder="Поиск по названию/фиче/владельцу..." style="min-width:320px">
  <select id="fStatus"><option value="">Все статусы</option>${statusOptions}</select>
  <select id="fFeature"><option value="">Все фичи</option>${featureOptions}</select>
</div>

<table id="tbl">
<thead>
  <tr>
    <th data-k="name">Название</th>
    <th data-k="status">Статус</th>
    <th data-k="duration_human">Длительность</th>
    <th data-k="feature">Фича</th>
    <th data-k="owner">Владелец</th>
    <th>Ошибка</th>
  </tr>
</thead>
<tbody>
${rowsHtml}
</tbody>
</table>

<script>
const rows = Array.from(document.querySelectorAll('#tbl tbody tr'));
const q = document.getElementById('q');
const fStatus = document.getElementById('fStatus');
const fFeature = document.getElementById('fFeature');

function apply() {
  const text = q.value.toLowerCase();
  const st = fStatus.value;
  const ft = fFeature.value;
  for (const tr of rows) {
    const hay = tr.dataset.search || '';
    const ok = (!text || hay.includes(text))
            && (!st || tr.dataset.status === st)
            && (!ft || (tr.dataset.feature || '').split('|||').includes(ft));
    tr.style.display = ok ? '' : 'none';
  }
}
q.addEventListener('input', apply);
fStatus.addEventListener('change', apply);
fFeature.addEventListener('change', apply);

document.querySelectorAll('#tbl th[data-k]').forEach((th, idx) => {
  let asc = true;
  th.addEventListener('click', () => {
    const k = th.dataset.k;
    const tbody = document.querySelector('#tbl tbody');
    rows.sort((a, b) => {
      const av = a.dataset[k] || a.children[idx].innerText;
      const bv = b.dataset[k] || b.children[idx].innerText;
      return asc ? av.localeCompare(bv, 'ru', {numeric:true})
                 : bv.localeCompare(av, 'ru', {numeric:true});
    });
    asc = !asc;
    rows.forEach(r => tbody.appendChild(r));
  });
});
</script>
</body>
</html>`;

    fs.writeFileSync(outPath, html, 'utf8');
}

// ---------- Запуск ----------

async function generateReports(resultsDir, outDir) {
    const resDir = path.resolve(resultsDir);
    const out = path.resolve(outDir);
    fs.mkdirSync(out, { recursive: true });

    console.log(`[*] Чтение результатов из ${resDir}`);
    const results = loadResults(resDir);
    if (results.length === 0) {
        console.error('[!] Нет данных для отчёта — проверьте путь к allure-results');
        return null;
    }

    const rows = flatten(results);
    console.log(`[+] Загружено тестов: ${rows.length}`);

    const xlsxPath = path.join(out, 'report.xlsx');
    const htmlPath = path.join(out, 'report.html');

    await buildExcel(rows, xlsxPath);
    buildHtml(rows, htmlPath);

    console.log(`[+] Excel-отчёт: ${xlsxPath}`);
    console.log(`[+] HTML-отчёт:  ${htmlPath}`);

    const byStatus = {};
    rows.forEach(r => { byStatus[r.status] = (byStatus[r.status] || 0) + 1; });
    console.log('[+] Статусы:', byStatus);
    return rows;
}

// ======================================================================
// НАСТРОЙКИ ЗАПУСКА — правьте только этот блок
// ======================================================================
const RESULTS_DIR = './allure-results';
const OUT_DIR = './report_out';

if (require.main === module) {
    generateReports(RESULTS_DIR, OUT_DIR).catch(err => {
        console.error('[!] Ошибка:', err.message);
        process.exit(1);
    });
}

module.exports = { generateReports, loadResults, flatten };