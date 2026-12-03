/**
 * EduPulse → Google Sheets: приёмник событий воронки и анкет пилота + общая статистика.
 *
 * Установка (5 минут):
 *  1. Создайте пустую Google Таблицу → Расширения → Apps Script.
 *  2. Вставьте этот код вместо содержимого Code.gs и сохраните.
 *  3. Развернуть → Новое развертывание → Тип: «Веб-приложение».
 *     Выполнять от имени: «Меня». Доступ: «Все» (Anyone).
 *  4. Скопируйте URL вида https://script.google.com/macros/s/…/exec
 *     и вставьте его в assets/js/config.js в WEBHOOK_URL и STATS_URL.
 *
 * Листы создаются автоматически:
 *  - events   — каждое событие воронки (вход, таблица, анализ, промо, отзыв…)
 *  - pilot    — анкеты пилота (роль, школа, польза, готовность, контакт)
 *  - payments — заявки об оплате промо 300 ₸. Колонку «confirmed» заполняет ОРГАНИЗАТОР
 *               («да»/TRUE) только после проверки поступления денег в выписке.
 *
 * Статистика (GET …/exec?action=stats) отдаёт только агрегаты, без контактов.
 */

const EVENT_COLS = ['received_at', 'ts', 'sid', 'event', 'sec_from_entry', 'sec_from_table', 'mode', 'rows',
  'utm_source', 'utm_medium', 'utm_campaign', 'utm_content', 'utm_term', 'referrer', 'page', 'role', 'usefulness', 'readiness', 'plan',
  'device', 'visit'];
const TZ = 'Asia/Almaty';
const PILOT_COLS = ['received_at', 'ts', 'sid', 'role', 'school', 'usefulness', 'readiness', 'contact', 'comment',
  'promo_clicked', 'payment_reported', 'sec_entry_to_analysis', 'sec_table_to_analysis', 'utm_source', 'utm_medium', 'utm_campaign'];
const PAY_COLS = ['received_at', 'sid', 'amount', 'confirmed', 'note'];
const STEPS = ['site_enter', 'table_ready', 'analysis_view', 'promo_click', 'pilot_submit'];

function sheet_(name, cols) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(cols);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, cols.length).setFontWeight('bold');
  } else if (sh.getLastColumn() < cols.length) {
    // лист создан старой версией скрипта — дописываем новые заголовки (device, visit)
    const have = sh.getLastColumn();
    sh.getRange(1, have + 1, 1, cols.length - have).setValues([cols.slice(have)]).setFontWeight('bold');
  }
  return sh;
}
const clip_ = v => (v === undefined || v === null) ? '' : String(v).slice(0, 2000);

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents || '{}');
    const now = new Date();
    if (d.type === 'pilot') {
      sheet_('pilot', PILOT_COLS).appendRow(PILOT_COLS.map(c => c === 'received_at' ? now : clip_(d[c])));
    } else if (d.type === 'event' && d.event) {
      sheet_('events', EVENT_COLS).appendRow(EVENT_COLS.map(c => c === 'received_at' ? now : clip_(d[c])));
      if (d.event === 'payment_reported') {
        sheet_('payments', PAY_COLS).appendRow([now, clip_(d.sid), 300, '', 'пользователь сообщил об оплате — проверьте выписку']);
      }
    }
    return ContentService.createTextOutput('ok');
  } catch (err) {
    return ContentService.createTextOutput('error: ' + err);
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || '';
  const out = action === 'stats' ? stats_() : { ok: true, hint: 'use ?action=stats' };
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function rows_(name, cols) {
  const sh = sheet_(name, cols);
  const v = sh.getDataRange().getValues();
  const head = v.shift() || [];
  return v.map(r => Object.fromEntries(head.map((h, i) => [h, r[i]])));
}
function day_(v) {
  const d = v instanceof Date ? v : new Date(v);
  if (isNaN(d)) return 'unknown';
  return (typeof Utilities !== 'undefined') ? Utilities.formatDate(d, TZ, 'yyyy-MM-dd') : d.toISOString().slice(0, 10);
}
function median_(a) {
  a = a.filter(x => x !== '' && x !== null && !isNaN(x)).map(Number).sort((x, y) => x - y);
  if (!a.length) return null;
  const m = a.length >> 1;
  return a.length % 2 ? a[m] : (a[m - 1] + a[m]) / 2;
}

function stats_() {
  const ev = rows_('events', EVENT_COLS);
  const sess = {}, days = {};
  let visits = 0;
  ev.forEach(r => {
    const s = sess[r.sid] = sess[r.sid] || { src: '', steps: {}, toA: null, tabA: null, reported: false, device: '', visits: 0 };
    if (r.utm_source && !s.src) s.src = String(r.utm_source);
    if (r.device && !s.device) s.device = String(r.device);
    if (r.event === 'visit' || r.event === 'site_enter') {
      const d = day_(r.received_at);
      const D = days[d] = days[d] || { visitors: {}, visits: 0 };
      D.visitors[r.sid] = true;
      if (r.event === 'visit') { D.visits++; visits++; s.visits++; }
    }
    if (STEPS.indexOf(r.event) >= 0) s.steps[r.event] = true;
    if (r.event === 'analysis_view' && s.toA === null) { s.toA = r.sec_from_entry; s.tabA = r.sec_from_table; }
    if (r.event === 'payment_reported') s.reported = true;
  });
  const steps = {}, bySrc = {}, toA = [], tabA = [], byDevice = {};
  let reported = 0;
  Object.keys(sess).forEach(id => {
    const s = sess[id];
    if (!s.visits) visits++; // сессии со старой версии сайта: без событий visit — считаем как один заход
    const dev = s.device || 'unknown';
    byDevice[dev] = (byDevice[dev] || 0) + 1;
    s.steps.site_enter = true; // любая сессия с событиями = вход
    const src = s.src || '(прямой)';
    bySrc[src] = bySrc[src] || {};
    STEPS.forEach(k => { if (s.steps[k]) { steps[k] = (steps[k] || 0) + 1; bySrc[src][k] = (bySrc[src][k] || 0) + 1; } });
    if (s.toA !== null) { toA.push(s.toA); tabA.push(s.tabA); }
    if (s.reported) reported++;
  });
  const pay = rows_('payments', PAY_COLS);
  const confirmed = {};
  pay.forEach(r => { if (/^(да|yes|true|1|✓)$/i.test(String(r.confirmed).trim())) confirmed[r.sid] = true; });
  const pilot = rows_('pilot', PILOT_COLS);
  const use = pilot.map(r => Number(r.usefulness)).filter(x => x > 0);
  const byDay = Object.keys(days).sort().slice(-14).map(d => ({
    day: d, visitors: Object.keys(days[d].visitors).length, visits: Math.max(days[d].visits, Object.keys(days[d].visitors).length)
  }));
  return {
    sessions: Object.keys(sess).length,
    unique_visitors: Object.keys(sess).length,
    total_visits: visits,
    by_day: byDay,
    by_device: byDevice,
    steps,
    by_source: bySrc,
    median_sec_to_analysis: median_(toA),
    median_sec_table_to_analysis: median_(tabA),
    payment_reported: reported,
    payment_confirmed: Object.keys(confirmed).length,
    pilot_forms: pilot.length,
    avg_usefulness: use.length ? use.reduce((a, b) => a + b, 0) / use.length : null,
    updated: new Date().toISOString()
  };
}
