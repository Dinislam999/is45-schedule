import ExcelJS from 'exceljs';
import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { CONFIG } from './config.mjs';

// ─────────────────────────── общие утилиты ───────────────────────────

function norm(s) {
  return String(s ?? '')
    .replace(/\u00a0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function cleanSpaces(s) {
  return String(s ?? '').replace(/\u00a0/g, ' ').replace(/[ \t]+/g, ' ').replace(/\s*\n\s*/g, '\n').trim();
}

export function cleanHtml(s) {
  return norm(
    String(s ?? '')
      .replace(/<br\s*\/?>/gi, ' ')
      .replace(/<[^>]*>/g, ' ')
      .replace(/&nbsp;/gi, ' ')
      .replace(/&quot;/gi, '"')
      .replace(/&laquo;/gi, '«')
      .replace(/&raquo;/gi, '»')
      .replace(/&ndash;/gi, '–')
      .replace(/&mdash;/gi, '—')
      .replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n)))
      .replace(/&#x([0-9a-f]+);/gi, (_, n) => String.fromCodePoint(parseInt(n, 16)))
      .replace(/&amp;/gi, '&')
      .replace(/&lt;/gi, '<')
      .replace(/&gt;/gi, '>')
  );
}

function cellText(cell) {
  const v = cell?.value;
  if (v == null) return '';
  if (typeof v === 'string') return v;
  if (typeof v === 'number') return String(v);
  if (typeof v === 'object') {
    if (Array.isArray(v.richText)) return v.richText.map((t) => t.text ?? '').join('');
    if (v.text != null) return String(v.text);
    if (v.result != null) return String(v.result);
  }
  return String(v);
}

// В ExcelJS объединённые ячейки отдают значение мастера во всех своих частях
// (в т.ч. в строках ниже). Для продолжений объединения возвращаем пустую строку,
// иначе одна и та же пара задвоится.
function ownCellText(cell) {
  if (!cell) return '';
  if (
    cell.isMerged &&
    cell.master &&
    cell.master.address &&
    cell.master.address !== cell.address
  ) {
    return '';
  }
  return cellText(cell);
}

function isPinkCell(cell) {
  const f = cell?.fill;
  if (!f || f.type !== 'pattern' || f.pattern !== 'solid') return false;
  const fg = f.fgColor || {};
  if (typeof fg.argb === 'string' && /D9A3A3$/i.test(fg.argb)) return true;
  if (fg.theme === 5 && typeof fg.tint === 'number' && fg.tint > 0.2) return true;
  return false;
}

// ─────────────────────────── основное расписание (xlsx) ───────────────────────────

const DAY_NAMES = ['понедельник', 'вторник', 'среда', 'четверг', 'пятница', 'суббота', 'воскресенье'];

function splitList(raw) {
  return Array.from(
    new Set(
      String(raw ?? '')
        .split(/\r?\n/)
        .flatMap((line) => line.split('/'))
        .map((s) => norm(s))
        .filter(Boolean)
    )
  );
}

function extractSubgroup(subject) {
  const s = norm(subject);
  const m = s.match(/п\s*\/\s*[гп]р?\s*\.?\s*(\d)/i);
  if (!m) return { subject: s, subgroup: null };
  const cleaned = norm(s.replace(/\s*п\s*\/\s*[гп]р?\s*\.?\s*\d\s*/gi, ' '));
  return { subject: cleaned || s, subgroup: `п/гр${m[1]}` };
}

function buildEntries(subjectRaw, teacherRaw, roomRaw) {
  const { subject, subgroup } = extractSubgroup(subjectRaw);
  if (!subject) return [];
  const teachers = splitList(teacherRaw);
  const rooms = splitList(roomRaw);

  if (teachers.length === 0) {
    return [{ subject, teacher: '', room: rooms.join(' / '), subgroup }];
  }
  if (teachers.length === 1) {
    return [{ subject, teacher: teachers[0], room: rooms.join(' / '), subgroup }];
  }
  if (rooms.length === teachers.length) {
    return teachers.map((t, i) => ({ subject, teacher: t, room: rooms[i] || '', subgroup }));
  }
  if (rooms.length === 1) {
    return teachers.map((t) => ({ subject, teacher: t, room: rooms[0], subgroup }));
  }
  return [{ subject, teacher: teachers.join(' / '), room: rooms.join(' / '), subgroup }];
}

/**
 * Разбирает xlsx основного расписания и возвращает данные блока нужной группы.
 * Для каждой пары хранит:
 *   white — строки без заливки (действуют в числитель и, если розовых строк нет,
 *           в знаменатель тоже — общие пары);
 *   pink  — бледно-розовые строки (вариант для знаменателя, заменяют white);
 *   hasPink — была ли у пары розовая строка (даже пустая = «в знаменатель пары нет»).
 */
export async function parseMainXlsx(buffer, group) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buffer);
  const gUpper = group.toUpperCase();
  const tokensOf = (s) => norm(s).split('/').map((t) => t.trim().toUpperCase()).filter(Boolean);

  for (const ws of wb.worksheets) {
    let startRow = -1;
    let blockHeader = '';
    for (let r = 1; r <= ws.rowCount; r++) {
      const a = norm(ownCellText(ws.getRow(r).getCell(1)));
      if (!a) continue;
      if (tokensOf(a).includes(gUpper)) {
        startRow = r;
        blockHeader = a;
        break;
      }
    }
    if (startRow < 0) continue;

    const days = {};
    let currentDay = null;
    let currentPair = null;

    for (let r = startRow + 1; r <= ws.rowCount; r++) {
      const row = ws.getRow(r);
      const a = norm(ownCellText(row.getCell(1)));

      if (a) {
        if (/^\*/.test(a)) break; // сноска «* с ДОТ ...» — конец блока
        const low = a.toLowerCase();
        const dayIdx = DAY_NAMES.findIndex((d) => low.startsWith(d));
        if (dayIdx >= 0) {
          currentDay = dayIdx;
          currentPair = null;
          continue;
        }
        if (/^\d+$/.test(a)) {
          currentPair = parseInt(a, 10);
          // не continue: в этой же строке уже идёт содержимое пары
        } else if (tokensOf(a).includes(gUpper)) {
          // объединённая ячейка заголовка блока повторяется в следующих строках
          continue;
        } else if (/^[А-ЯЁA-Z]{2,4}\d?\s*[-\/]/.test(a)) {
          // новый блок групп или иной раздел
          break;
        }
      }

      if (currentDay == null || currentPair == null) continue;

      let pink = false;
      for (let c = 1; c <= 9; c++) {
        if (isPinkCell(row.getCell(c))) {
          pink = true;
          break;
        }
      }

      const subject = norm(ownCellText(row.getCell(2)));
      const teacherRaw = ownCellText(row.getCell(6));
      const roomRaw = ownCellText(row.getCell(9));

      const day = (days[currentDay] ??= { pairs: {} });
      const pd = (day.pairs[currentPair] ??= { white: [], pink: [], hasPink: false });
      if (pink) pd.hasPink = true;

      if (subject) {
        const entries = buildEntries(subject, teacherRaw, roomRaw);
        if (pink) pd.pink.push(...entries);
        else pd.white.push(...entries);
      }
    }

    return { sheetName: ws.name, blockHeader, days };
  }
  throw new Error(`Группа ${group} не найдена ни на одном листе xlsx`);
}

/**
 * Возвращает пары основного расписания на день с учётом числителя/знаменателя.
 * @param {object} mainData результат parseMainXlsx
 * @param {number} weekday JS getDay(): 0=Вс, 1=Пн … 6=Сб
 * @param {'numerator'|'denominator'} weekType
 * @param {object} bells расписание звонков на этот день (объект {n: [start, end]})
 */
export function basePairsForDay(mainData, weekday, weekType, bells) {
  if (weekday === 0) return [];
  const dayIdx = weekday - 1; // 0=Пн … 5=Сб
  const day = mainData.days[dayIdx];
  if (!day) return [];
  const pairs = [];
  for (const [nStr, pd] of Object.entries(day.pairs)) {
    const n = parseInt(nStr, 10);
    let entries;
    if (weekType === 'denominator' && pd.hasPink) entries = pd.pink;
    else entries = pd.white;
    if (!entries || entries.length === 0) continue;
    const times = bells[n] || ['', ''];
    pairs.push({
      n,
      start: times[0],
      end: times[1],
      cancelled: false,
      reason: null,
      entries: entries.map((e) => ({ ...e })),
    });
  }
  pairs.sort((x, y) => x.n - y.n);
  return pairs;
}

// ─────────────────────────── замены (HTML) ───────────────────────────

const MONTHS = {
  января: 1, февраля: 2, марта: 3, апреля: 4, мая: 5, июня: 6,
  июля: 7, августа: 8, сентября: 9, октября: 10, ноября: 11, декабря: 12,
};

function two(n) {
  return String(n).padStart(2, '0');
}

export function parseChangesHtml(html) {
  const src = String(html ?? '');

  let date = null;
  const dm = src.match(/в\s+расписании\s+на\s+(\d{1,2})\s+([А-Яа-яЁё]+)\s+(\d{4})/i);
  if (dm) {
    const month = MONTHS[dm[2].toLowerCase()];
    if (month) date = `${dm[3]}-${two(month)}-${two(Number(dm[1]))}`;
  }

  const wm = src.match(/\((Числитель|Знаменатель)\)/i);
  let weekType = null;
  if (wm) weekType = /знам/i.test(wm[1]) ? 'denominator' : 'numerator';

  const sm = src.match(/(Первая|Вторая)\s+смена/i);
  const shift = sm ? sm[1].toLowerCase() : null;

  // В таблице на сайте у шапки нет закрывающего </tr>, поэтому режем строки
  // по началу следующего <tr> / концу таблицы, а не по </tr>.
  const rows = [];
  const trRe = /<tr\b[^>]*>([\s\S]*?)(?=<tr\b|<\/table>|$)/gi;
  let m;
  while ((m = trRe.exec(src))) {
    const tds = [...m[1].matchAll(/<td\b[^>]*>([\s\S]*?)<\/td>/gi)].map((x) => cleanHtml(x[1]));
    if (tds.length !== 6) continue;
    const group = tds[1];
    if (!group || /^групп/i.test(group)) continue; // строка заголовка таблицы
    rows.push({
      no: tds[0],
      group,
      lessonsRaw: tds[2],
      base: tds[3],
      replacement: tds[4],
      room: tds[5],
    });
  }

  return { date, weekType, shift, rows };
}

export function parseLessonSpec(raw) {
  const s = String(raw ?? '')
    .replace(/\u00a0/g, ' ')
    .replace(/[–—−]/g, '-')
    .replace(/\s+/g, '')
    .trim();
  if (!s) return { numbers: [], time: null };
  const tm = s.match(/^(\d{1,2})[.:](\d{2})$/);
  if (tm) return { numbers: [], time: `${two(Number(tm[1]))}:${tm[2]}` };

  const numbers = [];
  for (const part of s.split(',')) {
    const rm = part.match(/^(\d+)-(\d+)$/);
    if (rm) {
      for (let i = Number(rm[1]); i <= Number(rm[2]); i++) numbers.push(i);
    } else if (/^\d+$/.test(part)) {
      numbers.push(Number(part));
    }
  }
  return { numbers: [...new Set(numbers)].sort((a, b) => a - b), time: null };
}

function parseRooms(raw) {
  const s = norm(raw);
  if (!s) return [];
  const found = s.match(/ДОТ|Сп\.?\s*зал|Акт\.?\s*зал|экскурсия|к\.?\s*биб\.?|к\.?\s*\d+|[А-ЯЁ]{1,3}\s*\d{2,4}(?:\/\d+)?/gi);
  if (!found) return [s];
  return found.map((x) => x.replace(/\s+/g, ''));
}

/**
 * Разбирает поле «Дисциплина по замене» и «Аудитория».
 * Возвращает { cancelled, reason, entries: [{subject, teacher, room, subgroup}] }.
 */
export function parseReplacement(textRaw, roomRaw) {
  const text = norm(textRaw);
  if (!text) return { cancelled: false, reason: null, entries: [] };
  if (/^\s*снято\s*$/i.test(text) || /(^|\s)снято(\s|[.,;]|$)/i.test(text)) {
    return { cancelled: true, reason: 'снято', entries: [] };
  }
  if (/самоподготовк/i.test(text)) {
    return { cancelled: true, reason: 'день самоподготовки', entries: [] };
  }

  const rooms = parseRooms(roomRaw);

  // Преподаватели: «Фамилия И.О.» (иногда склеены без пробела) + «Вакансия».
  const tokens = [];
  const re = /([А-ЯЁ][а-яё]+(?:-[А-ЯЁ][а-яё]+)?)\s+([А-ЯЁ])\.\s*(?:([А-ЯЁ])\.)?/g;
  let m;
  while ((m = re.exec(text))) {
    tokens.push({
      index: m.index,
      end: re.lastIndex,
      name: `${m[1]} ${m[2]}.${m[3] ? m[3] + '.' : ''}`,
    });
  }
  const vakRe = /Вакансия/gi;
  while ((m = vakRe.exec(text))) {
    tokens.push({ index: m.index, end: vakRe.lastIndex, name: 'Вакансия' });
  }
  tokens.sort((a, b) => a.index - b.index);

  // Убираем пересечения (на всякий случай)
  const cleanTokens = [];
  for (const t of tokens) {
    if (cleanTokens.length && t.index < cleanTokens[cleanTokens.length - 1].end) continue;
    cleanTokens.push(t);
  }

  if (cleanTokens.length === 0) {
    const { subject, subgroup } = extractSubgroup(text);
    return {
      cancelled: false,
      reason: null,
      entries: [{ subject, teacher: '', room: rooms.join(' / '), subgroup }],
    };
  }

  const entries = [];
  let prevSubject = '';
  for (let i = 0; i < cleanTokens.length; i++) {
    const t = cleanTokens[i];
    const segStart = i === 0 ? 0 : cleanTokens[i - 1].end;
    let seg = text.slice(segStart, t.index);
    seg = seg.replace(/^[\s,;\/]+|[\s,;\/]+$/g, '');
    let { subject, subgroup } = extractSubgroup(seg);
    if (!subject) subject = prevSubject;
    else prevSubject = subject;

    let room;
    if (rooms.length === cleanTokens.length) room = rooms[i] || '';
    else if (rooms.length === 1) room = rooms[0];
    else room = rooms[i] || rooms.join(' / ');

    entries.push({ subject, teacher: t.name, room, subgroup });
  }
  return { cancelled: false, reason: null, entries };
}

function addMinutes(hhmm, mins) {
  const [h, m] = hhmm.split(':').map(Number);
  const total = h * 60 + m + mins;
  return `${two(Math.floor(total / 60) % 24)}:${two(total % 60)}`;
}

function groupTokens(groupStr) {
  return norm(groupStr)
    .split('/')
    .map((t) => t.replace(/\s+/g, '').toUpperCase())
    .filter(Boolean);
}

export function rowsForGroup(rows, group) {
  const g = group.replace(/\s+/g, '').toUpperCase();
  return rows.filter((r) => groupTokens(r.group).includes(g));
}

/**
 * Применяет замены к парам дня. Возвращает новый массив пар.
 * @param {Array} basePairs пары основного расписания
 * @param {Array} changeRows строки замен (уже отфильтрованные по группе)
 * @param {object} bells расписание звонков на этот день
 */
export function applyChangesToDay(basePairs, changeRows, bells) {
  let pairs = basePairs.map((p) => ({ ...p, entries: p.entries.map((e) => ({ ...e })) }));

  for (const row of changeRows) {
    const spec = parseLessonSpec(row.lessonsRaw);
    const rep = parseReplacement(row.replacement, row.room);

    let numbers = spec.numbers;
    if (numbers.length === 0 && spec.time) {
      const found = Object.keys(bells).find((k) => bells[k][0] === spec.time);
      numbers = found !== undefined ? [parseInt(found, 10)] : [0];
    }

    for (const n of numbers) {
      const existing = pairs.find((p) => p.n === n);
      const times =
        bells[n] || (spec.time ? [spec.time, addMinutes(spec.time, 90)] : ['', '']);

      if (rep.cancelled) {
        const subj =
          (existing && existing.entries && existing.entries[0] && existing.entries[0].subject) ||
          norm(row.base) ||
          (rep.reason === 'день самоподготовки' ? 'день самоподготовки' : '');
        const eliminated = {
          n,
          start: existing?.start || times[0],
          end: existing?.end || times[1],
          cancelled: true,
          reason: rep.reason,
          entries: [{ subject: subj, teacher: '', room: '', subgroup: null }],
        };
        pairs = pairs.filter((p) => p.n !== n);
        pairs.push(eliminated);
        continue;
      }

      if (rep.entries.length === 0) continue;
      const fallbackSubj =
        (existing && existing.entries && existing.entries[0] && existing.entries[0].subject) ||
        norm(row.base) ||
        '';
      const entries = rep.entries.map((e) => ({
        ...e,
        subject: e.subject || fallbackSubj,
      }));
      const replaced = {
        n,
        start: times[0],
        end: times[1],
        cancelled: false,
        reason: null,
        entries,
      };
      pairs = pairs.filter((p) => p.n !== n);
      pairs.push(replaced);
    }
  }

  pairs.sort((a, b) => a.n - b.n);
  return pairs;
}

// ─────────────────────────── чётность недели (якорь) ───────────────────────────

export function dateToUtc(dateStr) {
  const [y, m, d] = dateStr.split('-').map(Number);
  return Date.UTC(y, m - 1, d);
}

function mondayOf(dateStr) {
  const t = dateToUtc(dateStr);
  const dow = new Date(t).getUTCDay(); // 0=Вс
  const diff = dow === 0 ? -6 : dow - 1;
  return t - diff * 86400000;
}

export function weekTypeForDate(dateStr, anchor) {
  const anchorDate = anchor?.date;
  const anchorType = anchor?.type === 'denominator' ? 'denominator' : 'numerator';
  if (!anchorDate) return anchorType;
  const weeks = Math.round((mondayOf(dateStr) - mondayOf(anchorDate)) / (7 * 86400000));
  const flip = ((weeks % 2) + 2) % 2;
  if (!flip) return anchorType;
  return anchorType === 'denominator' ? 'numerator' : 'denominator';
}

export function updateAnchor(anchor, observed) {
  if (!observed || !observed.date || !observed.type) return anchor;
  const type = observed.type === 'denominator' ? 'denominator' : 'numerator';
  if (!anchor || !anchor.date) return { date: observed.date, type };
  if (observed.date > anchor.date) return { date: observed.date, type };
  return anchor;
}

function weekdayNameRu(dow) {
  return ['Воскресенье', 'Понедельник', 'Вторник', 'Среда', 'Четверг', 'Пятница', 'Суббота'][dow];
}

function moscowToday(offsetHours) {
  const ms = Date.now() + offsetHours * 3600000;
  const d = new Date(ms);
  return `${d.getUTCFullYear()}-${two(d.getUTCMonth() + 1)}-${two(d.getUTCDate())}`;
}

function addDays(dateStr, days) {
  const d = new Date(dateToUtc(dateStr) + days * 86400000);
  return `${d.getUTCFullYear()}-${two(d.getUTCMonth() + 1)}-${two(d.getUTCDate())}`;
}

// ─────────────────────────── поиск ссылки на xlsx ───────────────────────────

export function findMainScheduleUrl(html, pageUrl) {
  const re = /<a\b[^>]*href=["']([^"']+)["'][^>]*>([\s\S]*?)<\/a>/gi;
  const items = [];
  let m;
  while ((m = re.exec(html))) {
    const href = m[1];
    const text = cleanHtml(m[2]);
    if (!/ОИТ/i.test(text)) continue;
    if (!/\.xlsx(\?|#|$)/i.test(href)) continue;
    const semText = text.match(/(\d)\s*сем/i);
    const semHref = href.match(/(\d)\s*сем/i);
    const sem = Math.max(Number(semText?.[1] || 0), Number(semHref?.[1] || 0));
    items.push({ href, text, sem });
  }
  if (items.length === 0) return null;
  items.sort((a, b) => b.sem - a.sem);
  const bestSem = items[0].sem;
  const best = items.filter((x) => x.sem === bestSem).pop();
  return new URL(best.href, pageUrl).toString();
}

// ─────────────────────────── сборка data.json ───────────────────────────

/**
 * Собирает итоговый объект data.json.
 * @param {object} p
 * @param {object} p.mainData результат parseMainXlsx
 * @param {Array<{date:string, weekType:string|null, rows:Array}>} p.changePages разобранные страницы замен
 * @param {{date:string,type:string}|null} p.anchor текущий якорь чётности недели
 * @param {string} [p.today] YYYY-MM-DD (для тестов); по умолчанию — сегодня по Москве
 */
export function buildData({ mainData, changePages, anchor, today }) {
  const cfg = CONFIG;
  const todayStr = today || moscowToday(cfg.timezoneOffsetHours);
  const todayAnchor = anchor && anchor.date ? anchor : { date: '2026-12-16', type: 'denominator' };

  // якорь обновляем по самым свежим заголовкам страниц замен
  let newAnchor = todayAnchor;
  for (const p of changePages) {
    if (p.date && p.weekType) newAnchor = updateAnchor(newAnchor, { date: p.date, type: p.weekType });
  }

  // замены по датам (только наша группа)
  const changesByDate = new Map();
  for (const p of changePages) {
    if (!p.date) continue;
    const rows = rowsForGroup(p.rows, cfg.group);
    const prev = changesByDate.get(p.date);
    if (prev) {
      prev.rows.push(...rows);
      if (p.weekType) prev.weekType = p.weekType;
    } else {
      changesByDate.set(p.date, { weekType: p.weekType || null, rows: [...rows] });
    }
  }

  const days = {};
  for (let off = -cfg.daysBack; off <= cfg.daysAhead; off++) {
    const date = addDays(todayStr, off);
    const dow = new Date(dateToUtc(date)).getUTCDay(); // 0=Вс
    const bells = dow === 6 ? cfg.bellsSaturday : cfg.bellsWeekday;

    const changeInfo = changesByDate.get(date);
    const weekType = changeInfo?.weekType || weekTypeForDate(date, newAnchor);

    let pairs = basePairsForDay(mainData, dow, weekType, bells);
    let hasChanges = false;
    if (changeInfo && changeInfo.rows.length > 0) {
      pairs = applyChangesToDay(pairs, changeInfo.rows, bells);
      hasChanges = true;
    }

    days[date] = {
      weekday: dow,
      name: weekdayNameRu(dow),
      week_type: weekType,
      has_changes: hasChanges,
      pairs,
    };
  }

  return {
    group: cfg.group,
    anchor: newAnchor,
    days,
  };
}

// ─────────────────────────── сеть и CLI ───────────────────────────

async function fetchWithTimeout(url, asBuffer = false) {
  const res = await fetch(url, {
    headers: { 'User-Agent': 'is45-schedule-parser/1.0' },
    signal: AbortSignal.timeout(30000),
  });
  if (!res.ok) throw new Error(`HTTP ${res.status} для ${url}`);
  return asBuffer ? Buffer.from(await res.arrayBuffer()) : await res.text();
}

async function readJsonIfExists(file) {
  try {
    const s = await fs.readFile(file, 'utf8');
    return JSON.parse(s);
  } catch {
    return null;
  }
}

function withoutGeneratedAt(obj) {
  if (!obj) return null;
  const { generated_at, ...rest } = obj;
  return JSON.stringify(rest);
}

async function main() {
  const args = process.argv.slice(2);
  const argVal = (name) => {
    const i = args.indexOf(name);
    return i >= 0 ? args[i + 1] : null;
  };
  const outFile = argVal('--output') || 'data.json';
  const stateFile = argVal('--state') || 'parser/state.json';

  console.error(`[parser] группа ${CONFIG.group}, ${new Date().toISOString()}`);

  // 1. Основное расписание
  const pageHtml = await fetchWithTimeout(CONFIG.mainPageUrl);
  const mainUrl = findMainScheduleUrl(pageHtml, CONFIG.mainPageUrl);
  if (!mainUrl) throw new Error('Не найдена ссылка на xlsx ОИТ на странице расписания');
  console.error(`[parser] основное расписание: ${mainUrl}`);
  const xlsxBuf = await fetchWithTimeout(mainUrl, true);
  const mainData = await parseMainXlsx(xlsxBuf, CONFIG.group);
  console.error(`[parser] лист «${mainData.sheetName}», блок «${mainData.blockHeader}»`);

  // 2. Замены
  const changePages = [];
  for (const url of CONFIG.changesUrls) {
    try {
      const html = await fetchWithTimeout(url);
      const parsed = parseChangesHtml(html);
      changePages.push({ url, ...parsed });
      console.error(
        `[parser] замены ${url}: дата=${parsed.date} неделя=${parsed.weekType} смена=${parsed.shift} строк=${parsed.rows.length}`
      );
    } catch (e) {
      console.error(`[parser] не удалось загрузить ${url}: ${e.message}`);
    }
  }

  // 3. Якорь чётности недели
  const state = (await readJsonIfExists(stateFile)) || {};
  const anchor = state.anchor || null;

  const data = buildData({ mainData, changePages, anchor });
  data.generated_at = new Date().toISOString();

  // 4. Запись (не шумим коммитами, если расписание не изменилось)
  const prev = await readJsonIfExists(outFile);
  const changed = withoutGeneratedAt(prev) !== withoutGeneratedAt(data);
  if (changed) {
    data.generated_at = new Date().toISOString();
    await fs.writeFile(outFile, JSON.stringify(data, null, 2) + '\n', 'utf8');
    console.error(`[parser] data.json обновлён${prev ? '' : ' (создан)'}`);
  } else {
    console.error('[parser] расписание не изменилось — data.json не трогаем');
  }

  const newState = { anchor: data.anchor };
  const stateChanged = JSON.stringify(state.anchor || null) !== JSON.stringify(newState.anchor);
  if (stateChanged) {
    await fs.mkdir(path.dirname(stateFile), { recursive: true });
    await fs.writeFile(stateFile, JSON.stringify(newState, null, 2) + '\n', 'utf8');
    console.error(`[parser] state.json обновлён: ${JSON.stringify(newState.anchor)}`);
  }
}

const isMain = process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url);
if (isMain) {
  main().catch((e) => {
    console.error('[parser] ОШИБКА:', e);
    process.exit(1);
  });
}
