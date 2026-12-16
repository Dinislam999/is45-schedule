// Расписание ИС1-45 (ЯГК) — виджет Scriptable (маленький, средний, большой)
// и полное расписание на неделю при запуске из приложения / по тапу на виджет.
//
// ВАЖНО: после создания репозитория на GitHub замените GITHUB_USERNAME
// на свой логин (например, "dinislam"), чтобы DATA_URL стал рабочим.

const GITHUB_USERNAME = "GITHUB_USERNAME";
const DATA_URL = `https://raw.githubusercontent.com/${GITHUB_USERNAME}/is45-schedule/main/data.json`;
const CACHE_FILE = "is45-schedule-cache.json";
const REFRESH_MINUTES = 15;

// ─────────────────────────── цвета и шрифты ───────────────────────────

const col = {
  bg: Color.dynamic(new Color("#F2F2F7"), new Color("#1C1C1E")),
  bgInner: Color.dynamic(new Color("#E5E5EA"), new Color("#2C2C2E")),
  text: Color.dynamic(new Color("#000000"), new Color("#FFFFFF")),
  secondary: Color.dynamic(new Color("#6C6C70"), new Color("#AEAEB2")),
  tertiary: Color.dynamic(new Color("#8E8E93"), new Color("#8E8E93")),
  cancelled: Color.dynamic(new Color("#B0B0B5"), new Color("#636366")),
  accent: Color.dynamic(new Color("#0A84FF"), new Color("#0A84FF")),
  divider: Color.dynamic(new Color("#D1D1D6"), new Color("#3A3A3C")),
  warn: Color.dynamic(new Color("#FF3B30"), new Color("#FF453A")),
};

const WEEKDAYS_SHORT = ["Вс", "Пн", "Вт", "Ср", "Чт", "Пт", "Сб"];
const WEEKDAYS_FULL = [
  "Воскресенье",
  "Понедельник",
  "Вторник",
  "Среда",
  "Четверг",
  "Пятница",
  "Суббота",
];
const MONTHS_GEN = [
  "января", "февраля", "марта", "апреля", "мая", "июня",
  "июля", "августа", "сентября", "октября", "ноября", "декабря",
];

// ─────────────────────────── даты и время ───────────────────────────

function pad2(n) {
  return String(n).padStart(2, "0");
}

function ymd(d) {
  return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
}

function addDays(d, days) {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate() + days, 12, 0, 0);
}

function shortDate(d) {
  return `${WEEKDAYS_SHORT[d.getDay()]}, ${d.getDate()} ${MONTHS_GEN[d.getMonth()]}`;
}

function longDate(d) {
  return `${WEEKDAYS_FULL[d.getDay()]}, ${d.getDate()} ${MONTHS_GEN[d.getMonth()]}`;
}

function minutesOf(hhmm) {
  if (!hhmm) return 0;
  const [h, m] = hhmm.split(":").map(Number);
  return h * 60 + m;
}

function fmtDelta(mins) {
  if (mins < 1) return "меньше минуты";
  if (mins < 60) return `${mins} мин`;
  const h = Math.floor(mins / 60);
  const r = mins % 60;
  return r ? `${h} ч ${r} мин` : `${h} ч`;
}

function pluralPairs(n) {
  if (n === 1) return "пара";
  if (n >= 2 && n <= 4) return "пары";
  return "пар";
}

// ─────────────────────────── сокращения ───────────────────────────

function shortSubject(entry) {
  let s = String(entry.subject || "").trim();
  let note = entry.subgroup || null;
  if (!note) {
    const m = s.match(/п\s*\/\s*[гп]р?\s*\.?\s*(\d)/i);
    if (m) note = `п/гр${m[1]}`;
  }
  s = s
    .replace(/\s*п\s*\/\s*[гп]р?\s*\.?\s*\d?\s*/gi, " ")
    .replace(/\s+/g, " ")
    .trim();

  const codes = [];
  // Без \b: в JS \b не считает кириллицу словесными символами.
  const codeRe = /(МДК|УП|ПМ|ПП|ОП|ПД)\s*\.?\s*(\d+(?:\.\d+)*)/gi;
  let m;
  while ((m = codeRe.exec(s))) {
    codes.push(`${m[1].toUpperCase()} ${m[2]}`);
  }

  let short;
  if (codes.length) {
    short = [...new Set(codes)].join(", ");
  } else {
    // В JS \w не включает кириллицу — используем явный класс [а-яё].
    const rules = [
      [/^Физическ[а-яё]*\s+культур/i, "Физкультура"],
      [/^(Иностранн[а-яё]*\s+язык|Ин\.\s*язык)/i, "Ин. язык"],
      [/^Эффективн[а-яё]*\s+поведени/i, "Эффективное поведение"],
      [/^Учебн[а-яё]*\s+практик/i, "Учебная практика"],
      [/^Управлени[а-яё]*\s+проект/i, "Управление проектами"],
      [/^Экономик[а-яё]*\s+отрасл/i, "Экономика отрасли"],
      [/^Истори[а-яё]*\s+Росси/i, "История России"],
      [/^(Основ[а-яё]*\s+философи|Осн\.\s*философи)/i, "Основы философии"],
      [/^Консультац/i, "Консультация"],
    ];
    for (const [rx, rep] of rules) {
      if (rx.test(s)) {
        short = rep;
        break;
      }
    }
    if (!short) {
      const words = s.split(/\s+/).filter(Boolean);
      short = words.slice(0, 3).join(" ");
      if (words.length > 3) short += "…";
    }
  }
  if (!short) short = "Пара";
  if (note) short += ` (${note})`;
  return short;
}

function pairLines(pair) {
  if (pair.cancelled) {
    const subj = shortSubject(pair.entries && pair.entries[0] ? pair.entries[0] : {});
    return [{ text: `${subj} — снята`, cancelled: true }];
  }
  return (pair.entries || []).map((e) => ({
    text: [shortSubject(e), e.teacher, e.room].filter(Boolean).join(" · "),
    cancelled: false,
  }));
}

function pairSummary(pair) {
  const entries = pair.entries || [];
  const uniq = (arr) => [...new Set(arr.filter(Boolean))];
  return {
    subject: uniq(entries.map((e) => shortSubject(e))).join(" / "),
    teachers: uniq(entries.map((e) => String(e.teacher || "").trim())).join(" / "),
    rooms: uniq(entries.map((e) => String(e.room || "").trim())).join(" / "),
  };
}

// ─────────────────────────── загрузка данных ───────────────────────────

function cachePath() {
  const fm = FileManager.local();
  return fm.joinPath(fm.documentsDirectory(), CACHE_FILE);
}

async function loadData(forceNetwork) {
  const fm = FileManager.local();
  const path = cachePath();
  let cached = null;
  try {
    if (fm.fileExists(path)) cached = JSON.parse(fm.readString(path));
  } catch (_) {}

  try {
    const req = new Request(`${DATA_URL}?t=${Date.now()}`);
    req.timeoutInterval = 20;
    req.headers = { "Cache-Control": "no-cache" };
    const data = await req.loadJSON();
    if (data && data.days) {
      try {
        fm.writeString(path, JSON.stringify(data));
      } catch (_) {}
      return { data, offline: false };
    }
  } catch (e) {
    if (!forceNetwork && cached && cached.days) return { data: cached, offline: true };
    if (forceNetwork && cached && cached.days) return { data: cached, offline: true };
    throw e;
  }
  if (cached && cached.days) return { data: cached, offline: true };
  throw new Error("Не удалось загрузить расписание");
}

function dayFor(data, dateObj) {
  const d = data.days[ymd(dateObj)];
  if (d) return d;
  return { pairs: [], name: WEEKDAYS_FULL[dateObj.getDay()], week_type: null, has_changes: false };
}

function activePairs(day) {
  return (day.pairs || []).filter((p) => !p.cancelled);
}

// ─────────────────────────── общие элементы ───────────────────────────

function addText(stack, str, opts) {
  const t = stack.addText(String(str));
  if (opts.font) t.font = opts.font;
  if (opts.color) t.textColor = opts.color;
  if (opts.lineLimit !== undefined) t.lineLimit = opts.lineLimit;
  if (opts.minScale !== undefined) t.minimumScaleFactor = opts.minScale;
  if (opts.align) t.textAlign = opts.align;
  if (opts.width !== undefined) t.size = new Size(opts.width, opts.height || 0);
  return t;
}

function setWidgetUrl(widget) {
  try {
    const name = Script.name() || "IS45";
    widget.url = `scriptable:///run?scriptName=${encodeURIComponent(name)}`;
  } catch (_) {}
}

function cancelledCount(day) {
  return (day.pairs || []).filter((p) => p.cancelled).length;
}

function tomorrowSummary(day) {
  const pairs = activePairs(day);
  if (!pairs.length) return "Завтра: пар нет";
  const start = pairs[0].start || "";
  const end = pairs[pairs.length - 1].end || "";
  const range = start && end ? ` · ${start}–${end}` : "";
  return `Завтра: ${pairs.length} ${pluralPairs(pairs.length)}${range}`;
}

// ─────────────────────────── средний виджет ───────────────────────────

function buildMedium(data, now) {
  const w = new ListWidget();
  w.backgroundColor = col.bg;
  w.setPadding(12, 14, 12, 14);

  const todayDate = now;
  const tomorrowDate = addDays(now, 1);
  const today = dayFor(data, todayDate);
  const tomorrow = dayFor(data, tomorrowDate);

  const root = w.addStack();
  root.layoutVertically();
  root.spacing = 2;

  const todayHasPairs = (today.pairs || []).length > 0;
  const tomorrowHasPairs = (tomorrow.pairs || []).length > 0;
  const showingTomorrow = !todayHasPairs && tomorrowHasPairs;

  if (!todayHasPairs && !tomorrowHasPairs) {
    addText(root, "Сегодня и завтра", { font: Font.semiboldSystemFont(13), color: col.text });
    addText(root, "Пар нет", { font: Font.systemFont(12), color: col.secondary });
    setWidgetUrl(w);
    w.refreshAfterDate = new Date(Date.now() + REFRESH_MINUTES * 60000);
    return w;
  }

  const listDay = showingTomorrow ? tomorrow : today;
  const listDate = showingTomorrow ? tomorrowDate : todayDate;
  const pairs = listDay.pairs || [];

  // Шапка
  const header = root.addStack();
  header.layoutHorizontally();
  header.centerAlignContent();
  const title = showingTomorrow
    ? `Завтра · ${shortDate(listDate)}`
    : `Сегодня · ${shortDate(listDate)}`;
  addText(header, title, { font: Font.semiboldSystemFont(12), color: col.text, lineLimit: 1 });
  header.addSpacer();
  const cc = cancelledCount(listDay);
  if (cc > 0) {
    addText(header, `снято: ${cc}`, { font: Font.systemFont(10), color: col.warn, lineLimit: 1 });
  }

  // Сколько строк занимает список
  const allLines = pairs.map(pairLines);
  const totalLines = allLines.reduce((s, l) => s + l.length, 0);
  const bottomSpace = showingTomorrow ? 0 : 16;
  const avail = 110 - bottomSpace; // высота под список в среднем виджете
  let fontSize = Math.floor((avail - pairs.length * 2) / Math.max(totalLines, 1) / 1.18);
  fontSize = Math.max(8, Math.min(11, fontSize));

  const list = root.addStack();
  list.layoutVertically();
  list.spacing = 2;

  for (let i = 0; i < pairs.length; i++) {
    const p = pairs[i];
    const lines = allLines[i];
    const row = list.addStack();
    row.layoutHorizontally();
    row.topAlignItems();
    row.spacing = 4;

    const left = row.addStack();
    left.layoutVertically();
    left.size = new Size(46, 0);
    addText(left, `${p.n} · ${p.start}`, {
      font: Font.mediumSystemFont(Math.max(8, fontSize - 1)),
      color: col.secondary,
      lineLimit: 1,
    });

    const right = row.addStack();
    right.layoutVertically();
    right.spacing = 0;
    for (const line of lines) {
      addText(right, line.text, {
        font: Font.systemFont(fontSize),
        color: line.cancelled ? col.cancelled : col.text,
        lineLimit: 1,
        minScale: 0.75,
      });
    }
  }

  if (!showingTomorrow) {
    root.addSpacer();
    addText(root, tomorrowSummary(tomorrow), {
      font: Font.mediumSystemFont(10),
      color: col.secondary,
      lineLimit: 1,
      minScale: 0.8,
    });
  }

  setWidgetUrl(w);
  w.refreshAfterDate = new Date(Date.now() + REFRESH_MINUTES * 60000);
  return w;
}

// ─────────────────────────── маленький виджет ───────────────────────────

function buildSmall(data, now) {
  const w = new ListWidget();
  w.backgroundColor = col.bg;
  w.setPadding(12, 14, 12, 14);

  const todayDate = now;
  const tomorrowDate = addDays(now, 1);
  const today = dayFor(data, todayDate);
  const tomorrow = dayFor(data, tomorrowDate);

  const root = w.addStack();
  root.layoutVertically();
  root.spacing = 2;

  const top = root.addStack();
  top.layoutHorizontally();
  top.centerAlignContent();
  addText(top, shortDate(now), { font: Font.systemFont(10), color: col.secondary, lineLimit: 1 });
  top.addSpacer();
  addText(top, data.group || "ИС1-45", { font: Font.mediumSystemFont(10), color: col.tertiary, lineLimit: 1 });

  const mins = now.getHours() * 60 + now.getMinutes();
  let active = null;
  let next = null;
  for (const p of activePairs(today)) {
    const s = minutesOf(p.start);
    const e = minutesOf(p.end);
    if (s <= mins && mins < e) {
      if (!active) active = p;
    } else if (mins < s) {
      if (!next || minutesOf(next.start) > s) next = p;
    }
  }

  if (active) {
    const summary = pairSummary(active);
    addText(root, "Сейчас идёт", { font: Font.boldSystemFont(10), color: col.accent, lineLimit: 1 });
    addText(root, summary.subject, {
      font: Font.semiboldSystemFont(16),
      color: col.text,
      lineLimit: 2,
      minScale: 0.65,
    });
    const left = minutesOf(active.end) - mins;
    addText(root, `до ${active.end} · осталось ${fmtDelta(left)}`, {
      font: Font.mediumSystemFont(12),
      color: col.text,
      lineLimit: 1,
      minScale: 0.75,
    });
    if (summary.teachers) {
      addText(root, summary.teachers, {
        font: Font.systemFont(11),
        color: col.secondary,
        lineLimit: 1,
        minScale: 0.7,
      });
    }
    if (summary.rooms) {
      addText(root, summary.rooms, {
        font: Font.systemFont(11),
        color: col.secondary,
        lineLimit: 1,
        minScale: 0.7,
      });
    }
  } else if (next) {
    const summary = pairSummary(next);
    const diff = minutesOf(next.start) - mins;
    addText(root, `Следующая · через ${fmtDelta(diff)}`, {
      font: Font.boldSystemFont(10),
      color: col.accent,
      lineLimit: 1,
      minScale: 0.75,
    });
    addText(root, summary.subject, {
      font: Font.semiboldSystemFont(16),
      color: col.text,
      lineLimit: 2,
      minScale: 0.65,
    });
    addText(root, `${next.start}–${next.end}`, {
      font: Font.mediumSystemFont(13),
      color: col.text,
      lineLimit: 1,
    });
    if (summary.teachers) {
      addText(root, summary.teachers, {
        font: Font.systemFont(11),
        color: col.secondary,
        lineLimit: 1,
        minScale: 0.7,
      });
    }
    if (summary.rooms) {
      addText(root, summary.rooms, {
        font: Font.systemFont(11),
        color: col.secondary,
        lineLimit: 1,
        minScale: 0.7,
      });
    }
  } else {
    // На сегодня всё — показываем первую пару завтра
    addText(root, "На сегодня всё", { font: Font.semiboldSystemFont(15), color: col.text, lineLimit: 1 });
    const tomorrowPairs = activePairs(tomorrow);
    if (tomorrowPairs.length) {
      const first = tomorrowPairs[0];
      const summary = pairSummary(first);
      root.addSpacer(2);
      addText(root, `Завтра в ${first.start}`, {
        font: Font.mediumSystemFont(12),
        color: col.accent,
        lineLimit: 1,
      });
      addText(root, summary.subject, {
        font: Font.semiboldSystemFont(13),
        color: col.text,
        lineLimit: 2,
        minScale: 0.7,
      });
      const details = [summary.teachers, summary.rooms].filter(Boolean).join(" · ");
      if (details) {
        addText(root, details, {
          font: Font.systemFont(11),
          color: col.secondary,
          lineLimit: 2,
          minScale: 0.7,
        });
      }
    } else {
      addText(root, "Завтра пар нет", { font: Font.systemFont(12), color: col.secondary, lineLimit: 1 });
    }
  }

  setWidgetUrl(w);
  w.refreshAfterDate = new Date(Date.now() + REFRESH_MINUTES * 60000);
  return w;
}

// ─────────────────────────── большой виджет ───────────────────────────

function addDayList(root, pairs, fontSize) {
  const list = root.addStack();
  list.layoutVertically();
  list.spacing = 3;
  for (const p of pairs) {
    const lines = pairLines(p);
    const row = list.addStack();
    row.layoutHorizontally();
    row.topAlignItems();
    row.spacing = 6;

    const left = row.addStack();
    left.layoutVertically();
    left.size = new Size(60, 0);
    addText(left, `${p.n} пара`, {
      font: Font.mediumSystemFont(Math.max(9, fontSize - 2)),
      color: col.secondary,
      lineLimit: 1,
    });
    addText(left, p.start && p.end ? `${p.start}–${p.end}` : p.start || "", {
      font: Font.mediumSystemFont(Math.max(9, fontSize - 1)),
      color: col.text,
      lineLimit: 1,
      minScale: 0.8,
    });

    const right = row.addStack();
    right.layoutVertically();
    right.spacing = 0;
    for (const line of lines) {
      addText(right, line.text, {
        font: Font.systemFont(fontSize),
        color: line.cancelled ? col.cancelled : col.text,
        lineLimit: 1,
        minScale: 0.8,
      });
    }
  }
}

function buildLarge(data, now) {
  const w = new ListWidget();
  w.backgroundColor = col.bg;
  w.setPadding(14, 16, 14, 16);

  const tomorrowDate = addDays(now, 1);
  const today = dayFor(data, now);
  const tomorrow = dayFor(data, tomorrowDate);
  const todayPairs = today.pairs || [];
  const tomorrowPairs = tomorrow.pairs || [];

  const root = w.addStack();
  root.layoutVertically();
  root.spacing = 3;

  if (!todayPairs.length && !tomorrowPairs.length) {
    addText(root, longDate(now), { font: Font.semiboldSystemFont(14), color: col.text });
    addText(root, "Сегодня и завтра пар нет", {
      font: Font.systemFont(13),
      color: col.secondary,
    });
    setWidgetUrl(w);
    w.refreshAfterDate = new Date(Date.now() + REFRESH_MINUTES * 60000);
    return w;
  }

  // подбираем размер шрифта под высоту большого виджета
  const estimateHeight = (pairs, f) => {
    let h = 0;
    for (const p of pairs) {
      const lines = pairLines(p).length;
      const leftH = (Math.max(9, f - 2) + Math.max(9, f - 1)) * 1.2;
      const rightH = lines * f * 1.3;
      h += Math.max(leftH, rightH) + 3;
    }
    return h;
  };
  let fontSize = 9;
  for (let f = 13; f >= 9; f--) {
    if (
      estimateHeight(todayPairs, f) + estimateHeight(tomorrowPairs, Math.max(9, f - 1)) <=
      268
    ) {
      fontSize = f;
      break;
    }
  }

  // Сегодня
  const head1 = root.addStack();
  head1.layoutHorizontally();
  head1.centerAlignContent();
  addText(head1, `Сегодня · ${longDate(now)}`, {
    font: Font.semiboldSystemFont(14),
    color: col.text,
    lineLimit: 1,
    minScale: 0.8,
  });
  head1.addSpacer();
  const ccToday = cancelledCount(today);
  if (ccToday > 0) {
    addText(head1, `снято: ${ccToday}`, { font: Font.systemFont(10), color: col.warn, lineLimit: 1 });
  }

  if (todayPairs.length) {
    addDayList(root, todayPairs, fontSize);
  } else {
    addText(root, "Сегодня пар нет", { font: Font.systemFont(12), color: col.secondary });
  }

  root.addSpacer(4);
  const div = root.addStack();
  div.size = new Size(0, 1);
  div.backgroundColor = col.divider;
  root.addSpacer(4);

  // Завтра
  const head2 = root.addStack();
  head2.layoutHorizontally();
  head2.centerAlignContent();
  addText(head2, `Завтра · ${longDate(tomorrowDate)}`, {
    font: Font.semiboldSystemFont(13),
    color: col.text,
    lineLimit: 1,
    minScale: 0.8,
  });
  head2.addSpacer();
  const ccTom = cancelledCount(tomorrow);
  if (ccTom > 0) {
    addText(head2, `снято: ${ccTom}`, { font: Font.systemFont(10), color: col.warn, lineLimit: 1 });
  }

  if (tomorrowPairs.length) {
    addDayList(root, tomorrowPairs, Math.max(9, fontSize - 1));
  } else {
    addText(root, "Завтра пар нет", { font: Font.systemFont(12), color: col.secondary });
  }

  root.addSpacer();
  setWidgetUrl(w);
  w.refreshAfterDate = new Date(Date.now() + REFRESH_MINUTES * 60000);
  return w;
}

// ─────────────────────────── полное расписание (запуск из приложения) ───────────────────────────

function esc(s) {
  return String(s ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function buildWeekHtml(data, now) {
  const dow = now.getDay(); // 0=Вс
  const diffToMon = dow === 0 ? 1 : 1 - dow;
  const monday = addDays(now, dow === 0 ? 1 : 1 - dow);
  const todayStr = ymd(now);
  const weekTypeLabel = (t) =>
    t === "denominator" ? "знаменатель" : t === "numerator" ? "числитель" : "";

  let html = `<!DOCTYPE html><html lang="ru"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<style>
  :root { color-scheme: light dark; }
  body { font-family: -apple-system, BlinkMacSystemFont, "SF Pro Text", sans-serif; margin: 0; padding: 14px 12px 30px; background: #F2F2F7; color: #000; }
  h1 { font-size: 20px; margin: 0 0 2px; }
  .sub { color: #6C6C70; font-size: 13px; margin-bottom: 14px; }
  .day { background: #fff; border-radius: 14px; padding: 12px 12px 10px; margin-bottom: 12px; }
  .day.today { outline: 2px solid #0A84FF; }
  .day-head { display: flex; justify-content: space-between; align-items: baseline; margin-bottom: 8px; }
  .day-name { font-weight: 700; font-size: 16px; }
  .day-meta { color: #6C6C70; font-size: 12px; }
  .pair { display: flex; gap: 10px; padding: 6px 0; border-top: 1px solid #ECECF0; }
  .pair:first-of-type { border-top: none; }
  .when { min-width: 74px; flex: none; color: #6C6C70; font-size: 12px; line-height: 1.35; }
  .when b { display: block; color: #000; font-size: 13px; font-weight: 600; }
  .what { flex: 1; }
  .entry { font-size: 14px; line-height: 1.35; margin-bottom: 3px; }
  .entry .subj { font-weight: 600; }
  .entry .meta { color: #6C6C70; font-size: 13px; }
  .cancelled .what { color: #8E8E93; text-decoration: line-through; }
  .cancelled .when { text-decoration: line-through; }
  .empty { color: #8E8E93; font-size: 13px; padding: 4px 0; }
  .footer { color: #8E8E93; font-size: 11px; text-align: center; margin-top: 8px; }
  .dot { display:inline-block; width:8px; height:8px; border-radius:50%; background:#0A84FF; margin-right:5px; vertical-align: middle; }
  @media (prefers-color-scheme: dark) {
    body { background: #1C1C1E; color: #fff; }
    .sub, .day-meta, .when, .entry .meta, .empty, .footer { color: #98989D; }
    .day { background: #2C2C2E; }
    .pair { border-top-color: #3A3A3C; }
    .when b { color: #fff; }
  }
</style></head><body>`;

  html += `<h1>ИС1-45 · расписание</h1>`;
  const weekDay0 = dayFor(data, monday);
  const wt = weekTypeLabel(weekDay0.week_type);
  html += `<div class="sub">Неделя ${esc(wt)} · Пн ${monday.getDate()} ${MONTHS_GEN[monday.getMonth()]}</div>`;

  let shown = 0;
  for (let i = 0; i < 6; i++) {
    const d = addDays(monday, i);
    const key = ymd(d);
    const day = data.days[key] || { pairs: [], week_type: null, has_changes: false };
    const pairs = day.pairs || [];
    if (!pairs.length && key !== todayStr) shown++; // пустые дни тоже рисуем
    const isToday = key === todayStr;
    html += `<div class="day${isToday ? " today" : ""}">`;
    html += `<div class="day-head"><div class="day-name">${isToday ? '<span class="dot"></span>' : ""}${esc(
      WEEKDAYS_FULL[d.getDay()]
    )}</div><div class="day-meta">${d.getDate()} ${MONTHS_GEN[d.getMonth()]}${
      day.has_changes ? " · замены учтены" : ""
    }</div></div>`;

    if (!pairs.length) {
      html += `<div class="empty">Пар нет</div>`;
    } else {
      for (const p of pairs) {
        if (p.cancelled) {
          const subj = p.entries && p.entries[0] ? p.entries[0].subject : "";
          html += `<div class="pair cancelled"><div class="when"><b>${p.n} пара</b>${
            p.start && p.end ? `${esc(p.start)}–${esc(p.end)}` : ""
          }</div><div class="what"><div class="entry"><span class="subj">${esc(subj)}</span> — снята${
            p.reason && p.reason !== "снято" ? ` (${esc(p.reason)})` : ""
          }</div></div></div>`;
        } else {
          html += `<div class="pair"><div class="when"><b>${p.n} пара</b>${
            p.start && p.end ? `${esc(p.start)}–${esc(p.end)}` : esc(p.start || "")
          }</div><div class="what">`;
          for (const e of p.entries || []) {
            const meta = [e.teacher, e.room].filter(Boolean).map(esc).join(" · ");
            html += `<div class="entry"><span class="subj">${esc(e.subject)}${
              e.subgroup ? ` <span class="meta">(${esc(e.subgroup)})</span>` : ""
            }</span>${meta ? ` <span class="meta">— ${meta}</span>` : ""}</div>`;
          }
          html += `</div></div>`;
        }
      }
    }
    html += `</div>`;
  }

  const gen = data.generated_at ? new Date(data.generated_at) : null;
  const genStr = gen
    ? `${pad2(gen.getDate())}.${pad2(gen.getMonth() + 1)}.${gen.getFullYear()} ${pad2(gen.getHours())}:${pad2(
        gen.getMinutes()
      )}`
    : "—";
  html += `<div class="footer">Данные обновлены: ${esc(genStr)}<br>Нажмите «Готово», чтобы закрыть</div>`;
  html += `</body></html>`;
  return html;
}

async function showInApp() {
  const web = new WebView();
  try {
    const { data, offline } = await loadData(true);
    await web.loadHTML(buildWeekHtml(data, new Date()));
    await web.present(true);
    if (offline) {
      // данные из кэша — не мешаем показу, просто предупреждаем в консоли
      console.log("Показаны кэшированные данные (нет связи с GitHub)");
    }
  } catch (e) {
    const html = `<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><style>body{font-family:-apple-system;padding:24px;color-scheme:light dark}</style></head><body><h2>Не удалось загрузить расписание</h2><p>${esc(
      e && e.message ? e.message : String(e)
    )}</p><p>Проверьте интернет и правильность ссылки DATA_URL в скрипте.</p></body></html>`;
    await web.loadHTML(html);
    await web.present(true);
  }
}

// ─────────────────────────── точка входа ───────────────────────────

async function main() {
  if (!config.runsInWidget) {
    await showInApp();
    return;
  }

  let loaded;
  try {
    loaded = await loadData(false);
  } catch (e) {
    const w = new ListWidget();
    w.backgroundColor = col.bg;
    w.setPadding(12, 14, 12, 14);
    addText(w, "ИС1-45", { font: Font.semiboldSystemFont(13), color: col.text });
    addText(w, "Нет данных", { font: Font.systemFont(11), color: col.secondary });
    addText(w, "Откройте скрипт", { font: Font.systemFont(10), color: col.tertiary });
    setWidgetUrl(w);
    Script.setWidget(w);
    Script.complete();
    return;
  }

  const data = loaded.data;
  const now = new Date();
  const family = config.widgetFamily || "medium";
  let widget;
  if (family === "small") widget = buildSmall(data, now);
  else if (family === "large" || family === "extraLarge") widget = buildLarge(data, now);
  else widget = buildMedium(data, now);

  if (config.runsInWidget) {
    Script.setWidget(widget);
  } else {
    await widget.presentMedium();
  }
  Script.complete();
}

await main();
