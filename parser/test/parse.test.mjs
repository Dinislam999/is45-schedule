import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import ExcelJS from 'exceljs';
import { CONFIG } from '../config.mjs';
import {
  parseMainXlsx,
  basePairsForDay,
  parseChangesHtml,
  parseLessonSpec,
  parseReplacement,
  applyChangesToDay,
  rowsForGroup,
  weekTypeForDate,
  updateAnchor,
  buildData,
  findMainScheduleUrl,
} from '../parse.mjs';

const here = path.dirname(fileURLToPath(import.meta.url));
const fx = (name) => path.join(here, 'fixtures', name);

const xlsxBuf = fs.readFileSync(fx('oit_1sem.xlsx'));
const raspPage = fs.readFileSync(fx('raspisanie.html'), 'utf8');
const sampleHtml = fs.readFileSync(fx('changes_sample.html'), 'utf8');
const nextHtml = fs.readFileSync(fx('changes_next.html'), 'utf8');

test('findMainScheduleUrl находит ссылку ОИТ xlsx', () => {
  const url = findMainScheduleUrl(raspPage, CONFIG.mainPageUrl);
  assert.equal(url, 'https://ygk.edu.yar.ru/pages/rasp/26-27/oit_1sem.xlsx');
});

test('parseMainXlsx: блок ИС1-45/ИС1-46/ИС2-32 и цвета числитель/знаменатель', async () => {
  const main = await parseMainXlsx(xlsxBuf, 'ИС1-45');
  assert.equal(main.sheetName, 'ИС-3 курс ИС-4 курс');
  assert.match(main.blockHeader, /ИС1-45\/ИС1-46\/ИС2-32/);

  const mon = main.days[0].pairs;
  // Понедельник 4 пара: белые = 2 подгруппы, розовые = 2 подгруппы
  assert.equal(mon[4].white.length, 2);
  assert.deepEqual(
    mon[4].white.map((e) => [e.teacher, e.room]),
    [
      ['Васильченко М.О.', 'Б301'],
      ['Панасюк А.Д.', 'Б309'],
    ]
  );
  assert.equal(mon[4].hasPink, true);
  assert.equal(mon[4].pink.length, 2);
  assert.deepEqual(
    mon[4].pink.map((e) => [e.subject, e.teacher, e.room]),
    [
      ['МДК.05.03 Тестирование ИС', 'Юров А.А.', 'Б301'],
      ['МДК.05.03 Тестирование ИС', 'Вакансия', 'Б301'],
    ]
  );

  // Понедельник 5 пара — без розовых строк (общая)
  assert.equal(mon[5].hasPink, false);
  assert.equal(mon[5].white.length, 1);
  assert.equal(mon[5].white[0].subject, 'Физическая культура');

  // Понедельник 6 пара — белая есть, розовая пустая (= в знаменателе нет пары)
  assert.equal(mon[6].hasPink, true);
  assert.equal(mon[6].white.length, 1);
  assert.equal(mon[6].pink.length, 0);

  // Вторник 4 пара: белая — Эффективное поведение, розовая — УП 05
  const tue = main.days[1].pairs;
  assert.equal(tue[4].white[0].subject, 'Эффективное поведение на рынке труда');
  assert.equal(tue[4].pink[0].subject, 'УП 05 Учебная практика');

  // Среда 5 пара: белая пустая, розовая — п/гр1
  const wed = main.days[2].pairs;
  assert.equal(wed[5].hasPink, true);
  assert.equal(wed[5].white.length, 0);
  assert.equal(wed[5].pink.length, 1);
  assert.equal(wed[5].pink[0].subject, 'МДК.03.02 Управление проектами');
  assert.equal(wed[5].pink[0].subgroup, 'п/гр1');
  assert.equal(wed[5].pink[0].teacher, 'Байдина Ю.А.');
  assert.equal(wed[5].pink[0].room, 'Б308');

  // Среда 2 пара: белая — 2 подгруппы (2 препода, 2 аудитории), розовая — 1
  assert.equal(wed[2].white.length, 2);
  assert.deepEqual(wed[2].white.map((e) => e.room), ['Б302', 'Б301']);
  assert.equal(wed[2].pink.length, 1);
  assert.equal(wed[2].pink[0].room, 'Б302');

  // Четверг 3 пара: розовая — п/гр2
  const thu = main.days[3].pairs;
  assert.equal(thu[3].white.length, 0);
  assert.equal(thu[3].pink.length, 1);
  assert.equal(thu[3].pink[0].subgroup, 'п/гр2');

  // Пятница 2 пара
  const fri = main.days[4].pairs;
  assert.equal(fri[2].white[0].subject, 'МДК.05.03 Тестирование ИС');
  assert.equal(fri[2].pink[0].subject, 'МДК.03.02 Управление проектами');
});

test('basePairsForDay: числитель vs знаменатель', async () => {
  const main = await parseMainXlsx(xlsxBuf, 'ИС1-45');
  const bells = CONFIG.bellsWeekday;

  const monNum = basePairsForDay(main, 1, 'numerator', bells);
  assert.deepEqual(monNum.map((p) => p.n), [4, 5, 6]);
  assert.equal(monNum[0].start, '15:05');
  assert.equal(monNum[0].end, '16:35');

  const monDen = basePairsForDay(main, 1, 'denominator', bells);
  assert.deepEqual(monDen.map((p) => p.n), [4, 5]); // 6 пары в знаменатель нет
  assert.equal(monDen[0].entries[0].subject, 'МДК.05.03 Тестирование ИС');
  assert.equal(monDen[1].entries[0].subject, 'Физическая культура'); // общая

  const wedNum = basePairsForDay(main, 3, 'numerator', bells);
  assert.deepEqual(wedNum.map((p) => p.n), [2, 3, 4]);
  assert.equal(wedNum[0].entries.length, 2);

  const wedDen = basePairsForDay(main, 3, 'denominator', bells);
  assert.deepEqual(wedDen.map((p) => p.n), [2, 3, 4, 5]);
  assert.equal(wedDen[0].entries.length, 1);
  assert.equal(wedDen[3].entries[0].subgroup, 'п/гр1');

  // Воскресенье — всегда пусто
  assert.deepEqual(basePairsForDay(main, 0, 'numerator', bells), []);
});

test('parseChangesHtml: шапка, дата, чётность недели, строки таблицы', () => {
  const sample = parseChangesHtml(sampleHtml);
  assert.equal(sample.date, '2026-12-16');
  assert.equal(sample.weekType, 'denominator');
  assert.equal(sample.shift, 'вторая');
  assert.equal(sample.rows.length, 11);

  const next = parseChangesHtml(nextHtml);
  assert.equal(next.date, '2026-12-17');
  assert.equal(next.weekType, 'denominator');
  assert.equal(next.shift, 'первая');
  assert.equal(next.rows.length, 1);

  const tu = sample.rows.find((r) => r.group === 'ТУ1-21' && r.lessonsRaw === '4,5');
  assert.ok(tu);
  assert.equal(tu.base, 'Ин.яз.Пред.деят.');
  assert.equal(tu.replacement, 'снято');

  const mgmt = sample.rows.find((r) => r.group === 'ТУ1-21' && r.lessonsRaw === '0-2');
  assert.equal(mgmt.replacement, 'Менеджмент Мартынова С.В.');
  assert.equal(mgmt.room, 'Ф104');

  // «числитель» в шапке распознаётся
  const numHtml = sampleHtml.replace('(Знаменатель)', '(Числитель)');
  assert.equal(parseChangesHtml(numHtml).weekType, 'numerator');
});

test('rowsForGroup: точное совпадение группы, в т.ч. список через /', () => {
  const rows = [
    { group: 'ИС1-45' },
    { group: 'ИС1-46' },
    { group: 'ИС1-45/ИС1-46' },
    { group: 'ис1-45 ' },
    { group: 'ИС1-450' },
  ];
  assert.equal(rowsForGroup(rows, 'ИС1-45').length, 3);

  const sample = parseChangesHtml(sampleHtml);
  assert.equal(rowsForGroup(sample.rows, 'ИС1-45').length, 2); // строки 7 и 8, ИС1-46 не считается
  assert.equal(rowsForGroup(sample.rows, 'ИС1-43').length, 1);
});

test('parseLessonSpec: диапазоны, перечисления, время', () => {
  assert.deepEqual(parseLessonSpec('4,5'), { numbers: [4, 5], time: null });
  assert.deepEqual(parseLessonSpec('0-2'), { numbers: [0, 1, 2], time: null });
  assert.deepEqual(parseLessonSpec('3-6'), { numbers: [3, 4, 5, 6], time: null });
  assert.deepEqual(parseLessonSpec('0,3'), { numbers: [0, 3], time: null });
  assert.deepEqual(parseLessonSpec(''), { numbers: [], time: null });
  assert.deepEqual(parseLessonSpec('9.20'), { numbers: [], time: '09:20' });
});

test('parseReplacement: снято, самоподготовка, преподы, склеенные аудитории', () => {
  assert.deepEqual(parseReplacement('снято', ''), {
    cancelled: true,
    reason: 'снято',
    entries: [],
  });
  assert.deepEqual(parseReplacement('день самоподготовки', ''), {
    cancelled: true,
    reason: 'день самоподготовки',
    entries: [],
  });

  const mgmt = parseReplacement('Менеджмент Мартынова С.В.', 'Ф104');
  assert.equal(mgmt.cancelled, false);
  assert.deepEqual(mgmt.entries, [
    { subject: 'Менеджмент', teacher: 'Мартынова С.В.', room: 'Ф104', subgroup: null },
  ]);

  const lang = parseReplacement('Ин.язык Петрова У.В.Абрамова К.В.', 'Ф204Ф403');
  assert.equal(lang.entries.length, 2);
  assert.deepEqual(lang.entries, [
    { subject: 'Ин.язык', teacher: 'Петрова У.В.', room: 'Ф204', subgroup: null },
    { subject: 'Ин.язык', teacher: 'Абрамова К.В.', room: 'Ф403', subgroup: null },
  ]);

  // только преподаватель — предмет берётся из основного расписания позже
  const onlyTeacher = parseReplacement('Утешев В.В.', 'М208');
  assert.deepEqual(onlyTeacher.entries, [
    { subject: '', teacher: 'Утешев В.В.', room: 'М208', subgroup: null },
  ]);

  // несколько преподавателей, склеенных без пробелов, и склеенные аудитории
  const two = parseReplacement('МДК 05.03, УП 03 Васильченко М.О.Королева П.Д.', 'Б309Б301');
  assert.equal(two.entries.length, 2);
  assert.equal(two.entries[0].teacher, 'Васильченко М.О.');
  assert.equal(two.entries[1].teacher, 'Королева П.Д.');
  assert.equal(two.entries[0].room, 'Б309');
  assert.equal(two.entries[1].room, 'Б301');
  assert.equal(two.entries[1].subject, 'МДК 05.03, УП 03');

  // несколько разных подгрупп в одной строке
  const multi = parseReplacement(
    'МДК 01.01 Т.1.2.п/гр.1 Хухарева Н.Е. МДК 01.01 Т.1.3.п/гр.2 Ткачев М.С.',
    'Б409Б502'
  );
  assert.equal(multi.entries.length, 2);
  assert.equal(multi.entries[0].teacher, 'Хухарева Н.Е.');
  assert.equal(multi.entries[0].room, 'Б409');
  assert.equal(multi.entries[0].subgroup, 'п/гр1');
  assert.equal(multi.entries[1].teacher, 'Ткачев М.С.');
  assert.equal(multi.entries[1].room, 'Б502');
  assert.equal(multi.entries[1].subgroup, 'п/гр2');

  // ДОТ / спортзал / «снято» с пробелами
  assert.equal(parseReplacement('Физкультура Червякова А.В.', 'Сп.зал').entries[0].room, 'Сп.зал');
  assert.equal(parseReplacement('МДК 02.02 Лапин И.В.', 'ДОТ').entries[0].room, 'ДОТ');
  assert.equal(parseReplacement(' снято ', '').cancelled, true);
});

test('applyChangesToDay: подмена, снятие, предмет из базы, создание новой пары', async () => {
  const main = await parseMainXlsx(xlsxBuf, 'ИС1-45');
  const bells = CONFIG.bellsWeekday;
  const wedNum = basePairsForDay(main, 3, 'numerator', bells);
  assert.deepEqual(wedNum.map((p) => p.n), [2, 3, 4]);

  const rows = [
    { group: 'ИС1-45', lessonsRaw: '2', base: 'МДК.09.03', replacement: 'История России Горбачёв В.Н.', room: 'Ф106' },
    { group: 'ИС1-45', lessonsRaw: '4,5', base: '', replacement: 'снято', room: '' },
    { group: 'ИС1-45', lessonsRaw: '3', base: 'УП 05', replacement: 'Утешев В.В.', room: 'М208' },
    { group: 'ИС1-46', lessonsRaw: '6', base: '', replacement: 'Математика Иванова А.А.', room: 'Б101' },
    { group: 'ИС1-45', lessonsRaw: '1', base: '', replacement: 'МДК 02.01 Петров П.П.', room: 'Б202' },
  ];
  const res = applyChangesToDay(wedNum, rowsForGroup(rows, 'ИС1-45'), bells);
  assert.deepEqual(res.map((p) => p.n), [1, 2, 3, 4, 5]);

  // 1 пара добавлена заменой
  assert.deepEqual(res[0].entries, [
    { subject: 'МДК 02.01', teacher: 'Петров П.П.', room: 'Б202', subgroup: null },
  ]);
  assert.equal(res[0].start, '09:20');
  assert.equal(res[0].end, '10:50');

  // 2 пара подменена
  assert.equal(res[1].entries[0].subject, 'История России');
  assert.equal(res[1].entries[0].teacher, 'Горбачёв В.Н.');
  assert.equal(res[1].entries[0].room, 'Ф106');

  // 3 пара: только преподаватель в замене — предмет из базы
  assert.equal(res[2].entries[0].subject, 'УП 05 Учебная практика');
  assert.equal(res[2].entries[0].teacher, 'Утешев В.В.');
  assert.equal(res[2].entries[0].room, 'М208');
  assert.equal(res[2].cancelled, false);

  // 4 и 5 сняты, у 4 предмет из базы
  assert.equal(res[3].cancelled, true);
  assert.equal(res[3].reason, 'снято');
  assert.equal(res[3].entries[0].subject, 'УП 03 Учебная практика');
  assert.equal(res[4].cancelled, true);
  assert.equal(res[4].start, '17:05');
  assert.equal(res[4].end, '18:35');

  // ИС1-46 не повлияла: 6 пары нет
  assert.equal(res.find((p) => p.n === 6), undefined);

  // «день самоподготовки»
  const prep = applyChangesToDay(
    wedNum,
    [{ group: 'ИС1-45', lessonsRaw: '3', base: '', replacement: 'день самоподготовки', room: '' }],
    bells
  );
  const p3 = prep.find((p) => p.n === 3);
  assert.equal(p3.cancelled, true);
  assert.equal(p3.reason, 'день самоподготовки');
  assert.equal(p3.entries[0].subject, 'УП 05 Учебная практика');
});

test('чётность недели: якорь и переключение', () => {
  const anchor = { date: '2026-12-16', type: 'denominator' };
  assert.equal(weekTypeForDate('2026-12-14', anchor), 'denominator');
  assert.equal(weekTypeForDate('2026-12-20', anchor), 'denominator');
  assert.equal(weekTypeForDate('2026-12-21', anchor), 'numerator');
  assert.equal(weekTypeForDate('2026-12-27', anchor), 'numerator');
  assert.equal(weekTypeForDate('2026-12-28', anchor), 'denominator');
  assert.equal(weekTypeForDate('2027-01-11', anchor), 'denominator');
  assert.equal(weekTypeForDate('2027-01-18', anchor), 'numerator');
  assert.equal(weekTypeForDate('2026-12-09', anchor), 'numerator');

  const newer = updateAnchor(anchor, { date: '2027-01-11', type: 'numerator' });
  assert.deepEqual(newer, { date: '2027-01-11', type: 'numerator' });
  // страница за более старую дату якорь не отодвигает
  assert.deepEqual(updateAnchor(newer, { date: '2026-12-17', type: 'denominator' }), newer);
});

test('buildData: собирает дни вокруг сегодня, применяет замены и чётность', async () => {
  const main = await parseMainXlsx(xlsxBuf, 'ИС1-45');
  const p1 = parseChangesHtml(sampleHtml); // 16.12, знаменатель, вторая смена, есть ИС1-45
  const p2 = parseChangesHtml(nextHtml); // 17.12, знаменатель, первая смена, ИС1-45 нет

  const data = buildData({
    mainData: main,
    changePages: [p1, p2],
    anchor: null,
    today: '2026-12-16',
  });

  assert.equal(data.group, 'ИС1-45');
  assert.deepEqual(data.anchor, { date: '2026-12-17', type: 'denominator' });
  assert.ok(data.days['2026-12-15']);
  assert.ok(data.days['2026-12-30']);
  assert.equal(Object.keys(data.days).length, 16); // 15.12 … 30.12

  const wed = data.days['2026-12-16'];
  assert.equal(wed.name, 'Среда');
  assert.equal(wed.weekday, 3);
  assert.equal(wed.week_type, 'denominator');
  assert.equal(wed.has_changes, true);
  // 2 пара подменена, 5 снята, остальные из знаменателя среды: 3, 4
  assert.deepEqual(wed.pairs.map((p) => p.n), [2, 3, 4, 5]);
  assert.equal(wed.pairs[0].entries[0].subject, 'История России');
  assert.equal(wed.pairs[0].entries[0].teacher, 'Горбачёв В.Н.');
  assert.equal(wed.pairs[0].start, '11:00');
  assert.equal(wed.pairs[0].end, '12:30');
  assert.equal(wed.pairs[3].cancelled, true);
  assert.equal(wed.pairs[3].entries[0].subject, 'МДК.03.02 Управление проектами');

  // четверг 17.12: замен для нашей группы нет, пары знаменателя четверга
  const thu = data.days['2026-12-17'];
  assert.equal(thu.week_type, 'denominator');
  assert.equal(thu.has_changes, false);
  assert.deepEqual(thu.pairs.map((p) => p.n), [3, 4, 5, 6]);

  // следующая среда — числитель, без замен
  const nextWed = data.days['2026-12-23'];
  assert.equal(nextWed.week_type, 'numerator');
  assert.equal(nextWed.has_changes, false);
  assert.deepEqual(nextWed.pairs.map((p) => p.n), [2, 3, 4]);

  // воскресенье пустое
  assert.deepEqual(data.days['2026-12-20'].pairs, []);

  // суббота по расписанию звонков субботы
  const sat = data.days['2026-12-19'];
  assert.equal(sat.weekday, 6);
  assert.deepEqual(sat.pairs.map((p) => p.n), [1, 2, 3]);
  assert.equal(sat.pairs[0].start, '09:20');
});
