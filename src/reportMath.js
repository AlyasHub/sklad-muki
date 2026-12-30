// 📊 Расчёты для графиков в «Отчётах»: границы периода, прошлый период, группировка по дням/неделям/месяцам, шкала.
// Даты — строки YYYY-MM-DD (местные), вся арифметика через UTC-полночь: сдвигов на день из-за часового пояса нет.
const DAY = 864e5;
const isDate = s => /^\d{4}-\d{2}-\d{2}$/.test(String(s || ""));
const ms = s => Date.parse(s + "T00:00:00Z");
const iso = t => new Date(t).toISOString().slice(0, 10);
export const addDays = (s, n) => iso(ms(s) + n * DAY);
export const daysBetween = (a, b) => Math.round((ms(b) - ms(a)) / DAY);
// Тот же день другого месяца; если такого числа нет (31 → ноябрь) — последний день месяца
export function addMonths(s, n) {
  const [y, m, d] = s.split("-").map(Number);
  const last = new Date(Date.UTC(y, m - 1 + n + 1, 0)).getUTCDate();
  return iso(Date.UTC(y, m - 1 + n, Math.min(d, last)));
}
export const inRange = (d, r) => !!r && isDate(d) && d >= r.start && d <= r.end;

// Границы графика: сам период, но не уже, чем реальные даты в данных (чтобы ни одна отгрузка не выпала из столбиков)
export function periodRange(period, { today, from, to, dates = [] }) {
  const ok = dates.filter(isDate).sort();
  const lo = ok[0], hi = ok[ok.length - 1];
  let start = today, end = today;
  if (period === "week") start = addDays(today, -6);
  else if (period === "month") start = today.slice(0, 8) + "01";
  else if (period === "3month") start = addDays(addMonths(today, -3), 1);
  else if (period === "custom" && isDate(from) && isDate(to) && from <= to) { start = from; end = to < today ? to : (from > today ? to : today); }
  else start = lo || today;
  if (lo && lo < start) start = lo;
  if (hi && hi > end) end = hi;
  return { start, end };
}
// С чем сравнивать: такой же по длине кусок перед периодом. Месяц — те же числа прошлого месяца (1–20 с 1–20).
export function prevRange(period, { today, from, to }) {
  if (period === "week") return { start: addDays(today, -13), end: addDays(today, -7) };
  if (period === "month") { const end = addMonths(today, -1); return { start: end.slice(0, 8) + "01", end }; }
  if (period === "3month") { const start = addDays(addMonths(today, -3), 1); return { start: addMonths(start, -3), end: addDays(start, -1) }; }
  if (period === "custom" && isDate(from) && isDate(to)) {
    const n = daysBetween(from, to < today ? to : today) + 1;
    return n > 0 ? { start: addDays(from, -n), end: addDays(from, -1) } : null;
  }
  return null; // «Всё время» — сравнивать не с чем
}

const MON = ["январь", "февраль", "март", "апрель", "май", "июнь", "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь"];
const MON_OF = ["января", "февраля", "марта", "апреля", "мая", "июня", "июля", "августа", "сентября", "октября", "ноября", "декабря"];
const MON_S = ["янв", "фев", "мар", "апр", "мая", "июн", "июл", "авг", "сен", "окт", "ноя", "дек"];
const WD = ["вс", "пн", "вт", "ср", "чт", "пт", "сб"];
const p = s => s.split("-").map(Number);
export function rangeText(a, b) {
  const [y1, m1, d1] = p(a), [y2, m2, d2] = p(b);
  if (a === b) return `${d1} ${MON_OF[m1 - 1]}`;
  if (y1 === y2 && m1 === m2) return `${d1}–${d2} ${MON_OF[m1 - 1]}`;
  return y1 === y2 ? `${d1} ${MON_S[m1 - 1]} – ${d2} ${MON_S[m2 - 1]}` : `${d1} ${MON_S[m1 - 1]} ${y1} – ${d2} ${MON_S[m2 - 1]} ${y2}`;
}

// Строки (отгрузки и «минус-отгрузки» возвратов) → столбики. Шаг сам: до 31 дня — дни, до ~4 месяцев — недели, дальше — месяцы/годы.
export function bucketsOf(rows, { start, end }) {
  const n = daysBetween(start, end) + 1;
  const months = (p(end)[0] - p(start)[0]) * 12 + p(end)[1] - p(start)[1] + 1;
  const unit = n <= 31 ? "day" : n <= 125 ? "week" : months <= 36 ? "month" : "year";
  const monday = s => addDays(s, -((new Date(ms(s)).getUTCDay() + 6) % 7));
  const keyOf = s => unit === "day" ? s : unit === "week" ? monday(s) : unit === "month" ? s.slice(0, 7) + "-01" : s.slice(0, 4) + "-01-01";
  const next = k => unit === "day" ? addDays(k, 1) : unit === "week" ? addDays(k, 7) : addMonths(k, unit === "month" ? 1 : 12);
  const list = [], by = {};
  for (let k = keyOf(start); k <= end; k = next(k)) {
    const last = addDays(next(k), -1);
    const a = k < start ? start : k, b = last > end ? end : last; // крайние неделя/месяц могут быть неполными
    const [y, m, d] = p(k), [, m1, d1] = p(a);
    list.push(by[k] = {
      key: k, from: a, to: b, kg: 0, rev: 0, set: new Set(),
      axis: unit === "month" ? `${MON_S[m - 1].replace("мая", "май")}${m === 1 || !list.length ? " " + String(y).slice(2) : ""}` : unit === "year" ? String(y) : `${d1} ${MON_S[m1 - 1]}`,
      title: unit === "day" ? `${d} ${MON_OF[m - 1]}, ${WD[new Date(ms(k)).getUTCDay()]}` : unit === "week" ? rangeText(a, b) : unit === "month" ? `${MON[m - 1]} ${y}` : `${y} год`,
    });
  }
  rows.forEach(o => {
    if (!inRange(o.date, { start, end })) return;
    const b = by[keyOf(o.date)]; if (!b) return;
    const kg = o.bags * o.bag_kg;
    b.kg += kg; b.rev += kg * (o.price_per_kg || 0);
    if (!o.isRet) b.set.add((o.clientId || "nm:" + (o.clientName || "")) + "|" + o.date); // заявка = клиент + день, как в плитке
  });
  list.forEach(b => { b.orders = b.set.size; delete b.set; });
  return { unit, list };
}

// Круглые деления шкалы: 0 / 5 000 / 10 000. Минус — если возвратов за день больше, чем отгрузок.
export function scaleOf(lo, hi) {
  lo = Math.min(0, lo); hi = Math.max(0, hi);
  if (hi === lo) hi = 1;
  const raw = (hi - lo) / 3, pow = Math.pow(10, Math.floor(Math.log10(raw)));
  const step = [1, 2, 2.5, 5, 10].map(x => x * pow).find(x => x >= raw - 1e-9);
  const bottom = Math.floor(lo / step + 1e-9) * step, top = Math.ceil(hi / step - 1e-9) * step;
  const ticks = []; for (let i = 0; bottom + i * step <= top + step / 1e6; i++) ticks.push(Math.round((bottom + i * step) * 1e6) / 1e6);
  return { bottom, top, ticks };
}
// Насколько больше/меньше прошлого периода. Прошлый ноль или минус — сравнивать не с чем.
export function deltaOf(cur, prev) {
  if (!(prev > 0)) return null;
  const pct = Math.round((cur - prev) / prev * 100);
  if (pct >= 200) { const x = Math.round(cur / prev * 10) / 10; return { up: true, flat: false, text: `в ${x.toLocaleString("ru-RU")} ${x % 1 === 0 && x >= 5 ? "раз" : "раза"}` }; }
  return { up: pct > 0, flat: pct === 0, text: pct === 0 ? "столько же" : `${Math.abs(pct)}%` };
}
