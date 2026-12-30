// 📊 Графики «Отчётов» (30.12.2026, просьба владельца «типа инфографики»). Числа приходят готовыми из ReportsTab —
// теми же, что в списках ниже; здесь только показ. Цвета — переменные --viz-* в index.css (светлая и тёмная тема).
import React, { useRef, useState } from "react";
import { bucketsOf, scaleOf } from "./reportMath.js";

const nf = n => Math.round(Number(n) || 0).toLocaleString("ru-RU");
const dec = n => (Math.round(n * 10) / 10).toLocaleString("ru-RU");
const full = (v, metric) => `${nf(v)} ${metric === "rev" ? "тг" : "кг"}`;
// Коротко — для шкалы: 5 т, 2,5 млн
const short = (v, metric) => {
  const a = Math.abs(v);
  if (!v) return "0";
  if (metric === "rev") return a >= 1e6 ? `${dec(v / 1e6)} млн` : a >= 1e3 ? `${dec(v / 1e3)} тыс` : nf(v);
  return a >= 1e3 ? `${dec(v / 1e3)} т` : `${nf(v)} кг`;
};
// Цвет закреплён за товаром, а не за местом в списке: бренд — оттенок, сорт — темнее/светлее
const PROD_COLOR = {
  "ДАРАД Высший сорт": ["var(--viz-1)", "#fff"], "ДАРАД Первый сорт": ["var(--viz-2)", "#1C1917"],
  "ДАЛА НАН Высший сорт": ["var(--viz-3)", "#fff"], "ДАЛА НАН Первый сорт": ["var(--viz-4)", "#1C1917"],
  "Отруби": ["var(--viz-5)", "#1C1917"],
};
const PROD_ORDER = Object.keys(PROD_COLOR);

function Card({ title, icon, note, children, wide }) {
  return (
    <section className={`bg-white border border-gray-100 rounded-2xl p-4 min-w-0 ${wide ? "md:col-span-2" : ""}`}>
      <h4 className="font-display font-semibold text-gray-800 flex items-center gap-1.5">{icon}{title}</h4>
      {note && <p className="text-xs text-gray-500 mt-0.5">{note}</p>}
      <div className="mt-3">{children}</div>
    </section>
  );
}

// Горизонтальные столбики: подпись и число видны всегда, наводить не нужно
function Bars({ rows, color, metric }) {
  const max = Math.max(...rows.map(r => r.v), 1);
  return (
    <div className="space-y-2.5">
      {rows.map(r => (
        <div key={r.name}>
          <div className="flex items-baseline justify-between gap-3 text-sm">
            <span className="text-gray-700 truncate">{r.name}</span>
            <span className="font-semibold text-gray-800 whitespace-nowrap tabular-nums">{full(r.v, metric)}</span>
          </div>
          <div className="mt-1 h-2.5"><div className="h-full rounded-r" style={{ width: `${Math.max(0, r.v) / max * 100}%`, minWidth: r.v > 0 ? 3 : 0, background: r.color || color }} /></div>
        </div>
      ))}
    </div>
  );
}

// Столбики по времени. Палец/мышь по графику — подробности сверху (а не под пальцем); с клавиатуры — стрелки.
function Columns({ list, unit, metric, today }) {
  const [at, setAt] = useState(null);
  const box = useRef(null);
  const n = list.length;
  const val = b => (metric === "rev" ? b.rev : b.kg);
  const { bottom, top, ticks } = scaleOf(Math.min(...list.map(val)), Math.max(...list.map(val)));
  const y = v => (v - bottom) / (top - bottom) * 100;
  const pick = e => { const r = box.current.getBoundingClientRect(); setAt(Math.max(0, Math.min(n - 1, Math.floor((e.clientX - r.left) / r.width * n)))); };
  const key = e => {
    if (e.key === "Escape") return setAt(null);
    const d = e.key === "ArrowRight" ? 1 : e.key === "ArrowLeft" ? -1 : 0; if (!d) return;
    e.preventDefault(); setAt(i => Math.max(0, Math.min(n - 1, i == null ? (d > 0 ? 0 : n - 1) : i + d)));
  };
  const sel = at != null ? list[at] : null;
  const best = list.reduce((a, b) => (val(b) > val(a) ? b : a), list[0]);
  const show = sel || best;
  const step = Math.max(1, Math.ceil(n / 6));
  const marks = list.map((b, i) => i).filter(i => i === n - 1 || (i % step === 0 && i <= n - 1 - step)); // последняя дата подписана всегда
  const going = sel && unit !== "day" && today >= sel.from && today <= sel.to; // текущая неделя/месяц ещё не закончились
  return (
    <div>
      <div className="min-h-[44px] mb-3" aria-live="polite">
        <div className="text-xs text-gray-500">{sel ? sel.title : val(best) > 0 ? `Больше всего: ${best.title}` : "За период отгрузок нет, только возвраты"}{going ? " · ещё идёт" : ""}{sel && val(sel) < 0 ? " · вернули больше, чем отгрузили" : ""}</div>
        <div className="text-sm text-gray-600"><b className="font-display text-lg text-gray-800">{full(val(show), metric)}</b> · {metric === "rev" ? full(show.kg, "kg") : full(show.rev, "rev")} · заявок: {show.orders}</div>
      </div>
      <div className="flex">
        <div className="relative w-12 h-40 flex-shrink-0" aria-hidden="true">
          {ticks.map(t => <span key={t} className="absolute right-2 text-[11px] leading-none text-gray-500 whitespace-nowrap tabular-nums" style={{ bottom: `calc(${y(t)}% - 5px)` }}>{short(t, metric)}</span>)}
        </div>
        <div ref={box} tabIndex={0} role="group" aria-label="График отгрузок. Стрелки влево и вправо — по столбикам" onKeyDown={key}
          onPointerDown={pick} onPointerMove={e => { if (e.pointerType === "mouse" || e.buttons) pick(e); }} onPointerLeave={e => { if (e.pointerType === "mouse") setAt(null); }}
          className="relative flex-1 h-40 cursor-pointer rounded focus:outline-none focus-visible:ring-2 focus-visible:ring-amber-300" style={{ touchAction: "pan-y" }}>
          {ticks.map(t => <div key={t} className="absolute inset-x-0 h-px" style={{ bottom: `${y(t)}%`, background: t === 0 ? "var(--viz-axis)" : "var(--viz-grid)" }} />)}
          {list.map((b, i) => {
            const v = val(b);
            return <div key={b.key} className="absolute inset-y-0 pointer-events-none" style={{ left: `${i / n * 100}%`, width: `${100 / n}%` }}>
              <div className={`absolute inset-x-0 mx-auto transition-opacity ${v >= 0 ? "rounded-t" : "rounded-b"}`}
                style={{ width: "calc(100% - 2px)", maxWidth: 24, bottom: `${y(Math.min(0, v))}%`, height: `${Math.abs(v) / (top - bottom) * 100}%`, minHeight: v ? 2 : 0, background: "var(--viz-bar)", opacity: sel && i !== at ? 0.35 : 1 }} />
            </div>;
          })}
        </div>
      </div>
      <div className="relative ml-12 h-4 mt-1.5" aria-hidden="true">
        {marks.map(i => <span key={i} className="absolute text-[11px] leading-none text-gray-500 whitespace-nowrap" style={n > 1 && i === n - 1 ? { right: 0 } : i === 0 && n > 6 ? { left: 0 } : { left: `${(i + 0.5) / n * 100}%`, transform: "translateX(-50%)" }}>{list[i].axis}</span>)}
      </div>
    </div>
  );
}

// Доли товаров: одна полоса из частей + подписи с числами
function Mix({ mix, metric }) {
  const known = PROD_ORDER.filter(k => mix[k]).map(k => ({ name: k, v: mix[k][metric], color: PROD_COLOR[k] }));
  const other = Object.entries(mix).filter(([k]) => !PROD_COLOR[k]).reduce((s, [, x]) => s + x[metric], 0);
  const rows = [...known, { name: "Другое", v: other, color: ["var(--viz-x)", "#1C1917"] }].filter(r => r.v > 0);
  const sum = rows.reduce((s, r) => s + r.v, 0);
  if (!sum) return <div className="text-sm text-gray-400">Нет данных</div>;
  const back = Object.values(mix).reduce((s, x) => s + Math.min(0, x[metric]), 0); // товар, которого вернули больше, чем отгрузили
  const pct = r => { const x = r.v / sum * 100; return x < 1 ? "<1%" : `${Math.round(x)}%`; };
  return (
    <div>
      <div className="flex gap-0.5 h-7" role="img" aria-label={rows.map(r => `${r.name} ${pct(r)}`).join(", ")}>
        {rows.map(r => <div key={r.name} title={`${r.name}: ${full(r.v, metric)} · ${pct(r)}`} className="rounded flex items-center pl-1.5 text-xs font-semibold min-w-[3px]" style={{ flex: `${r.v} 1 0`, background: r.color[0], color: r.color[1] }}>{r.v / sum >= 0.14 ? pct(r) : ""}</div>)}
      </div>
      <div className="mt-3 space-y-1.5 text-sm">
        {rows.map(r => (
          <div key={r.name} className="flex items-center gap-2">
            <span className="w-3 h-3 rounded-sm flex-shrink-0" style={{ background: r.color[0] }} />
            <span className="text-gray-700 truncate">{r.name}</span>
            {r.v / sum < 0.14 && <span className="text-xs text-gray-500">{pct(r)}</span>}
            <span className="ml-auto font-semibold text-gray-800 whitespace-nowrap tabular-nums">{full(r.v, metric)}</span>
          </div>
        ))}
        {back < 0 && <div className="text-xs text-gray-500">Не вошли возвраты сверх отгрузок: {full(back, metric)}</div>}
      </div>
    </div>
  );
}

const TITLE = { day: "Отгрузки по дням", week: "Отгрузки по неделям", month: "Отгрузки по месяцам", year: "Отгрузки по годам" };
// clients/cities/money/debts = null — карточка не показывается (торгпред, один город, нет данных)
export default function ReportCharts({ Icon, rows, range, today, mix, clients, cities, money, debts }) {
  const [metric, setMetric] = useState("kg"); // kg | rev — для всех графиков продаж сразу
  const ic = name => <Icon name={name} size={16} className="text-amber-600" />;
  const { unit, list } = bucketsOf(rows, range);
  const top = (arr, n) => arr.map(x => ({ name: x.name, v: x[metric] })).filter(x => x.v > 0).sort((a, b) => b.v - a.v).slice(0, n);
  const cliAll = clients ? top(clients, Infinity) : [], cliTop = cliAll.slice(0, 7);
  const sumOf = a => a.reduce((s, x) => s + x.v, 0);
  const cityRows = cities ? top(cities, 10) : [];
  const catRows = money ? money.cats.filter(c => c.v > 0).sort((a, b) => b.v - a.v) : [];
  const cats = catRows.length > 6 ? [...catRows.slice(0, 5), { name: `Остальное (${catRows.length - 5})`, v: sumOf(catRows.slice(5)) }] : catRows;
  return (
    <div className="space-y-3">
      <div className="flex items-center justify-between gap-2">
        <h3 className="font-display font-semibold text-gray-800">Графики</h3>
        <div className="flex gap-1" role="group" aria-label="В чём считать">
          {[["kg", "в кг"], ["rev", "в тенге"]].map(([v, l]) => <button key={v} aria-pressed={metric === v} onClick={() => setMetric(v)} className={`px-3.5 py-2 rounded-full text-xs font-medium ${metric === v ? "bg-amber-500 text-white" : "bg-gray-100 text-gray-600"}`}>{l}</button>)}
        </div>
      </div>
      <div className="grid gap-3 md:grid-cols-2">
        <Card icon={ic("chart")} wide title={TITLE[unit]} note="Проведи пальцем по столбикам — покажет подробности"><Columns key={`${unit}|${range.start}|${range.end}`} list={list} unit={unit} metric={metric} today={today} /></Card>
        <Card icon={ic("box")} title="Что продаём"><Mix mix={mix} metric={metric} /></Card>
        {cliTop.length > 0 && <Card icon={ic("user")} title="Кто берёт больше всех" note={cliAll.length > 7 ? `Первые 7 из ${cliAll.length} клиентов — это ${Math.round(sumOf(cliTop) / sumOf(cliAll) * 100)}% всех продаж` : null}><Bars rows={cliTop} color="var(--viz-bar)" metric={metric} /></Card>}
        {cityRows.length > 1 && <Card icon={ic("globe")} title="Продажи по городам"><Bars rows={cityRows} color="var(--viz-bar)" metric={metric} /></Card>}
        {money && money.exp > 0 && ( /* расходов нет или роль их не видит (бухгалтер) — не показываем «Расходы 0», будто всё прибыль */
          <Card icon={ic("cash")} title="Продажи и расходы" note="Продажи — по цене отгрузки, даже если клиент ещё не заплатил">
            <Bars metric="rev" rows={[{ name: "Отгрузили на", v: money.rev, color: "var(--viz-bar)" }, { name: "Расходы", v: money.exp, color: "var(--viz-exp)" }]} />
            <div className="mt-3 pt-3 border-t border-gray-100 flex items-baseline justify-between text-sm"><span className="text-gray-600">Разница</span><b className={`font-display text-lg ${money.rev - money.exp < 0 ? "text-red-600" : "text-gray-800"}`}>{full(money.rev - money.exp, "rev")}</b></div>
            <div className="text-xs text-gray-500 mt-1">Это не чистая прибыль: вычтены только траты из касс</div>
          </Card>
        )}
        {cats.length > 1 && <Card icon={ic("expense")} title="На что ушли расходы"><Bars rows={cats} color="var(--viz-exp)" metric="rev" /></Card>}
        {debts && debts.length > 0 && <Card icon={ic("wallet")} title="Кто больше всех должен" note={`На сегодня, не за период. Всего ${full(sumOf(debts), "rev")}${debts.length > 5 ? `, должников: ${debts.length}` : ""}`}><Bars rows={debts.slice(0, 5)} color="var(--viz-debt)" metric="rev" /></Card>}
      </div>
    </div>
  );
}
