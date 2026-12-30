// Привратник базы. Все чтения/записи идут сюда. Проверяет токен и роль,
// отдаёт только то, что роли положено. Водитель НЕ может прочитать клиентов/цены/чужие отгрузки.
import { verifyToken, sessionOk, signToken, dbList, dbSelect, dbDeleteWhere, dbGet, dbFindBy, dbUpsert, dbDelete, configured, orderLinkSig, claudeJson, SYNC_OVERLAP, idsHash } from "./_lib.js";

const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 6);

// Журнал изменений. Удаления пишем ВСЕГДА и вместе с самой записью — чтобы можно было откатить.
// Правки пишем только по важным справочникам (заявки/склад слишком «шумные», у них своя сверка).
const LOGGED = new Set(["clients", "users", "drivers", "trucks", "lab"]);
const NEVER_LOG = new Set(["changes", "backups", "logins"]);
const titleOf = r => (r && (r.name || r.clientName || r.username || r.note || r.category || r.id)) || "";
async function logChange(u, action, table, record) {
  if (NEVER_LOG.has(table)) return;
  try {
    await dbUpsert("changes", {
      id: uid(), at: new Date().toISOString(), action, table,
      userId: u.uid, userName: u.name, role: u.role,
      recordId: (record && record.id) || "",
      title: String(titleOf(record)).slice(0, 120),
      data: action === "delete" ? record : null, // полная копия удалённой записи для восстановления
    });
  } catch {}
}

// 🧾 История действий для раздела «Долги»: кто внёс/изменил/удалил оплату, корректировки по акту
// сверки, правки карточки клиента. Пишем в ту же таблицу changes, но с table:"activity" (в журнал
// изменений админа эти строки не попадают). Храним за последний год (~400 дней), старше — изредка подчищаем.
const fmtT = n => Math.round(Number(n) || 0).toLocaleString("ru-RU");
const dmy = d => String(d || "").split("-").reverse().join(".");
async function logActivity(u, { kind, client, clientName, text }) {
  if (!text) return;
  try {
    await dbUpsert("changes", {
      id: uid(), at: new Date().toISOString(), table: "activity", kind,
      userId: u.uid, userName: u.name, role: u.role,
      clientId: (client && client.id) || "", clientName: (client && client.name) || clientName || "",
      ownerId: (client && client.ownerId) || "", city: (client && client.city) || "astana",
      text: String(text).slice(0, 300),
    });
    if (Math.random() < 0.02) {
      const cut = new Date(Date.now() - 400 * 864e5).toISOString();
      await dbDeleteWhere("changes", `data->>table=eq.activity&data->>at=lt.${encodeURIComponent(cut)}`);
    }
  } catch {}
}
// Текст про оплату: новая / что поменяли / удаление. null — ничего важного не изменилось (не пишем).
function payText(p, ex, del) {
  if (p && p.recon) { // сверка по месяцам: «долг на дату = …» (пересчёт без смены цифры сверки — не пишем)
    if (del) return `удалил сверку на ${dmy(p.recon)} (${fmtT(p.recon_amount)} тг)`;
    if (ex && Number(ex.recon_amount) === Number(p.recon_amount)) return null;
    return `сверка: долг на ${dmy(p.recon)} = ${fmtT(p.recon_amount)} тг${ex ? ` (было по сверке ${fmtT(ex.recon_amount)})` : ""}`;
  }
  if (p && p.ret) { // возврат муки: мешки на склад, долг меньше
    const r = p.ret, what = `${r.bags} м. ${r.brand} ${r.grade} ${r.bag_kg}кг`;
    if (del) return `удалил возврат муки ${what} (${fmtT(p.amount)} тг)${p.date ? ` от ${dmy(p.date)}` : ""}`;
    if (!ex) return `возврат муки: ${what} — на склад, долг меньше на ${fmtT(p.amount)} тг`;
    return Number(ex.amount) !== Number(p.amount) || (ex.date || "") !== (p.date || "") ? `изменил возврат муки: ${what}, ${fmtT(p.amount)} тг` : null;
  }
  const adj = !!(p && p.adjust);
  if (del) return `${adj ? "удалил корректировку по акту сверки" : "удалил оплату"} ${fmtT(p.amount)} тг${p.date ? ` от ${dmy(p.date)}` : ""}`;
  if (!ex) return adj
    ? `корректировка по акту сверки: долг ${Number(p.amount) >= 0 ? "уменьшен" : "увеличен"} на ${fmtT(Math.abs(Number(p.amount) || 0))} тг`
    : `внёс оплату ${fmtT(p.amount)} тг${p.method ? ` · ${p.method}` : ""}${p.date ? ` · ${dmy(p.date)}` : ""}`;
  const ch = [];
  if (Number(ex.amount) !== Number(p.amount)) ch.push(`сумма ${fmtT(ex.amount)} → ${fmtT(p.amount)} тг`);
  if ((ex.method || "") !== (p.method || "")) ch.push(`способ ${ex.method || "—"} → ${p.method || "—"}`);
  if ((ex.date || "") !== (p.date || "")) ch.push(`дата ${dmy(ex.date)} → ${dmy(p.date)}`);
  if ((ex.note || "") !== (p.note || "")) ch.push("комментарий");
  return ch.length ? `изменил ${adj ? "корректировку" : "оплату"}: ${ch.join(", ")}` : null;
}
// Текст про карточку клиента: что именно поменяли (реквизиты, цены, адреса). null — ничего важного.
function clientText(c, ex) {
  if (!ex) return "добавил клиента";
  const F = { name: "название", org_name: "организация", bin: "БИН", director: "директор", bank: "банк", iik: "ИИК", bik: "БИК", legal_address: "юр. адрес", address: "адрес", address_label: "название адреса", contact: "телефон", contact_name: "контакт", gis_link: "2ГИС", access_note: "как заехать", work_hours: "время работы" };
  const ch = Object.entries(F).filter(([k]) => String(ex[k] || "") !== String(c[k] || "")).map(([, l]) => l);
  const pk = p => `${p.brand} ${p.grade} ${p.bag_kg}кг`;
  const oldP = new Map((ex.prices || []).map(p => [pk(p), Number(p.price_per_kg)]));
  const newP = new Map((c.prices || []).map(p => [pk(p), Number(p.price_per_kg)]));
  const pr = [];
  for (const [k, v] of newP) { const o = oldP.get(k); if (o === undefined) pr.push(`${k}: ${v}`); else if (o !== v) pr.push(`${k}: ${o} → ${v}`); }
  for (const k of oldP.keys()) if (!newP.has(k)) pr.push(`${k}: убрана`);
  if (pr.length) ch.push(`цены (${pr.slice(0, 4).join("; ")}${pr.length > 4 ? "…" : ""})`);
  const ptsKey = x => JSON.stringify((x.points || []).map(p => [p.label || "", p.address || ""]));
  if (ptsKey(ex) !== ptsKey(c)) ch.push("адреса доставки");
  if ((ex.ownerId || "") !== (c.ownerId || "")) ch.push("группа");
  if ((ex.rep_uid || "") !== (c.rep_uid || "")) ch.push("торгпред клиента");
  if ((ex.segment || "") !== (c.segment || "")) ch.push(`тип: ${({ b2b: "B2B", market: "Open market" })[c.segment] || "не указан"}`);
  if ((ex.city || "astana") !== (c.city || "astana")) ch.push("город");
  if (!!ex.paused !== !!c.paused) ch.push(c.paused ? `работа приостановлена${c.paused_note ? ` (${c.paused_note})` : ""}` : "работа возобновлена");
  return ch.length ? `изменил карточку: ${ch.join(", ")}` : null;
}
async function logPay(u, p, ex, del = false) {
  const text = payText(p, ex, del);
  if (!text) return;
  let cl = null; if (p && p.clientId) { try { cl = await dbGet("clients", p.clientId); } catch {} }
  await logActivity(u, { kind: p.adjust ? "adjust" : "payment", client: cl, clientName: p.clientName, text });
}
async function logClient(u, c, ex, del = false) {
  await logActivity(u, { kind: "client", client: del ? ex : c, text: del ? "удалил клиента" : clientText(c, ex) });
}

// Снимок всей базы (для резервной копии)
export async function makeSnapshot(by) {
  const tables = ["clients", "stock", "orders", "drivers", "trucks", "users", "expenses"];
  const data = {}, counts = {};
  for (const t of tables) { const rows = await dbList(t); data[t] = rows; counts[t] = rows.length; }
  const snap = { id: uid(), at: new Date().toISOString(), by: by || "автоматически", counts, data };
  await dbUpsert("backups", snap);
  // держим последние 14 копий, старые чистим
  try {
    const all = (await dbList("backups")).sort((a, b) => String(b.at).localeCompare(String(a.at)));
    for (const old of all.slice(14)) await dbDelete("backups", old.id);
  } catch {}
  return { id: snap.id, at: snap.at, counts };
}
// Снимок целиком (для скачивания и отправки на почту)
export async function getSnapshot(id) {
  return await dbGet("backups", id);
}

export default async function handler(req, res) {
  if (req.method !== "POST") return res.status(405).json({ error: "POST only" });
  if (!configured()) return res.status(500).json({ error: "Сервер не настроен" });

  const { token, op, table, item, id } = req.body || {};
  const u = verifyToken(token);
  if (!u) return res.status(401).json({ error: "Сессия истекла — войдите заново" });

  try {
    // Пользователь удалён в «Доступе» → доступ закрыт сразу (при ближайшем запросе выкинет на вход)
    const me = await dbGet("users", u.uid); // точечно по id, не грузим всех пользователей
    if (!me) return res.status(401).json({ error: "Доступ закрыт администратором — войдите заново" });
    if (!sessionOk(u, me)) return res.status(401).json({ error: "Пароль изменён — войдите с новым паролем" });
    // Права считаем по СВЕЖЕЙ карточке из базы (токен может устареть): роль, город(а).
    // Так изменения роли/городов действуют сразу, без ожидания перевыпуска токена.
    u.role = me.role || u.role;
    u.name = me.name || u.name;
    u.driverId = me.driverId || u.driverId || "";
    u.city = me.city || "";
    u.cities = (me.cities && me.cities.length) ? me.cities : (me.city ? [me.city] : []);
    u.seeGroups = Array.isArray(me.seeGroups) ? me.seeGroups : []; // торгпред: чьих ещё клиентов видит ("_main" = наши, или id торгпредов)
    u.access = u.role === "custom" ? cleanAccess(me.access) : {}; // «Свой набор разделов»: какие разделы смотреть/править
    // Последняя активность + журнал заходов.
    // ВАЖНО: пишем с await — Vercel замораживает функцию после ответа, и «фоновые» записи погибают.
    // «Заход» в журнал пишем РАЗ В ДЕНЬ на человека (по календарю Астаны, UTC+5) — иначе журнал
    // «молчал»: приложение (PWA) висит открытым и фоном обновляется, поэтому 30-минутный простой
    // почти не наступает и новые записи не появлялись. Плюс отмечаем возвращение после >30 минут.
    // Запускаем сразу, а ждём ниже: при загрузке данных (loadAll) — одновременно с чтением таблиц (быстрее вход),
    // при остальных операциях — до их выполнения, как раньше. В любом случае до ответа (Vercel замораживает после).
    const touchP = (async () => {
      const nowMs = Date.now();
      const todayAstana = new Date(nowMs + 5 * 3600000).toISOString().slice(0, 10);
      const gap5 = !me.last_seen || nowMs - Date.parse(me.last_seen) > 5 * 60000;
      const gap30 = !me.last_seen || nowMs - Date.parse(me.last_seen) > 30 * 60000;
      const newDay = me.last_open_day !== todayAstana;
      if (gap5 || newDay) {
        if (newDay || gap30) {
          try {
            await dbUpsert("logins", { id: uid(), userId: me.id, name: me.name, username: me.username, role: me.role, at: new Date().toISOString(), kind: "open" });
            // Держим журнал компактным — оставляем только 200 свежих (по id ≈ по времени),
            // всё, что старее 200-й записи, удаляем одним запросом. id монотонно растёт (uid на Date.now()).
            const newest = await dbSelect("logins", "select=id&order=id.desc&limit=200");
            if (newest.length >= 200) { const edge = newest[newest.length - 1].id; await dbDeleteWhere("logins", `id=lt.${encodeURIComponent(edge)}`); }
          } catch {}
        }
        // карточку перечитываем прямо перед записью: пока писали журнал, админ мог её изменить (завести кассу, сменить
        // права) или удалить — старой копией не затираем и удалённого не воскрешаем
        try { const cur = await dbGet("users", me.id); if (cur) await dbUpsert("users", { ...cur, last_seen: new Date().toISOString(), last_open_day: todayAstana }); } catch {}
      }
    })().catch(() => {});
    if (op === "loadAll") {
      // Все таблицы за один запрос — быстрее, чем 7 отдельных вызовов.
      // proto 2 (новое приложение): не прочитанная таблица — meta[t].err (приложение оставит то, что было, а не
      // «сотрёт» заявки); since/ids — частичное обновление (только изменённые строки, см. src/sync.js).
      // Без proto — как раньше (старые версии приложения на телефонах, пока не обновились).
      const tables = ["clients", "stock", "orders", "drivers", "trucks", "users", "expenses", "logins", "notes", "kgd_clients", "kgd_docs", "cashbox", "payments", "crm", "lab"];
      const body = req.body || {};
      const proto2 = body.proto === 2;
      const since = proto2 && body.since && typeof body.since === "object" ? body.since : null;
      const known = (proto2 && body.ids && typeof body.ids === "object") ? body.ids : {};
      const out = {}, meta = {};
      const CORE = ["orders", "clients", "stock", "payments"]; // без них старое приложение показало бы пустоту
      let coreFailed = false;
      await Promise.all([touchP, ...tables.map(async t => {
        let rows;
        try { rows = await listFor(u, t); } catch (e) {
          // таблицы ещё нет в базе (kgd_docs, crm…) — это просто пусто, не ошибка
          if (/PGRST205|does not exist|Could not find the table/i.test(String((e && e.message) || e))) { out[t] = []; return; }
          if (proto2) meta[t] = { err: 1 }; else { out[t] = []; if (CORE.includes(t)) coreFailed = true; }
          return;
        }
        if (!since || !(t in since)) { out[t] = rows; return; } // таблица целиком
        const from = (Number(since[t]) || 0) - SYNC_OVERLAP;
        // только записанные с отметкой _v и новее; старые записи (без _v) не менялись с полной загрузки — они у
        // телефона уже есть, а если какой-то нет — это поймает отпечаток id ниже (тогда полная загрузка)
        out[t] = rows.filter(r => r && r._v && Number(r._v) > from);
        const ids = rows.map(r => r && r.id), h = idsHash(ids);
        meta[t] = h === known[t] ? { h } : { h, ids };
      })]);
      // Старая версия приложения (без proto 2) при пустой таблице стёрла бы у себя заявки — пусть лучше получит
      // ошибку: тогда она оставит то, что уже показывает, и напишет «Нет связи с базой».
      if (coreFailed) return res.status(503).json({ error: "База временно недоступна — попробуйте через минуту" });
      // Автопродление входа: токену осталось меньше 7 дней — выдаём свежий, клиент тихо подхватит.
      // Пока человек пользуется приложением, его больше не выкинет на вход.
      const fresh_token = (u.exp && u.exp - Date.now() < 7 * 864e5) ? signToken({ uid: u.uid, role: u.role, driverId: u.driverId || "", name: u.name, city: u.city || "", cities: u.cities || [], pa: u.pa || 0, exp: Date.now() + 30 * 864e5 }) : null;
      return res.status(200).json({ data: out, ...(proto2 ? { meta, delta: !!since } : {}), ...(fresh_token ? { fresh_token } : {}) });
    }
    await touchP;
    // 🧾 История действий в «Долгах»: админ/просмотр — всё (просмотр с городами — свои города),
    // менеджер — свои города, торгпред — только по своим (и открытым ему) клиентам.
    if (op === "activity") {
      const customDebts = u.role === "custom" && (u.access.debts || u.access.clients);
      if (!["director", "viewer", "citymanager", "rep"].includes(u.role) && !customDebts) return res.status(403).json({ error: "Нет доступа" });
      // day = "YYYY-MM-DD" — все действия за этот день (по времени Астаны, UTC+5); без дня — последние
      const day = /^\d{4}-\d{2}-\d{2}$/.test(String((req.body || {}).day || "")) ? req.body.day : "";
      // 1000 — потолок одного запроса Supabase; торгпред/менеджер потом видят только своё, поэтому берём с запасом
      let q = "select=data&data->>table=eq.activity&order=id.desc&limit=1000";
      if (day) {
        const a = new Date(day + "T00:00:00+05:00"), b = new Date(a.getTime() + 864e5);
        q = `select=data&data->>table=eq.activity&data->>at=gte.${encodeURIComponent(a.toISOString())}&data->>at=lt.${encodeURIComponent(b.toISOString())}&order=id.desc&limit=1000`;
      }
      let rows = [];
      try { rows = (await dbSelect("changes", q)).map(r => r.data); } catch { return res.status(200).json({ rows: [] }); }
      const myC = (u.cities && u.cities.length) ? u.cities : null;
      if (u.role === "citymanager" || ((u.role === "viewer" || u.role === "custom") && myC)) { const cs = myC || [u.city || "astana"]; rows = rows.filter(r => cs.includes(r.city || "astana")); }
      if (u.role === "rep") { const ids = new Set((await repVisibleClients(u)).map(c => c.id)); rows = rows.filter(r => r.clientId && ids.has(r.clientId)); }
      return res.status(200).json({ rows: day ? rows : rows.slice(0, 300) });
    }
    // Все траты из касс → «Расходы» (cbx_<запись кассы>): дописать недостающие копии (и старые траты до 17.11), поправить
    // разошедшиеся, убрать копии удалённых/ставших «приходом». Пишет только разницу. Вызывается при открытии «Расходов» директором.
    if (op === "cashExpenseSync") {
      if (u.role !== "director") return res.status(403).json({ error: "Только для администратора" });
      const [cb, ex, users] = await Promise.all([dbList("cashbox"), dbList("expenses"), dbList("users")]);
      const nameOf = new Map(users.map(x => [x.id, x.name]));
      const legacyOwner = (users.filter(x => x.role === "director").sort((a, b) => String(a.id).localeCompare(String(b.id)))[0] || {}).id; // как в «Кассе»: записи без владельца — у основателя
      const have = new Map(ex.filter(e => String(e.id).startsWith("cbx_")).map(e => [e.id, e]));
      const want = new Map();
      cb.forEach(r => { const row = cashExpenseRow(u, r, nameOf.get(r.userId || legacyOwner) || "", r.expCity || r.city || "astana"); if (row) want.set(row.id, row); });
      const same = (a, b) => ["date", "category", "amount", "note", "city"].every(k => String(a[k] ?? "") === String(b[k] ?? ""));
      const put = [...want.values()].filter(r => !have.has(r.id) || !same(have.get(r.id), r));
      const drop = [...have.keys()].filter(id => !want.has(id));
      for (let i = 0; i < put.length; i += 20) await Promise.all(put.slice(i, i + 20).map(r => dbUpsert("expenses", r))); // пачками по 20
      await Promise.all(drop.map(id => dbDelete("expenses", id)));
      return res.status(200).json({ ok: true, added: put.filter(r => !have.has(r.id)).length, updated: put.filter(r => have.has(r.id)).length, removed: drop.length });
    }
    // Журнал изменений и резервные копии — только администратор
    if (op === "changes" || op === "restoreChange" || op === "backupNow" || op === "backupList" || op === "backupGet") {
      if (u.role !== "director") return res.status(403).json({ error: "Только для администратора" });
      if (op === "changes") {
        // история «Долгов» (table:"activity") — отдельно и её много (храним год), поэтому берём только нужное, а не всю таблицу
        let all = []; try { all = (await dbSelect("changes", "select=data&data->>table=neq.activity&order=id.desc&limit=400")).map(r => r.data); } catch { return res.status(200).json({ rows: [], needTable: "changes" }); }
        const rows = all.sort((a, b) => String(b.at).localeCompare(String(a.at))).slice(0, 200);
        // саму запись наружу не отдаём (там могут быть хэши паролей) — только пометку, что откат возможен
        return res.status(200).json({ rows: rows.map(({ data, ...r }) => ({ ...r, canRestore: !!data })) });
      }
      if (op === "restoreChange") {
        const ch = await dbGet("changes", id);
        if (!ch || !ch.data) return res.status(400).json({ error: "Эту запись восстановить нельзя" });
        const exists = await dbGet(ch.table, ch.data.id);
        if (exists) return res.status(400).json({ error: "Такая запись уже есть — восстанавливать не нужно" });
        // Принятую поставку возвращаем вместе с приходом/списанием/расходом (при удалении они убираются) — тем же днём приёмки
        const rec = ch.table === "trucks" ? await syncTruckStock(u, null, ch.data, { restoring: true }) : ch.data;
        await dbUpsert(ch.table, rec);
        if (ch.table === "cashbox") await syncCashExpense(u, rec, rec.expCity || rec.city || "astana"); // вернуть и копию траты в «Расходы»
        if (ch.table === "payments" && rec.ret) await syncReturnStock(rec); // возврат муки — вернуть и приход мешков на склад
        await logChange(u, "restore", ch.table, rec);
        return res.status(200).json({ ok: true, table: ch.table, title: ch.title });
      }
      if (op === "backupNow") return res.status(200).json({ backup: await makeSnapshot(u.name) });
      if (op === "backupList") {
        let all = []; try { all = await dbList("backups"); } catch { return res.status(200).json({ rows: [], needTable: "backups" }); }
        const rows = all.sort((a, b) => String(b.at).localeCompare(String(a.at)));
        return res.status(200).json({ rows: rows.map(({ data, ...r }) => r) }); // без содержимого — только список
      }
      if (op === "backupGet") {
        const b = await dbGet("backups", id);
        if (!b) return res.status(404).json({ error: "Копия не найдена" });
        const data = { ...b.data, users: (b.data.users || []).map(({ passhash, ...r }) => r) }; // пароли не выгружаем
        return res.status(200).json({ backup: { id: b.id, at: b.at, by: b.by, counts: b.counts, data } });
      }
    }
    // Подпись клиентской заказ-ссылки (только администратор)
    if (op === "orderLink") {
      if (u.role !== "director") return res.status(403).json({ error: "Только для администратора" });
      const cid = (req.body || {}).clientId;
      if (!cid) return res.status(400).json({ error: "Нет клиента" });
      return res.status(200).json({ sig: orderLinkSig(cid) });
    }
    // 🤖 ИИ-помощник: свободный текст → распознанное действие (только администратор). Выполняет клиент через обычный upsert.
    if (op === "assistant") {
      if (u.role !== "director") return res.status(403).json({ error: "Помощник доступен только администратору" });
      return res.status(200).json(await runAssistant((req.body || {}).message, (req.body || {}).debug));
    }
    // 🧪 Разбор лабораторного анализа муки (только администратор). Живёт здесь, а не отдельной
    // функцией, чтобы не упереться в лимит serverless-функций Vercel (12 на Hobby).
    if (op === "parseAnalysis") {
      if (u.role !== "director") return res.status(403).json({ error: "Только для администратора" });
      const key = process.env.ANTHROPIC_API_KEY;
      if (!key) return res.status(500).json({ error: "ANTHROPIC_API_KEY не настроен на сервере" });
      const text = (req.body || {}).text;
      if (!text || !String(text).trim()) return res.status(400).json({ error: "Пустой текст анализа" });
      const today = (req.body || {}).today || "";
      const prompt = `Ты — лаборант мукомольного производства в Казахстане. Извлеки показатели анализа муки из текста/протокола и верни ТОЛЬКО JSON-объект без markdown.
Сегодня ${today}.
Текст анализа: "${text}"
Поля (если показателя в тексте нет — верни пустую строку "", НЕ выдумывай значения):
- brand: марка/бренд муки. Обычно «ДАРАД» или «ДАЛА НАН». Если написано иначе — верни как в тексте.
- grade: сорт. Обычно «Высший сорт» или «Первый сорт». «в/с», «высш» = «Высший сорт»; «1 с», «первый» = «Первый сорт».
- prod_date: дата производства в формате YYYY-MM-DD (переведи из дд.мм.гггг). Если не указана — пусто.
- moisture: влажность, % — только число (например «14.2»). Запятую замени на точку.
- whiteness: белизна — только число (условные единицы прибора).
- gluten: массовая доля сырой клейковины, % — только число.
- idk_group: группа ИДК (например «I», «II», «III» — римскими). «2 группа» → «II».
- idk: показатель ИДК, ед. прибора — только число (например «75»).
- falling_number: число падения (ЧП), секунд — только число (например «320»).
- extra: доп. показатель — любой дополнительный показатель с названием и значением, как в тексте (например «зольность 0.55%»). Если нет — пусто.
Верни строго JSON: {"brand":"","grade":"","prod_date":"","moisture":"","whiteness":"","gluten":"","idk_group":"","idk":"","falling_number":"","extra":""}
Только JSON.`;
      // Haiku; если ответ не объект анализа — повтор на Sonnet
      const out = await claudeJson(key, prompt, { max_tokens: 2000, check: o => o && typeof o === "object" && !Array.isArray(o) && "moisture" in o });
      if (out.error) return res.status(502).json({ error: out.error }); // 502, а не код Anthropic: их 401 приложение приняло бы за «войдите заново»
      return res.status(200).json({ raw: out.raw });
    }
    // 📒 Оборотно-сальдовая ведомость (фото/PDF из 1С) → долг каждого клиента на начало и конец периода.
    // Здесь только разбор: сохраняет браузер обычными записями-сверками (upsert с проверкой роли).
    // Админ и менеджер города. Живёт в data.js — лимит 12 функций Vercel.
    if (op === "parseOsv") {
      if (u.role !== "director" && u.role !== "citymanager") return res.status(403).json({ error: "Только для администратора и менеджера города" });
      const key = process.env.ANTHROPIC_API_KEY;
      if (!key) return res.status(500).json({ error: "ANTHROPIC_API_KEY не настроен на сервере" });
      const { files = [], clients: cl = [] } = req.body || {};
      const MEDIA = ["image/jpeg", "image/png", "image/webp", "application/pdf"];
      // Excel/CSV браузер присылает уже текстом таблицы (type "text/plain", text) — цифры из ячеек как есть
      const docs = (Array.isArray(files) ? files : []).filter(f => f && ((MEDIA.includes(f.type) && typeof f.data === "string" && f.data.length > 100) || (f.type === "text/plain" && typeof f.text === "string" && f.text.trim()))).slice(0, 8);
      if (!docs.length) return res.status(400).json({ error: "Прикрепи Excel, PDF или фото ведомости" });
      if (docs.reduce((s, f) => s + (f.text || "").length, 0) > 300000) return res.status(413).json({ error: "Таблица слишком большая — оставь в файле только ведомость по покупателям." });
      const list = (Array.isArray(cl) ? cl : []).slice(0, 2000).map(c => `${String(c.id || "").slice(0, 40)} | ${String(c.name || "").slice(0, 80)}${c.org_name ? ` | ${String(c.org_name).slice(0, 120)}` : ""}${c.bin ? ` | БИН ${String(c.bin).slice(0, 12)}` : ""}`).join("\n");
      const prompt = `Ты бухгалтер оптовой компании (мука) в Казахстане. Во вложении (фото, PDF или таблица из Excel) — оборотно-сальдовая ведомость (ОСВ) из 1С по расчётам с покупателями (обычно счёт 1210, бывает и 3510 — авансы полученные). Колонки: Контрагент; Сальдо на начало периода (Дебет, Кредит); Обороты за период (Дебет, Кредит); Сальдо на конец периода (Дебет, Кредит). Фото/страниц может быть несколько — это одна ведомость, собери строки со всех.

Задача:
1. Найди период ведомости («Период: 01.09.2026 - 30.09.2026», «за сентябрь 2026 г.» и т.п.) → from и to в формате YYYY-MM-DD. Не видно — пустые строки "".
2. Выпиши КАЖДОГО контрагента. Строки итогов («Итого», «Всего», «Оборот»), заголовки счетов и групп НЕ включай. Если под контрагентом идёт разбивка (договоры, документы расчётов) — бери ТОЛЬКО строку самого контрагента, строки договоров и документов не выписывай, иначе суммы задвоятся. Один и тот же контрагент на разных счетах (например 1210 и 3510) — выпиши по строке на каждый счёт.
3. Числа: пробел или точка — разделитель тысяч, запятая — копейки. Пустая клетка = 0. Пиши числа без пробелов, копейки через точку. Цифры переписывай очень внимательно, ничего не округляй и не придумывай.
4. Сопоставь контрагента с клиентом из нашего списка (id | короткое название | юр. название | БИН): по юр. названию (ИП Фамилия, ТОО «Название»), БИН, похожему написанию, кириллица/латиница. Уверен — верни его id. Не уверен или нет в списке — "".
5. Итоговую строку ведомости («Итого») верни отдельно в total. Нет её — [].

Наш список клиентов:
${list || "(пусто)"}

Верни ТОЛЬКО JSON без markdown. Строки — компактными массивами:
{"from":"YYYY-MM-DD","to":"YYYY-MM-DD","rows":[["Контрагент как в ведомости","id или пусто",нач_дебет,нач_кредит,оборот_дебет,оборот_кредит,кон_дебет,кон_кредит,"счёт"]],"total":[нач_дебет,нач_кредит,оборот_дебет,оборот_кредит,кон_дебет,кон_кредит]}`;
      const content = [...docs.map(f => f.type === "text/plain"
        ? { type: "text", text: `Ведомость из Excel: таблица, колонки разделены «|», в каждой строке одинаковое число колонок, пустая ячейка — пусто между чертами; числа без форматирования. Сопоставляй каждое число с заголовком своей колонки по её номеру:\n${f.text}` }
        : f.type === "application/pdf"
        ? { type: "document", source: { type: "base64", media_type: "application/pdf", data: f.data } }
        : { type: "image", source: { type: "base64", media_type: f.type, data: f.data } }), { type: "text", text: prompt }];
      const r = await fetch("https://api.anthropic.com/v1/messages", {
        method: "POST",
        headers: { "content-type": "application/json", "x-api-key": key, "anthropic-version": "2023-06-01" },
        body: JSON.stringify({ model: "claude-sonnet-5", max_tokens: 16000, messages: [{ role: "user", content }] }),
      });
      const adata = await r.json().catch(() => ({}));
      if (!r.ok) return res.status(502).json({ error: adata?.error?.message || "Ошибка Anthropic API" }); // не их код: 401 Anthropic приложение приняло бы за «войдите заново»
      let raw = (adata.content || []).map(b => b.text || "").join("").replace(/```json|```/g, "").trim();
      const truncated = adata.stop_reason === "max_tokens";
      const a = raw.indexOf("{"), b = raw.lastIndexOf("}");
      if (a >= 0) raw = raw.slice(a, !truncated && b > a ? b + 1 : undefined);
      let out;
      try { out = JSON.parse(raw); } catch {
        // Ответ оборвался на середине (длинная ведомость) — отрезаем по последней целой строке и закрываем скобки
        const k = truncated ? raw.lastIndexOf("],") : -1;
        out = null;
        for (const tail of ["]}", "}"]) { if (out || k < 0) break; try { out = JSON.parse(raw.slice(0, k + 1) + tail); } catch {} } // "}" — оборвалось уже в «Итого»
        if (!out) return res.status(422).json({ error: "Не получилось прочитать ведомость. Сфотографируй ровнее и крупнее (или загрузи PDF) и попробуй ещё раз." });
      }
      if (!out || !Array.isArray(out.rows)) return res.status(422).json({ error: "В файле не нашёл строк ведомости." });
      return res.status(200).json({ from: out.from || "", to: out.to || "", rows: out.rows, total: Array.isArray(out.total) ? out.total : [], truncated });
    }
    if (op === "list") return res.status(200).json({ rows: await listFor(u, table) });
    if (op === "upsert") {
      await upsertFor(u, table, item);
      // админ сменил пароль себе: на остальных устройствах вход закрыт, а здесь — сразу новый, чтобы не выкинуло
      if (table === "users" && item.id === u.uid && item.passhash) {
        const now = await dbGet("users", u.uid);
        if (now) return res.status(200).json({ ok: true, fresh_token: signToken({ uid: u.uid, role: u.role, driverId: u.driverId || "", name: u.name, city: u.city || "", cities: u.cities || [], pa: now.pass_at || 0, exp: Date.now() + 30 * 864e5 }) });
      }
      return res.status(200).json({ ok: true });
    }
    if (op === "delete") { await deleteFor(u, table, id); return res.status(200).json({ ok: true }); }
    return res.status(400).json({ error: "Неизвестная операция" });
  } catch (e) {
    return res.status(400).json({ error: String(e.message || e) });
  }
}

// 👀 Видимость клиентов для торгпреда. Всегда — свои (ownerId = он). Дополнительно — группы,
// которые ему открыл админ (u.seeGroups: "_main" = «Наши клиенты» без владельца, или id другого
// торгпреда), но ТОЛЬКО в городах торгпреда. Видимых клиентов он видит полностью (цены, долги)
// и может вести по ним заявки/оплаты; править/удалять карточку — только свою.
const repCities = u => (u.cities && u.cities.length) ? u.cities : [u.city || "astana"];
// «Свой» клиент торгпреда: в его группе (ownerId) ИЛИ он торгпред этого клиента (rep_uid — кто добавил/ведёт;
// сохраняется, даже если админ перенёс клиента в другую группу, например в B2B «Наши клиенты»).
const repOwns = (u, c) => !!c && (c.ownerId === u.uid || c.rep_uid === u.uid);
async function repVisibleClients(u) {
  const sg = u.seeGroups || [];
  if (!sg.length) {
    const [a, b] = await Promise.all([dbFindBy("clients", "ownerId", u.uid), dbFindBy("clients", "rep_uid", u.uid)]);
    const m = new Map(); for (const c of [...a, ...b]) if (c && c.id) m.set(c.id, c);
    return [...m.values()];
  }
  const [all, users] = await Promise.all([dbList("clients"), dbList("users")]);
  const repIds = new Set(users.filter(x => x.role === "rep").map(x => x.id));
  const myC = repCities(u);
  return all.filter(c => repOwns(u, c) || (myC.includes(c.city || "astana") &&
    (c.ownerId ? (repIds.has(c.ownerId) && sg.includes(c.ownerId)) : sg.includes("_main"))));
}
// Клиента переносят из группы торгпреда в другую — запоминаем этого торгпреда (rep_uid), чтобы он и дальше вёл
// своего клиента. Так 16.10 Emran потерял права на 4 своих клиентов, которых перенесли в «Наши» (B2B).
async function keepRepOnMove(existing, item) {
  if (!existing || item.rep_uid || !existing.ownerId || existing.rep_uid || item.ownerId === existing.ownerId) return item;
  const prev = await dbGet("users", existing.ownerId).catch(() => null);
  return prev && prev.role === "rep" ? { ...item, rep_uid: existing.ownerId } : item;
}
async function repSeesClient(u, cli) {
  if (!cli) return false;
  if (repOwns(u, cli)) return true;
  const sg = u.seeGroups || [];
  if (!sg.length || !repCities(u).includes(cli.city || "astana")) return false;
  if (!cli.ownerId) return sg.includes("_main");
  if (!sg.includes(cli.ownerId)) return false;
  const owner = await dbGet("users", cli.ownerId);
  return !!owner && owner.role === "rep";
}

// 🧩 «Свой набор разделов» (роль custom, владелец 20.12.2026): админ отмечает пользователю разделы — «смотреть» или «править».
// Читает он только таблицы отмеченных разделов (как «Директор»-просмотр, в своих городах; без городов — все). Править —
// только таблицы разделов с «править», дальше по правилам менеджера города (его города; без городов — все). Пользователей,
// города, ревизию, журнал входов и модуль КГД этой ролью не открыть. Касса и CRM — только свои.
const CUSTOM_READ = {
  today: ["orders", "clients", "drivers", "stock", "payments"], calendar: ["orders", "clients", "drivers", "stock", "payments"],
  stock: ["stock", "orders", "trucks", "expenses", "clients"], supply: ["trucks", "orders", "stock"],
  clients: ["clients", "orders", "payments"], debts: ["orders", "clients", "payments"],
  reports: ["orders", "drivers", "stock", "expenses", "payments", "clients"], invoice: ["clients", "orders"],
  contracts: ["clients"], reactivate: ["clients", "orders"], drivers: ["drivers", "orders", "expenses"],
  expenses: ["expenses"], cashbox: ["cashbox"], lab: ["lab"], karaganda: ["orders", "clients"], crm: ["crm", "clients"],
};
const CUSTOM_WRITE = {
  today: ["orders"], calendar: ["orders"], stock: ["stock"], supply: ["trucks"], clients: ["clients", "payments"],
  debts: ["payments"], drivers: ["drivers"], expenses: ["expenses"], cashbox: ["cashbox"], lab: ["lab"], karaganda: ["orders"], crm: ["crm"],
};
const CUSTOM_ONLY_EDIT = new Set(["cashbox", "crm"]); // своя касса / своя CRM — «смотреть» у них не бывает
// Права из карточки: только известные разделы; «править» — только там, где правка есть
function cleanAccess(a) {
  const out = {};
  if (!a || typeof a !== "object") return out;
  for (const [t, m] of Object.entries(a)) {
    if (!CUSTOM_READ[t]) continue;
    if (m === "edit" && CUSTOM_WRITE[t]) out[t] = "edit";
    else if ((m === "view" || m === "edit") && !CUSTOM_ONLY_EDIT.has(t)) out[t] = "view";
  }
  return out;
}
const customEdit = (u, t) => (u.access || {})[t] === "edit";
function customWriteOk(u, table, id) {
  const acc = u.access || {};
  if (table === "notes") { // заметки по городу: общие и задания бригадиру — «Сегодня»/«Календарь», адрес склада — «Склад», праздники — «Зарплата»
    const s = String(id || "");
    if (/^(shared|brigadir)_/.test(s)) return customEdit(u, "today") || customEdit(u, "calendar");
    if (/^warehouse(_|$)/.test(s)) return customEdit(u, "stock");
    if (/^ratedays_/.test(s)) return customEdit(u, "drivers");
    return false;
  }
  return Object.keys(acc).some(t => acc[t] === "edit" && (CUSTOM_WRITE[t] || []).includes(table));
}
// Правка идёт по правилам менеджера города: его города, а без городов — все города (из справочника)
async function customAsManager(u) {
  let cities = (u.cities && u.cities.length) ? u.cities : null;
  if (!cities) { const cdoc = await dbGet("notes", "cities").catch(() => null); cities = [...new Set(["astana", ...(((cdoc && cdoc.items) || []).map(c => c.id).filter(Boolean))])]; }
  return { ...u, role: "citymanager", cities, customRole: true };
}

async function listFor(u, table) {
  if (u.role === "custom") {
    const acc = u.access || {};
    const need = new Set(["notes", "users"]); // справочник городов/адрес склада и своя карточка — нужны всегда
    for (const t of Object.keys(acc)) (CUSTOM_READ[t] || []).forEach(x => need.add(x));
    if (!need.has(table)) return [];
    if (table === "users") return (await dbList("users")).map(x => x.id === u.uid ? (({ passhash, ...r }) => r)(x)
      : { id: x.id, name: x.name, role: x.role, group_name: x.group_name || "", driverId: x.driverId || "", _v: x._v }); // чужие — только имя/роль (без паролей, городов, касс)
    if (table === "crm") return (await dbList("crm")).filter(x => x.ownerId === u.uid); // своя CRM
    if (table === "cashbox") return (await dbList("cashbox")).filter(x => x.userId === u.uid); // своя касса
    const rows = await listFor({ ...u, role: "viewer" }, table); // остальное — как у «Директора»-просмотра, с его городами
    // водители нужны «Календарю»/«Отчётам» по именам — ставки зарплаты только тому, у кого раздел «Зарплата»
    if (table === "drivers" && !acc.drivers) return rows.map(({ rate_per_kg, load_rate_per_kg, base_salary, base_included_t, tier1_to_t, tier1_rate, tier2_rate, ...d }) => d);
    return rows;
  }
  if (u.role === "director") {
    if (table === "users") return (await dbList("users")).map(({ passhash, ...rest }) => rest); // не отдаём хэши в браузер
    if (table === "logins") return (await dbSelect("logins", "select=data&order=id.desc&limit=200")).map(r => r.data); // только последние 200 (по id ≈ по времени) — не тянем весь журнал
    return await dbList(table);
  }
  if (u.role === "kgdmanager") {
    // Младший менеджер Караганда: справочник клиентов + СВОЯ история документов
    if (table === "kgd_clients") return await dbList(table);
    if (table === "kgd_docs") return await dbFindBy("kgd_docs", "byId", u.uid); // фильтр на сервере БД
    return [];
  }
  if (u.role === "kgdsenior") {
    // Старший менеджер Караганда: справочник + история ВСЕХ менеджеров
    if (table === "kgd_clients" || table === "kgd_docs") return await dbList(table);
    return [];
  }
  if (u.role === "viewer") {
    // Директор-просмотрщик: видит все данные, но НЕ пароли, НЕ журнал входов и НЕ личную CRM админа.
    // Если ему назначили города (u.cities) — видит только их; пусто = все города (как раньше).
    if (table === "logins" || table === "crm") return [];
    if (table === "users") return (await dbList("users")).map(({ passhash, ...rest }) => rest); // без хэшей — нужно для названий групп клиентов
    const rows = await dbList(table);
    const myC = (u.cities && u.cities.length) ? u.cities : null;
    if (!myC || ["notes", "kgd_clients", "kgd_docs", "cashbox"].includes(table)) return rows; // общие/кассу не режем (кассу фильтрует сам экран по городу)
    const inC = c => myC.includes(c || "astana");
    if (table === "clients") return rows.filter(c => inC(c.city));
    if (table === "drivers") return rows.filter(d => inC(d.city));
    if (table === "expenses") return rows.filter(x => inC(x.city));
    if (table === "trucks") return rows.filter(t => inC(t.city));
    if (table === "stock") return rows.filter(s => inC(s.city));
    if (table === "lab") return rows.filter(x => !x.city || inC(x.city));
    if (table === "orders") { const cmap = new Map((await dbList("clients")).map(c => [c.id, c])); return rows.filter(o => inC(o.city || (cmap.get(o.clientId) || {}).city)); }
    if (table === "payments") { const ids = new Set((await dbList("clients")).filter(c => inC(c.city)).map(c => c.id)); return rows.filter(p => ids.has(p.clientId)); }
    return rows;
  }
  if (u.role === "accountant") {
    // + payments (только чтение): нужно для точного долга клиента в календаре/долгах (иначе долг завышен).
    // Если назначили города (u.cities) — только они; пусто = все (как раньше).
    if (!["orders", "clients", "drivers", "payments"].includes(table)) return [];
    const rows = await dbList(table);
    const myC = (u.cities && u.cities.length) ? u.cities : null;
    if (!myC) return rows;
    const inC = c => myC.includes(c || "astana");
    if (table === "clients") return rows.filter(c => inC(c.city));
    if (table === "drivers") return rows.filter(d => inC(d.city));
    if (table === "orders") { const cmap = new Map((await dbList("clients")).map(c => [c.id, c])); return rows.filter(o => inC(o.city || (cmap.get(o.clientId) || {}).city)); }
    if (table === "payments") { const ids = new Set((await dbList("clients")).filter(c => inC(c.city)).map(c => c.id)); return rows.filter(p => ids.has(p.clientId)); }
    return rows;
  }
  if (u.role === "citymanager") {
    // 🏙 Менеджер города: как директор, но ТОЛЬКО по своим городам (u.cities — из свежей карточки).
    const myCities = (u.cities && u.cities.length) ? u.cities : [u.city || "astana"];
    const inCity = x => myCities.includes((x && x.city) || "astana");
    if (table === "clients") return (await dbList("clients")).filter(inCity);
    if (table === "drivers") return (await dbList("drivers")).filter(inCity);
    if (table === "expenses") return (await dbList("expenses")).filter(inCity);
    if (table === "trucks") return (await dbList("trucks")).filter(inCity); // входящие поставки своих городов
    if (table === "stock") return (await dbList("stock")).filter(inCity);
    if (table === "lab") return (await dbList("lab")).filter(x => !x.city || inCity(x)); // анализы своих городов (старые без города — общие)
    if (table === "crm") return (await dbList("crm")).filter(x => x.ownerId === u.uid); // своя личная CRM (у каждого своя)
    if (table === "orders") {
      const [all, clis] = await Promise.all([dbList("orders"), dbList("clients")]);
      const cmap = new Map(clis.map(c => [c.id, c]));
      const oCity = o => o.city || (cmap.get(o.clientId) || {}).city || "astana";
      return all.filter(o => myCities.includes(oCity(o)));
    }
    if (table === "payments") {
      const [pays, clis] = await Promise.all([dbList("payments"), dbList("clients")]);
      const myIds = new Set(clis.filter(inCity).map(c => c.id));
      return pays.filter(p => myIds.has(p.clientId));
    }
    if (table === "notes") return await dbList("notes"); // справочник городов + адрес склада (не секретно)
    if (table === "users") {
      // Свои подчинённые: торгпреды его городов + водители/бригадиры, привязанные к водителям его городов. И сам.
      const [all, drv] = await Promise.all([dbList("users"), dbList("drivers")]);
      const myDrvIds = new Set(drv.filter(inCity).map(d => d.id));
      const repMine = x => x.role === "rep" && ((x.cities && x.cities.length) ? x.cities.some(c => myCities.includes(c)) : myCities.includes(x.city || "astana"));
      const drvMine = x => (x.role === "driver" || x.role === "brigadir") && myDrvIds.has(x.driverId);
      return all.filter(x => x.id === u.uid || repMine(x) || drvMine(x)).map(({ passhash, ...r }) => r);
    }
    if (table === "cashbox") return (await dbList("cashbox")).filter(x => x.userId && (x.userId === u.uid || inCity(x))); // своя касса + кассы подчинённых своих городов (старые без владельца не показываем)
    return []; // logins/crm/lab/kgd — не отдаём
  }
  if (u.role === "driver") {
    // Заявки водителя: где он развозит (driverId) ИЛИ грузит самовывоз (loaderId) — фильтром на сервере БД.
    // Раньше брали только driverId → самовывозы, которые он грузил, не приходили (и не попадали в его тоннаж).
    const myOrders = async () => {
      const [a, b] = await Promise.all([
        dbFindBy("orders", "driverId", u.driverId),
        u.driverId ? dbFindBy("orders", "loaderId", u.driverId) : Promise.resolve([]),
      ]);
      const m = new Map();
      for (const o of [...a, ...b]) if (o && o.id) m.set(o.id, o);
      return [...m.values()];
    };
    if (table === "orders") return await myOrders();
    if (table === "drivers") { const d = await dbGet("drivers", u.driverId); return d ? [d] : []; }
    if (table === "clients") {
      const ids = new Set((await myOrders()).map(o => o.clientId).filter(Boolean));
      if (!ids.size) return [];
      // клиенты его доставок — точечно по id (обычно их немного)
      const list = await Promise.all([...ids].map(cid => dbGet("clients", cid).catch(() => null)));
      return list.filter(Boolean);
    }
    return [];
  }
  if (u.role === "brigadir") {
    // Бригадир: заявки всей бригады (он + младшие водители с foremanId === его driverId)
    if (!["orders", "drivers", "clients", "notes"].includes(table)) return [];
    const allDrivers = await dbList("drivers");
    const brigade = new Set([u.driverId, ...allDrivers.filter(d => d.foremanId === u.driverId).map(d => d.id)]);
    if (table === "drivers") return allDrivers.filter(d => brigade.has(d.id)).map(d => d.id === u.driverId ? d : (({ rate_per_kg, load_rate_per_kg, base_salary, base_included_t, tier1_to_t, tier1_rate, tier2_rate, ...rest }) => rest)(d)); // свою зарплату бригадир видит, у младших — скрыто
    if (table === "notes") return (await dbList("notes")).filter(n => /^(warehouse|brigadir|ratedays)(_|$)/.test(String(n.id))); // адрес склада + задания бригадиру + праздничные дни (для «Моя ЗП»)
    // Заявки бригады: развоз (driverId ∈ бригада) + самовывоз, который грузил кто-то из бригады (loaderId ∈ бригада,
    // у самовывоза driverId пустой). Иначе бригадир не видит свою погрузку самовывоза в «Моя ЗП».
    const myOrders = (await dbList("orders")).filter(o => brigade.has(o.driverId) || (o.pickup && brigade.has(o.loaderId)));
    if (table === "orders") return myOrders;
    if (table === "clients") {
      const ids = new Set(myOrders.map(o => o.clientId).filter(Boolean));
      if (!ids.size) return [];
      const list = await Promise.all([...ids].map(cid => dbGet("clients", cid).catch(() => null)));
      return list.filter(Boolean);
    }
    return [];
  }
  if (u.role === "rep") {
    // Торговый представитель: СВОИ клиенты (по ownerId), свои оплаты, общий склад (без цен закупа),
    // водители (без ставок). ВСЕ заявки видит как расписание (куда/кого/что/адрес/2ГИС/водитель),
    // но чужие — ТОЛЬКО ДЛЯ ЧТЕНИЯ и БЕЗ цен. Нужно, чтобы он видел маршруты и не уводил водителя.
    if (!["clients", "orders", "stock", "drivers", "payments", "notes", "users", "cashbox", "lab"].includes(table)) return [];
    if (table === "lab") { // анализы муки — только своих городов (старые без города — Астана), только просмотр
      const myC = (u.cities && u.cities.length) ? u.cities : [u.city || "astana"];
      return (await dbList("lab")).filter(x => myC.includes((x && x.city) || "astana"));
    }
    if (table === "users") { // своя карточка (город, касса) + имена торгпредов, чьих клиентов ему открыли (для названий групп)
      const sg = u.seeGroups || [];
      return (await dbList("users")).filter(x => x.id === u.uid || (x.role === "rep" && sg.includes(x.id)))
        .map(x => x.id === u.uid ? (({ passhash, ...r }) => r)(x) : { id: x.id, name: x.name, role: x.role, group_name: x.group_name || "", _v: x._v }); // _v — для частичного обновления
    }
    if (table === "cashbox") return (await dbList("cashbox")).filter(x => x.userId === u.uid); // только СВОЯ касса
    if (table === "stock") { // склад ТОЛЬКО своего города (не видит Караганду/другие) и без закупочных цен
      const myC = (u.cities && u.cities.length) ? u.cities : [u.city || "astana"];
      return (await dbList("stock")).filter(s => myC.includes((s && s.city) || "astana")).map(({ price_per_kg, ...s }) => s);
    }
    if (table === "drivers") return (await dbList("drivers")).map(({ rate_per_kg, load_rate_per_kg, ...d }) => d); // без ставок
    if (table === "notes") return (await dbList("notes")).filter(n => n.id === "warehouse" || n.id === "clientgroups"); // адрес склада для маршрута + название группы «Наши»
    const myClients = await repVisibleClients(u); // свои + открытые ему группы (в его городах)
    const myIds = new Set(myClients.map(c => c.id));
    if (table === "clients") return myClients; // чужие (не открытые) карточки — контакты/цены/реквизиты — не отдаём
    if (table === "orders") {
      const [all, allCli] = await Promise.all([dbList("orders"), dbList("clients")]);
      const cliMap = new Map(allCli.map(c => [c.id, c]));
      // Свои = заявки своих клиентов + собственные пробники проспектам (без карточки клиента, но с его авторством)
      const isMine = o => myIds.has(o.clientId) || (!o.clientId && o.created_by === u.uid);
      // Свои — как есть (с ценами, редактируемые). Чужие (не карагандинские) — для чтения, БЕЗ цен
      // (price=0, foreign:true), с адресом/2ГИС/координатами/временем работы из карточки клиента,
      // но БЕЗ контактов, цен и реквизитов. Так торгпред видит весь маршрут, но чужого не трогает и цен не знает.
      return all.filter(o => isMine(o) || !o.fromKaraganda).map(o => {
        if (isMine(o)) return o;
        const cl = cliMap.get(o.clientId);
        // 📍 Если заявка на доп. точку доставки клиента — адрес/2ГИС/время берём от этой точки
        const pt = o.pointId && cl && (cl.points || []).find(p => p.id === o.pointId);
        const c = pt ? { address: pt.address, gis_link: pt.gis_link, coords: pt.coords, access_note: pt.access_note, work_hours: pt.work_hours || cl.work_hours } : cl;
        const { price_per_kg, ...rest } = o;
        return {
          ...rest, price_per_kg: 0, foreign: true,
          city: o.city || (cl && cl.city) || "astana", // клиента он не видит — город берём здесь, иначе бронь склада уедет «в Астану»
          address: o.address || (c && c.address) || "",
          gis_link: o.gis_link || (c && c.gis_link) || "",
          coords: o.coords || (c && c.coords) || null,
          access_note: o.access_note || (c && c.access_note) || "",
          work_hours: o.work_hours || (c && c.work_hours) || "",
        };
      });
    }
    if (table === "payments") return (await dbList("payments")).filter(p => myIds.has(p.clientId));
    return [];
  }
  return [];
}

// 🌾 Отруби — отдельный товар «ОТРУБИ», а не сорт Дарад/Дала Нан (владелец 04.12.2026). Любую запись с отрубями
// (старая версия приложения на телефоне, разбор ИИ) пишем с брендом «ОТРУБИ» и сортом «Отруби» — иначе остаток
// на складе разъедется по разным брендам.
const BRAN = "ОТРУБИ";
const branPos = p => p && typeof p === "object" && (/отруб/i.test(String(p.grade || "")) || /отруб/i.test(String(p.brand || ""))) ? { ...p, brand: BRAN, grade: "Отруби" } : p;
function fixBranItem(table, item) {
  if (table === "orders" || table === "stock") return branPos(item);
  if (table === "trucks" && Array.isArray(item.items)) return { ...item, items: item.items.map(branPos) };
  if (table === "clients" && Array.isArray(item.prices)) return { ...item, prices: item.prices.map(branPos) };
  return item;
}

// Касса, один раз заведённая человеку, правкой карточки не снимается (кнопки «закрыть кассу» в приложении нет)
const keepKassa = (ex, item) => ({ ...item, hasKassa: !!((ex && ex.hasKassa) || item.hasKassa) });

// Когда задан пароль: пришёл новый хэш (админ ввёл пароль в «Доступе») — сейчас, иначе прежняя отметка из базы (не из браузера)
const passAt = (ex, item) => (ex ? (item.passhash ? Date.now() : ex.pass_at) : undefined);

async function upsertFor(u, table, item) {
  if (!item || !item.id) throw new Error("Нет данных");
  item = fixBranItem(table, item);
  if (table === "payments") item = cleanReturn(item); // возврат муки: проверка и сумма = мешки × вес × цена
  // приход по возврату клиента (rtn_) пишет только сервер вместе с записью возврата — отдельно его не правим
  if (table === "stock" && String(item.id).startsWith("rtn_")) throw new Error("Это возврат муки от клиента — правится в карточке клиента");
  if (u.role === "custom") { // «Свой набор разделов»: только таблицы разделов с «править», дальше — как менеджер города
    if (!customWriteOk(u, table, item.id)) throw new Error("Нет прав на изменение в этом разделе");
    return upsertFor(await customAsManager(u), table, item);
  }
  if (u.role === "director") {
    const existing = await dbGet(table, item.id); // точечно по id, не грузим всю таблицу
    if (table === "users") item = { ...item, pass_at: passAt(existing, item) }; // новый пароль → старые входы закрываются
    if (table === "users" && !item.passhash) item = { ...item, passhash: existing?.passhash }; // без нового пароля — старый хэш
    // Форма «Доступа» присылает не все поля: остальное (касса hasKassa, last_seen…) берём из карточки. 30.12.2026: правка
    // пользователя стирала hasKassa — касса исчезала с экрана (Emran, Актау), хотя записи были целы.
    if (table === "users") item = keepKassa(existing, { ...(existing || {}), ...item });
    if (table === "users") item = item.role === "custom" ? { ...item, access: cleanAccess(item.access) } : { ...item, access: undefined }; // разделы — только у «Своего набора»
    // Авторство: проставляем «кто добавил» только на новой записи; у существующей сохраняем оригинального автора
    if (existing?.created_by_name) {
      item = { ...item, created_by: existing.created_by, created_by_name: existing.created_by_name, created_at: existing.created_at };
    } else if (!existing) {
      item = { ...item, created_by: u.uid, created_by_name: u.name, created_at: new Date().toISOString() };
    }
    // Поля водителя (отметка доставки и фото) защищаем от случайной потери при директорских записях.
    // Фото объединяем (не теряем, можно перенести на другую позицию), отметку доставки не сбрасываем.
    if (table === "orders" && existing) {
      const photos = [...new Set([...(Array.isArray(existing.photos) ? existing.photos : []), ...(Array.isArray(item.photos) ? item.photos : [])])];
      const photo_at = { ...(existing.photo_at || {}), ...(item.photo_at || {}) }; // время загрузки каждого документа
      item = { ...item, delivered_by_driver: !!existing.delivered_by_driver || !!item.delivered_by_driver, delivered_at: item.delivered_at || existing.delivered_at, photos, photo_at };
    }
    if (table === "clients") item = await keepRepOnMove(existing, item); // перенесли из группы торгпреда — он остаётся торгпредом клиента
    if (table === "trucks") item = await syncTruckStock(u, existing, item); // склад и расход по поставке — до записи фуры
    // возврат муки: мешки на склад ДО записи — сбой оставит лишние мешки (повтор с тем же id допишет), а не скидку по долгу без мешков
    if (table === "payments" && (item.ret || existing?.ret)) await syncReturnStock(item);
    const out = await dbUpsert(table, item);
    if (table === "orders") await syncOrderStock(existing, item); // движение склада всегда = заявке (пересчёт при правках)
    if (table === "cashbox") await syncCashExpense(u, item, item.expCity || item.city || "astana"); // трата из кассы → копия в «Расходы»
    if (table === "payments") await logPay(u, item, existing); // история «Долгов»
    if (table === "clients") await logClient(u, item, existing);
    if (LOGGED.has(table)) await logChange(u, existing ? "update" : "create", table, item);
    return out;
  }
  if (u.role === "citymanager") {
    // 🏙 Менеджер города правит ТОЛЬКО свои города (u.cities). Новым записям город проставляем/проверяем;
    // чужой город менять нельзя. Формирование поставок фур (межгородское, склад мельницы) — пока у владельца.
    const myCities = (u.cities && u.cities.length) ? u.cities : [u.city || "astana"];
    const inMy = c => myCities.includes(c || "astana");
    const guard = async (t) => { const ex = await dbGet(t, item.id); if (ex && !inMy(ex.city || "astana")) throw new Error("Это запись другого города"); return ex; };
    const cityFor = ex => ex ? (ex.city || myCities[0]) : (inMy(item.city) ? item.city : myCities[0]); // правка — сохраняем город записи; новая — выбранный (из его городов)
    if (table === "clients") { const ex = await guard("clients"); const rec = await keepRepOnMove(ex, { ...item, city: cityFor(ex) }); await dbUpsert("clients", rec); await logClient(u, rec, ex); return; }
    if (table === "drivers") { const ex = await guard("drivers"); return dbUpsert("drivers", { ...item, city: cityFor(ex) }); }
    if (table === "expenses") { const ex = await guard("expenses"); return dbUpsert("expenses", { ...item, city: cityFor(ex) }); }
    if (table === "stock") {
      // Списание на мельнице при приёмке фуры (tout_<фура>_<i>): разрешаем, если фура едет в его город — город движения (мельница) не меняем
      if (String(item.id).startsWith("tout_")) {
        const tid = String(item.id).slice(5).split("_")[0];
        const tr = await dbGet("trucks", tid);
        if (!tr || !inMy(tr.city || "astana")) throw new Error("Нет прав на это движение склада"); // фура должна ехать В ЕГО город
        // Источник (город списания) — только мельница или один из его же городов. Нельзя списывать с чужого склада.
        let srcMill = false;
        try { const cdoc = await dbGet("notes", "cities"); srcMill = (((cdoc && cdoc.items) || []).find(x => x.id === item.city) || {}).kind === "mill"; } catch {}
        if (!inMy(item.city || "astana") && !srcMill) throw new Error("Списывать можно только с мельницы или своего склада");
        return dbUpsert("stock", item);
      }
      const ex = await guard("stock"); return dbUpsert("stock", { ...item, city: cityFor(ex) });
    }
    // Поставка фур В СВОЙ город (склад мельницы списывается через tout_, см. выше). Межгородские перемещения между чужими складами — нет.
    if (table === "trucks") {
      const ex = await dbGet("trucks", item.id); if (ex && !inMy(ex.city || "astana")) throw new Error("Фура другого города");
      const toC = item.city || (ex && ex.city) || myCities[0]; if (!inMy(toC)) throw new Error("Поставка в чужой город");
      const rec = await syncTruckStock(u, ex, { ...item, city: toC }); // склад и расход по поставке — до записи фуры
      await dbUpsert("trucks", rec);
      await logChange(u, ex ? "update" : "create", "trucks", rec); // видно, кто из менеджеров принимал/правил
      return;
    }
    if (table === "lab") { const ex = await dbGet("lab", item.id); if (ex && ex.city && !inMy(ex.city)) throw new Error("Анализ другого города"); return dbUpsert("lab", { ...item, city: inMy(item.city) ? item.city : myCities[0] }); }
    if (table === "crm") { const ex = await dbGet("crm", item.id); if (ex && ex.ownerId && ex.ownerId !== u.uid) throw new Error("Чужая запись CRM"); return dbUpsert("crm", { ...item, ownerId: u.uid }); }
    if (table === "orders") {
      // город заявки — по её клиенту (или уже проставленный). Только свои города. Прямые с Караганды (fromKaraganda) склад не трогают.
      const cli = item.clientId ? await dbGet("clients", item.clientId) : null;
      if (cli && !inMy(cli.city || "astana")) throw new Error("Клиент другого города"); // нельзя завести заявку на чужого клиента (даже подменив item.city)
      const oCity = item.city || (cli && cli.city) || myCities[0];
      if (!inMy(oCity)) throw new Error("Заявка другого города");
      const existing = await dbGet("orders", item.id);
      if (existing) { const exCity = existing.city || (existing.clientId ? ((await dbGet("clients", existing.clientId)) || {}).city : null) || "astana"; if (!inMy(exCity)) throw new Error("Это заявка другого города"); }
      // Автор заявки (кто внёс) — чтобы было видно в календаре, как у владельца
      const author = existing?.created_by_name
        ? { created_by: existing.created_by, created_by_name: existing.created_by_name, created_at: existing.created_at }
        : { created_by: u.uid, created_by_name: u.name, created_at: new Date().toISOString(), created_by_role: "citymanager" };
      const saved = await dbUpsert("orders", { ...item, city: oCity, ...author });
      await syncOrderStock(existing, { ...item, city: oCity, ...author }); // движение склада = заявке
      return saved;
    }
    if (table === "payments") { const cli = await dbGet("clients", item.clientId); if (!cli || !inMy(cli.city || "astana")) throw new Error("Клиент другого города"); const ex = await dbGet("payments", item.id); if (ex) { const exCli = await dbGet("clients", ex.clientId); if (!exCli || !inMy(exCli.city || "astana")) throw new Error("Это оплата другого города"); } { if (item.ret || ex?.ret) await syncReturnStock(item, cli.city || "astana"); /* мешки — до записи возврата */ await dbUpsert("payments", item); await logPay(u, item, ex); return; } }
    // Касса: менеджер ведёт ТОЛЬКО свою (userId = он сам). Чужую кассу трогать нельзя.
    if (table === "cashbox") {
      const ex = await dbGet("cashbox", item.id); if (ex && (ex.userId || "") && ex.userId !== u.uid) throw new Error("Это чужая касса");
      const rec = { ...item, userId: u.uid, city: myCities[0], created_by: ex?.created_by || u.uid, created_by_name: ex?.created_by_name || u.name };
      await dbUpsert("cashbox", rec);
      await syncCashExpense(u, rec, inMy(item.expCity) ? item.expCity : myCities[0]); // трата → копия в «Расходы» (только свои города)
      return;
    }
    // Ревизия склада (заметка revision_<город>): только по своим городам
    if (table === "notes" && /^revision(_|$)/.test(String(item.id))) { const c = String(item.id).startsWith("revision_") ? String(item.id).slice(9) : myCities[0]; if (!inMy(c)) throw new Error("Ревизия другого города"); return dbUpsert("notes", item); }
    // Адрес склада (старт маршрута) города: warehouse_<город> — только по своим городам
    if (table === "notes" && /^warehouse(_|$)/.test(String(item.id))) { const c = String(item.id).startsWith("warehouse_") ? String(item.id).slice(10) : myCities[0]; if (!inMy(c)) throw new Error("Склад другого города"); return dbUpsert("notes", item); }
    // Общие заметки и задания бригадиру по городу (shared_<город>, brigadir_<город>) — только свои города
    // shared_/brigadir_ — заметки и задания бригадиру; ratedays_ — праздничные дни (оплата по ставке выходного)
    if (table === "notes" && /^(shared|brigadir|ratedays)_/.test(String(item.id))) { const c = String(item.id).replace(/^(shared|brigadir|ratedays)_/, ""); if (!inMy(c)) throw new Error("Заметка другого города"); return dbUpsert("notes", item); }
    // 👥 Делегированный доступ: менеджер заводит/правит ТОЛЬКО своих подчинённых (бригадир/водитель/торгпред)
    // в своих городах. Выше своей роли, чужие города, dev и себя (кроме своей кассы) — нельзя.
    if (table === "users") {
      const allowed = ["brigadir", "driver", "rep"];
      const ex = await dbGet("users", item.id);
      if (item.id === u.uid) { if (!ex) throw new Error("Нет прав"); return dbUpsert("users", keepKassa(ex, { ...ex, hasKassa: item.hasKassa })); } // себе — только касса
      if (!allowed.includes(item.role)) throw new Error("Менеджер может заводить только бригадира, водителя или торгпреда");
      const drv = await dbList("drivers");
      const myDrvIds = new Set(drv.filter(d => inMy(d.city || "astana")).map(d => d.id));
      if (ex) {
        if (!allowed.includes(ex.role)) throw new Error("Этого пользователя менеджер править не может");
        const exOk = ex.role === "rep" ? ((ex.cities && ex.cities.length) ? ex.cities : [ex.city || "astana"]).every(c => inMy(c)) : myDrvIds.has(ex.driverId);
        if (!exOk) throw new Error("Это не ваш подчинённый");
      }
      const cs = (item.cities && item.cities.length) ? item.cities : (item.city ? [item.city] : []);
      if (item.role === "rep") { if (!cs.length || !cs.every(c => inMy(c))) throw new Error("Торгпреду можно назначить только ваши города"); }
      else if (!myDrvIds.has(item.driverId)) throw new Error("Привязать можно только к водителю вашего города");
      const allU = await dbList("users"); // логин не должен совпадать с чужим (менеджер не видит всех — проверяем на сервере)
      if (allU.some(x => x.id !== item.id && String(x.username || "").toLowerCase() === String(item.username || "").trim().toLowerCase())) throw new Error("Такой логин уже занят");
      const passhash = item.passhash || ex?.passhash;
      if (!passhash) throw new Error("Задай пароль");
      const clean = {
        id: item.id, name: item.name, username: item.username, passhash, pass_at: passAt(ex, item), role: item.role,
        driverId: (item.role === "driver" || item.role === "brigadir") ? item.driverId : "",
        group_name: item.role === "rep" ? (item.group_name || "") : "",
        cities: item.role === "rep" ? cs : [], city: item.role === "rep" ? (cs[0] || "") : "",
        hasKassa: !!(ex?.hasKassa || item.hasKassa), dev: false, last_seen: ex?.last_seen, last_open_day: ex?.last_open_day,
        seeGroups: Array.isArray(ex?.seeGroups) ? ex.seeGroups : [], // «чьих клиентов видит» задаёт только админ — менеджер не меняет
        created_by: ex?.created_by || u.uid, created_by_name: ex?.created_by_name || u.name,
      };
      const out = await dbUpsert("users", clean);
      await logChange(u, ex ? "update" : "create", "users", clean);
      return out;
    }
    throw new Error("Нет прав на изменение");
  }
  if ((u.role === "kgdmanager" || u.role === "kgdsenior") && (table === "kgd_clients" || table === "kgd_docs")) {
    // Справочник клиентов ведут оба; документ в историю подписываем автором на сервере
    if (table === "kgd_docs") return dbUpsert("kgd_docs", { ...item, byId: u.uid, by: u.name });
    return dbUpsert("kgd_clients", item);
  }
  if (u.role === "driver" && table === "orders") {
    const existing = await dbGet("orders", item.id); // точечно по id
    if (!existing || existing.driverId !== u.driverId) throw new Error("Нет доступа к этой отгрузке");
    // водителю можно менять только отметку доставки, отметку загрузки в машину и фото
    const merged = {
      ...existing,
      delivered_by_driver: !!item.delivered_by_driver,
      delivered_at: item.delivered_at ?? existing.delivered_at,
      loaded: typeof item.loaded === "boolean" ? item.loaded : existing.loaded,
      photos: Array.isArray(item.photos) ? item.photos : existing.photos,
      photo_at: (item.photo_at && typeof item.photo_at === "object") ? { ...(existing.photo_at || {}), ...item.photo_at } : existing.photo_at, // время загрузки документов
    };
    return dbUpsert("orders", merged);
  }
  if (u.role === "brigadir") {
    // Заметки-задания бригадиру (id="brigadir"): пишут и офис, и сам бригадир (галочки/пункты)
    if (table === "notes" && (item.id === "brigadir" || /^brigadir_/.test(String(item.id)))) return dbUpsert("notes", item);
    // Бригадир меняет только заявки своей бригады: переназначить водителя ВНУТРИ бригады + отметки доставки/загрузки/фото
    if (table !== "orders") throw new Error("Нет прав на изменение");
    const existing = await dbGet("orders", item.id);
    if (!existing) throw new Error("Заявка не найдена");
    const allDrivers = await dbList("drivers");
    const brigade = new Set([u.driverId, ...allDrivers.filter(d => d.foremanId === u.driverId).map(d => d.id)]);
    // своя бригада везёт — или самовывоз, который грузил кто-то из бригады (его бригадир тоже видит и отмечает)
    if (!brigade.has(existing.driverId) && !(existing.pickup && brigade.has(existing.loaderId))) throw new Error("Эта заявка не в вашей бригаде");
    const newDriver = typeof item.driverId === "string" ? item.driverId : existing.driverId;
    if (newDriver && !brigade.has(newDriver)) throw new Error("Передать можно только своему водителю");
    return dbUpsert("orders", {
      ...existing,
      driverId: newDriver,
      delivered_by_driver: typeof item.delivered_by_driver === "boolean" ? item.delivered_by_driver : existing.delivered_by_driver,
      delivered_at: item.delivered_at ?? existing.delivered_at,
      loaded: typeof item.loaded === "boolean" ? item.loaded : existing.loaded,
      photos: Array.isArray(item.photos) ? item.photos : existing.photos,
      photo_at: (item.photo_at && typeof item.photo_at === "object") ? { ...(existing.photo_at || {}), ...item.photo_at } : existing.photo_at,
    });
  }
  if (u.role === "rep") {
    // Торгпред меняет ТОЛЬКО своё: клиентов своей группы, заявки и оплаты своих клиентов.
    if (table === "clients") {
      const existing = await dbGet("clients", item.id);
      if (existing && !repOwns(u, existing)) throw new Error("Это не ваш клиент");
      // Новый клиент — в его группу и он торгпред клиента. Существующий — группу не меняем (админ мог перенести
      // в B2B), торгпред клиента — он. Чужую группу/торгпреда выставить нельзя.
      const rec = { ...item, ownerId: existing ? (existing.ownerId || "") : u.uid, rep_uid: u.uid };
      await dbUpsert("clients", rec); await logClient(u, rec, existing); return;
    }
    if (table === "orders") {
      const existing = await dbGet("orders", item.id);
      // Заявки БЕЗ карточки клиента, созданные торгпредом: пробник/проба проспекту (isSample/trial)
      // ИЛИ разовая реализация (oneOff, покупатель не из базы, за деньги — может быть и в долг).
      // Разрешаем ТОЛЬКО если и присланная, и существующая (если правим) — без clientId: нельзя
      // «перекрасить» платную заявку реального клиента в разовую/пробник, спрятав долг/продажу.
      const ownClientless = !item.clientId && (item.isSample || item.trial || item.oneOff) && (!existing || !existing.clientId);
      if (!ownClientless) {
        const cli = await dbGet("clients", item.clientId);
        if (!(await repSeesClient(u, cli))) throw new Error("Заявку можно создавать только для своих клиентов");
        if (existing) { const exCli = await dbGet("clients", existing.clientId); if (!(await repSeesClient(u, exCli))) throw new Error("Это не ваша заявка"); }
      } else if (existing && existing.created_by !== u.uid) {
        throw new Error("Это не ваша заявка"); // чужую/ничейную клиентскую-пустую заявку править нельзя
      }
      // ЗАЩИТА: «перекрасить» платную заявку РЕАЛЬНОГО клиента в разовую/пробник (clientId→пусто),
      // спрятав долг, нельзя — ownClientless требует, чтобы и существующая была без клиента (см. выше).
      // Подписываем автора: кто (торгпред) добавил заявку — чтобы админ видел. На новой ставим, у существующей сохраняем.
      const author = existing?.created_by_name
        ? { created_by: existing.created_by, created_by_name: existing.created_by_name, created_at: existing.created_at }
        : { created_by: u.uid, created_by_name: u.name, created_at: new Date().toISOString(), created_by_role: "rep" };
      // «по ставке выходного» (оплата водителю) ставят только админ/менеджер — торгпред не меняет
      item.high_rate = !!(existing && existing.high_rate);
      const saved = await dbUpsert("orders", { ...item, ...author });
      // ⚠️ Списание склада делаем ЗДЕСЬ, на сервере: у торгпреда нет прав писать в stock,
      // поэтому раньше его заявка отмечалась «отгружена», а мука со склада не списывалась —
      // копилась недостача (ревизия 17.08.2026 показала 8.5 т). id движения = mv_<заявка>,
      // повторное сохранение перезаписывает ту же строку и не задваивает расход.
      await syncOrderStock(existing, { ...item, ...author });
      return saved;
    }
    if (table === "payments") {
      const cli = await dbGet("clients", item.clientId);
      if (!(await repSeesClient(u, cli))) throw new Error("Оплату можно вносить только своим клиентам");
      const ex = await dbGet("payments", item.id); // существующую оплату можно править только по видимому клиенту
      if (ex) { const exCli = await dbGet("clients", ex.clientId); if (!(await repSeesClient(u, exCli))) throw new Error("Это не ваша оплата"); }
      if (item.ret || ex?.ret) throw new Error("Возврат муки вносит менеджер или директор"); // это движение склада, а склад торгпред не ведёт
      { await dbUpsert("payments", item); await logPay(u, item, ex); return; }
    }
    // Касса: торгпред ведёт ТОЛЬКО свою (userId = он сам). Поля санитизируем, чужую кассу трогать нельзя.
    if (table === "cashbox") {
      const ex = await dbGet("cashbox", item.id); if (ex && (ex.userId || "") && ex.userId !== u.uid) throw new Error("Это чужая касса");
      const rec = { id: item.id, dir: item.dir === "in" ? "in" : "out", date: item.date, amount: Number(item.amount) || 0, note: String(item.note || "").slice(0, 300), expCat: CASH_EXP_CATS.includes(item.expCat) ? item.expCat : "Прочее", userId: u.uid, city: u.city || "astana", created_by: ex?.created_by || u.uid, created_by_name: ex?.created_by_name || u.name };
      await dbUpsert("cashbox", rec);
      await syncCashExpense(u, rec, u.city || "astana"); // трата → копия в «Расходы» (торгпред расходы не видит, но они общие)
      return;
    }
    throw new Error("Нет прав на изменение");
  }
  throw new Error("Нет прав на изменение");
}

// Дата по Астане (UTC+5) — на сервере голый toISOString() дал бы вчерашний день вечером.
function todayAstana() {
  return new Date(Date.now() + 5 * 3600 * 1000).toISOString().slice(0, 10);
}
// Синхронизация склада со статусом заявки. Заявка стала «отгружена» → расход; перестала → откат.
// Нужна там, где движение не может записать браузер (торгпред: нет прав на stock).
async function syncOrderStock(existing, item) {
  if (!item || item.fromKaraganda) return; // карагандинские (прямые) склад не трогают
  const mvId = "mv_" + item.id;
  const nowShipped = item.status === "отгружена";
  const wasShipped = !!(existing && existing.status === "отгружена");
  const bags = Number(item.bags) || 0, bag_kg = Number(item.bag_kg) || 0;
  // Ошибки чтения/записи склада НЕ глотаем: заявка уже сохранена, пусть браузер покажет «Не сохранилось» —
  // повторное нажатие досчитает склад (ниже). Иначе склад молча разошёлся бы с заявкой.
  const prev = await dbGet("stock", mvId); // движение по этой заявке (если есть)
  const exDate = String((existing && existing.date) || item.date || "");
  // Не отгружена (или пустая позиция) — движение по заявке убираем, если оно было.
  if (!nowShipped || !bags || !bag_kg) {
    if (prev) await dbDelete("stock", mvId);
    // Отгрузка по-старому (до 15.07.2026 списывалась строкой со случайным id, mv_ нет) — возвращаем муку строкой
    // ret_<заявка>. Раньше это делал браузер по своей копии склада и мог вернуть дважды (03.11: лишние +2500 кг).
    // id постоянный — повторное сохранение возврат не задвоит. Заявки торгпредов того времени склад не списывали — им не возвращаем.
    else if (wasShipped && !nowShipped && exDate < "2026-07-15" && existing.created_by_role !== "rep") {
      const eb = Number(existing.bags) || 0, ek = Number(existing.bag_kg) || 0;
      let city = existing.city || null;
      if (!city && existing.clientId) { try { const cli = await dbGet("clients", existing.clientId); city = cli && cli.city; } catch {} }
      if (eb && ek) await dbUpsert("stock", { id: "ret_" + item.id, date: todayAstana(), brand: existing.brand, grade: existing.grade, bag_kg: ek, bags: eb, weight_kg: eb * ek, note: `Возврат: ${existing.clientName || ""}`, city: city || "astana" });
    }
    return;
  }
  // Отгружена. Пишем/обновляем mv_, когда:
  //  • заявка ТОЛЬКО ЧТО стала отгружена (переход) → создаём списание;
  //  • или mv_ уже есть → пересчитываем под текущее кол-во/сорт (лечит правку ПОСЛЕ отгрузки — недостача не копится);
  //  • или заявка с 09.2026 без mv_ — значит прошлая запись склада сорвалась, досписываем (у всех таких отгрузок mv_ есть).
  // Заявка до 09.2026 отгружена, а mv_ НЕТ — списана по-старому (случайный id движения) или (торгпред, 31.07–17.08)
  // не списана вовсе и закрыта ревизией. mv_ НЕ создаём, иначе задвоим списание.
  if (!prev && wasShipped && exDate < "2026-09-01") return;
  let city = item.city || null;
  if (!city && item.clientId) { try { const cli = await dbGet("clients", item.clientId); city = cli && cli.city; } catch {} }
  city = city || "astana";
  const date = (prev && prev.date) || todayAstana(); // сохраняем день первого списания
  await dbUpsert("stock", {
    id: mvId, date, brand: item.brand, grade: item.grade,
    bag_kg, bags: -bags, weight_kg: -(bags * bag_kg), note: `Отгрузка: ${item.clientName || ""}`, city,
  });
}

// ↩ Возврат муки от клиента (владелец 17.12.2026: «вернули муку — чтоб с долга вычиталось и на склад возвращалось»).
// Это запись в «Оплатах» с ret = { brand, grade, bag_kg, bags, price_per_kg }: долг уменьшает сама запись (как оплата),
// adjust:true — не деньги (в приход от клиентов не идёт). Мешки на склад кладёт ТОЛЬКО сервер строкой rtn_<запись>
// в городе клиента: id постоянный — повторное сохранение не задвоит, удаление записи убирает и приход.
function cleanReturn(item) {
  if (!item || !item.ret) return item;
  const r = item.ret;
  const bags = Math.round(Number(r.bags) || 0), bag_kg = Number(r.bag_kg) || 0, price = Number(r.price_per_kg) || 0;
  if (!item.clientId) throw new Error("Возврат: не указан клиент");
  if (!(bags > 0 && bags <= 100000) || !(bag_kg > 0 && bag_kg <= 1000) || price < 0 || !String(r.brand || "").trim()) throw new Error("Возврат: укажи позицию и число мешков");
  const ret = branPos({ brand: String(r.brand).trim(), grade: String(r.grade || "").trim(), bag_kg, bags, price_per_kg: price });
  return { ...item, ret, adjust: true, method: "Возврат", amount: Math.round(bags * bag_kg * price * 100) / 100 };
}
async function syncReturnStock(p, city) {
  const id = "rtn_" + p.id;
  if (!p.ret) { if (await dbGet("stock", id)) await dbDelete("stock", id); return; } // запись больше не возврат — приход убираем
  if (!city) { const cli = p.clientId ? await dbGet("clients", p.clientId) : null; city = (cli && cli.city) || "astana"; }
  const r = p.ret;
  await dbUpsert("stock", { id, date: p.date || todayAstana(), brand: r.brand, grade: r.grade, bag_kg: r.bag_kg, bags: r.bags,
    weight_kg: r.bags * r.bag_kg, note: `Возврат от клиента: ${p.clientName || ""}`, city, fromPayment: p.id });
}

// 💸 ВСЕ траты из кассы → копия в «Расходы» (id cbx_<запись кассы>): раздел «Расходы» руками не ведут, всё пишут
// в кассе, а отчёт по расходам нужен (владелец 18.11.2026: «все траты», без исключений). Категория — выбранная при
// трате, иначе «Прочее». Правка/удаление записи кассы правит/удаляет и копию; старые траты дописывает op cashExpenseSync.
// city — город расхода (проверен вызывающим по роли).
const CASH_EXP_CATS = ["Фура/Поставка", "Водители", "Грузчики", "Склад", "Аренда", "Зарплата", "Прочее"];
function cashExpenseRow(u, rec, ownerName, city) {
  const amount = Number(rec && rec.amount) || 0;
  if (!rec || rec.dir === "in" || amount <= 0) return null;
  return {
    id: "cbx_" + rec.id, date: rec.date, category: CASH_EXP_CATS.includes(rec.expCat) ? rec.expCat : "Прочее", amount,
    note: `${rec.note || "Трата"} · касса ${ownerName || ""}`.trim().slice(0, 300), city: city || "astana",
    fromCashbox: rec.id, created_by: rec.created_by || u.uid, created_by_name: rec.created_by_name || u.name,
  };
}
async function syncCashExpense(u, rec, city) {
  const owner = rec.userId ? await dbGet("users", rec.userId) : null;
  const row = cashExpenseRow(u, rec, (owner && owner.name) || rec.created_by_name || u.name || "", city);
  if (row) await dbUpsert("expenses", row); else await dbDelete("expenses", "cbx_" + rec.id);
}

// Строки склада по поставке (фура/вагон): tin_<фура>_<i> (приход), tout_<фура>_<i> (списание у источника).
// LIKE-шаблон грубый («_» в нём — любой символ), поэтому точный отбор — здесь же.
async function truckMoveIds(id) {
  const [a, b] = await Promise.all([
    dbSelect("stock", `select=id&id=like.${encodeURIComponent(`tin_${id}_*`)}`),
    dbSelect("stock", `select=id&id=like.${encodeURIComponent(`tout_${id}_*`)}`),
  ]);
  return [...a, ...b].map(r => String(r.id)).filter(x => {
    const p = (x.startsWith("tin_") ? "tin_" : "tout_") + id + "_";
    return x.startsWith(p) && /^\d+$/.test(x.slice(p.length));
  });
}
async function dropTruckMoves(id) {
  await dbDelete("expenses", "texp_" + id);
  await Promise.all((await truckMoveIds(id)).map(x => dbDelete("stock", x)));
}

// Склад по поставке пишет ТОЛЬКО сервер, одним запросом и ДО записи самой фуры. Раньше это делал браузер —
// ~22 запроса по очереди: на телефоне приёмка шла долго и могла оборваться на середине (Актау, вагон 06.11:
// легло 66 900 из 67 900, а вагон остался «не принят»). Теперь: принята → приход в городе назначения, списание
// у источника, расход за поставку; сняли «принята» → всё это убираем; правка принятой → пересчёт под новый состав.
// id строк привязаны к фуре и позиции — повтор (после ошибки) перезаписывает те же строки, а не задваивает.
// Ошибку не глотаем: фура тогда не сохранится, и повторное нажатие доделает начатое.
async function syncTruckStock(u, existing, item, { restoring = false } = {}) {
  const id = item.id;
  const wasAcc = !!existing && existing.status === "принята";
  const nowAcc = item.status === "принята";
  const have = await truckMoveIds(id);
  // Не принята — строк склада быть не должно (остались от сорванной приёмки — убираем, иначе остаток завышен)
  if (!wasAcc && !nowAcc) { if (have.length) await dropTruckMoves(id); return item; }
  // Принята до 19.07.2026 «по-старому» (движения со случайными id) — склад не пересчитываем, состав и цену не меняем
  if (wasAcc && !have.length && String(existing.accepted_date || existing.date || "") < "2026-07-19") return nowAcc ? { ...item, items: existing.items, price: existing.price } : item;
  if (!nowAcc) { await dropTruckMoves(id); return item; }
  // Восстановление удалённой «старой» поставки: её движения со случайными id при удалении остались — новые не пишем (задвоили бы)
  if (restoring && String(item.accepted_date || item.date || "") < "2026-07-19") return item;

  const toC = item.city || "astana", from = item.fromCity || "";
  const cdoc = await dbGet("notes", "cities");
  const cities = (cdoc && cdoc.items) || [];
  const cname = c => (cities.find(x => x.id === c) || {}).name || (c === "astana" ? "Астана" : c);
  if (u.role === "citymanager" && from && from !== toC) { // менеджер города списывает только с мельницы или своего склада
    const my = (u.cities && u.cities.length) ? u.cities : [u.city || "astana"];
    if (!my.includes(from) && (cities.find(x => x.id === from) || {}).kind !== "mill") throw new Error("Списывать можно только с мельницы или своего склада");
  }
  const keepDate = wasAcc || restoring; // правка принятой / восстановление — день приёмки прежний; новая приёмка — сегодня
  const date = keepDate ? (item.accepted_date || (existing && existing.accepted_date) || todayAstana()) : todayAstana();
  const kgOf = i => (i.kg != null && i.kg !== "") ? (Number(i.kg) || 0) : (Number(i.tonnes) || 0) * 1000; // старые записи — в тоннах
  const kind = item.transport === "вагон" ? "вагон" : "фура";
  const want = [];
  (item.items || []).forEach((it, i) => {
    const kg = kgOf(it), bag_kg = Number(it.bag_kg) || 0, bags = bag_kg > 0 ? Math.round(kg / bag_kg) : 0;
    if (from && from !== toC) want.push({ id: `tout_${id}_${i}`, date, brand: it.brand, grade: it.grade, bag_kg, bags: -bags, weight_kg: -kg, price_per_kg: 0, note: `Отправка → ${cname(toC)}`, city: from, toCity: toC, transport: item.transport || "фура" });
    want.push({ id: `tin_${id}_${i}`, date, brand: it.brand, grade: it.grade, bag_kg, bags, weight_kg: kg, price_per_kg: 0, note: `Приход (${kind} от ${item.date}${from ? ", из " + cname(from) : ""}${item.car_number ? ", " + item.car_number : ""})`, city: toC });
  });
  if (!want.length) throw new Error("В поставке нет позиций");
  // Параллельно — секунда, а не полминуты. Новая приёмка «всё или ничего»: сорвалась — записанное убираем, фура не сохранится.
  const res = await Promise.allSettled(want.map(r => dbUpsert("stock", r)));
  const bad = res.find(x => x.status === "rejected");
  if (bad) { if (!wasAcc) { try { await dropTruckMoves(id); } catch {} } throw bad.reason; }
  const keep = new Set(want.map(r => r.id));
  await Promise.all(have.filter(x => !keep.has(x)).map(x => dbDelete("stock", x))); // убрали позицию / сменили источник
  if (Number(item.price) > 0) await dbUpsert("expenses", { id: "texp_" + id, date, category: "Фура/Поставка", amount: Number(item.price), note: `${kind === "вагон" ? "Вагон" : "Фура"} от ${item.date}${item.driver_name ? `, ${item.driver_name}` : ""}`, city: toC });
  else await dbDelete("expenses", "texp_" + id);
  return keepDate ? { ...item, accepted_date: date } : { ...item, accepted_date: date, accepted_by: u.name || "" };
}

async function deleteFor(u, table, id) {
  // приход по возврату клиента (rtn_) уходит только вместе с самим возвратом (иначе долг уменьшен, а мешков нет)
  if (table === "stock" && String(id).startsWith("rtn_")) throw new Error("Это возврат муки от клиента — убери его в карточке клиента");
  if (u.role === "custom") { // «Свой набор разделов»: удаляет только в разделах с «править», по правилам менеджера города
    if (!customWriteOk(u, table, id)) throw new Error("Нет прав на удаление в этом разделе");
    return deleteFor(await customAsManager(u), table, id);
  }
  if ((u.role === "kgdmanager" || u.role === "kgdsenior") && table === "kgd_clients") {
    const ex = await dbGet("kgd_clients", id);
    if (ex) await logChange(u, "delete", "kgd_clients", ex);
    return dbDelete("kgd_clients", id);
  }
  if (u.role === "kgdsenior" && table === "kgd_docs") { // историю чистит только старший
    const ex = await dbGet("kgd_docs", id);
    if (ex) await logChange(u, "delete", "kgd_docs", ex);
    return dbDelete("kgd_docs", id);
  }
  if (u.role === "citymanager") {
    // Менеджер города удаляет только записи своих городов
    const myCities = (u.cities && u.cities.length) ? u.cities : [u.city || "astana"];
    const inMy = c => myCities.includes(c || "astana");
    if (table === "orders") { const ex = await dbGet("orders", id); if (!ex) return; const exCity = ex.city || (ex.clientId ? ((await dbGet("clients", ex.clientId)) || {}).city : null) || "astana"; if (!inMy(exCity)) throw new Error("Заявка другого города"); try { await dbDelete("stock", "mv_" + id); } catch {} return dbDelete("orders", id); }
    if (table === "stock" && String(id).startsWith("tout_")) { const tid = String(id).slice(5).split("_")[0]; const tr = await dbGet("trucks", tid); if (!tr || inMy(tr.city || "astana")) return dbDelete("stock", id); throw new Error("Нет прав на это движение склада"); }
    if (["clients", "drivers", "expenses", "stock"].includes(table)) { const ex = await dbGet(table, id); if (ex && !inMy(ex.city || "astana")) throw new Error("Запись другого города"); await dbDelete(table, id); if (table === "clients" && ex) await logClient(u, null, ex, true); return; }
    if (table === "trucks") { const ex = await dbGet("trucks", id); if (!ex) return; if (!inMy(ex.city || "astana")) throw new Error("Фура другого города"); await dropTruckMoves(id); await logChange(u, "delete", "trucks", ex); return dbDelete("trucks", id); }
    if (table === "lab") { const ex = await dbGet("lab", id); if (ex && ex.city && !inMy(ex.city)) throw new Error("Анализ другого города"); return dbDelete("lab", id); }
    if (table === "crm") { const ex = await dbGet("crm", id); if (ex && ex.ownerId && ex.ownerId !== u.uid) throw new Error("Чужая запись CRM"); return dbDelete("crm", id); }
    if (table === "payments") { const ex = await dbGet("payments", id); const cli = ex && await dbGet("clients", ex.clientId); if (!ex || !cli || !inMy(cli.city || "astana")) throw new Error("Оплата другого города"); if (ex.adjust && !ex.recon && !ex.ret) throw new Error("Корректировку по акту сверки может убрать только директор"); if (ex.ret) await dbDelete("stock", "rtn_" + id); /* возврат: сначала убираем приход мешков */ await dbDelete("payments", id); await logPay(u, ex, null, true); return; }
    if (table === "cashbox") { const ex = await dbGet("cashbox", id); if (!ex) return; if ((ex.userId || "") !== u.uid) throw new Error("Это чужая касса"); await dbDelete("expenses", "cbx_" + id); return dbDelete("cashbox", id); }
    if (table === "users") {
      const ex = await dbGet("users", id);
      if (!ex) return;
      if (ex.id === u.uid) throw new Error("Себя удалить нельзя");
      const allowed = ["brigadir", "driver", "rep"];
      if (!allowed.includes(ex.role)) throw new Error("Этого пользователя менеджер удалить не может");
      const drv = await dbList("drivers");
      const myDrvIds = new Set(drv.filter(d => inMy(d.city || "astana")).map(d => d.id));
      const exOk = ex.role === "rep" ? ((ex.cities && ex.cities.length) ? ex.cities : [ex.city || "astana"]).every(c => inMy(c)) : myDrvIds.has(ex.driverId);
      if (!exOk) throw new Error("Это не ваш подчинённый");
      await logChange(u, "delete", "users", ex);
      return dbDelete("users", id);
    }
    throw new Error("Нет прав на удаление");
  }
  if (u.role === "rep") {
    // Торгпред удаляет только своё
    if (table === "clients") { const ex = await dbGet("clients", id); if (!ex || ex.ownerId !== u.uid) throw new Error("Это не ваш клиент"); await dbDelete("clients", id); await logClient(u, null, ex, true); return; }
    if (table === "orders") { const ex = await dbGet("orders", id); if (!ex) return; const ownSample = !ex.clientId && ex.created_by === u.uid; if (!ownSample) { const cli = await dbGet("clients", ex.clientId); if (!(await repSeesClient(u, cli))) throw new Error("Это не ваша заявка"); } try { await dbDelete("stock", "mv_" + id); } catch {} return dbDelete("orders", id); }
    if (table === "payments") { const ex = await dbGet("payments", id); const cli = ex && await dbGet("clients", ex.clientId); if (!ex || !(await repSeesClient(u, cli))) throw new Error("Это не ваша оплата"); if (ex.ret) throw new Error("Возврат муки убирает менеджер или директор"); if (ex.adjust && !ex.recon) throw new Error("Корректировку по акту сверки может убрать только директор"); await dbDelete("payments", id); await logPay(u, ex, null, true); return; }
    if (table === "cashbox") { const ex = await dbGet("cashbox", id); if (!ex) return; if ((ex.userId || "") !== u.uid) throw new Error("Это чужая касса"); await dbDelete("expenses", "cbx_" + id); return dbDelete("cashbox", id); }
    throw new Error("Нет прав на удаление");
  }
  if (u.role !== "director") throw new Error("Нет прав на удаление");
  // Сохраняем удаляемую запись целиком — чтобы удаление можно было откатить одной кнопкой
  const existing = await dbGet(table, id); // точечно по id
  if (existing) await logChange(u, "delete", table, existing);
  if (existing && table === "payments") await logPay(u, existing, null, true); // история «Долгов»
  if (existing && table === "clients") await logClient(u, null, existing, true);

  // КАСКАД: удаляя заявку/фуру, отменяем и её движения по складу/расходы,
  // чтобы не оставалось «висячих» приходов и расходов. Движения привязаны к записи по id.
  if (table === "orders") {
    // списание отгрузки этой заявки (если было отгружено)
    try { await dbDelete("stock", "mv_" + id); } catch {}
  }
  if (table === "trucks") {
    // приход (tin_), списание у источника (tout_) и расход за поставку (texp_). Сбой — фуру не удаляем, повтор доделает.
    await dropTruckMoves(id);
  }
  if (table === "cashbox") await dbDelete("expenses", "cbx_" + id); // копия траты в «Расходах»
  if (table === "payments" && existing?.ret) await dbDelete("stock", "rtn_" + id); // возврат муки — убираем и приход мешков

  return dbDelete(table, id);
}

// 🤖 ИИ-помощник: свободный текст → СТРОГО один JSON (действие/ответ/уточнение).
// Само действие НЕ выполняется здесь — сервер только распознаёт и подставляет id клиента/цену/дату;
// запись делает клиент через обычный upsert (там работает роль-контроль).
const AI_BRANDS = ["ДАРАД", "ДАЛА НАН", "ОТРУБИ"];
const AI_GRADES = ["Высший сорт", "Первый сорт", "Отруби"];
const AI_EXPENSE_CATS = ["Фура/Поставка", "Водители", "Грузчики", "Склад", "Аренда", "Зарплата", "Прочее"];
const AI_PAY_METHODS = ["Kaspi перевод", "Kaspi QR", "Наличные", "Безнал"];
const aiFmt = n => Number(n || 0).toLocaleString("ru-RU");

async function runAssistant(message, debug) {
  const key = process.env.ANTHROPIC_API_KEY;
  if (!key) return { error: "ANTHROPIC_API_KEY не настроен на сервере" };
  if (!message || !String(message).trim()) return { error: "Пустая задача" };

  const [clients, orders, drivers, payments, stock, cashbox] = await Promise.all([
    dbList("clients"), dbList("orders"), dbList("drivers"),
    dbList("payments").catch(() => []), dbList("stock"), dbList("cashbox").catch(() => []),
  ]);

  const nowAstana = new Date(Date.now() + 5 * 3600 * 1000);
  const today = nowAstana.toISOString().slice(0, 10);
  const tomorrow = new Date(nowAstana.getTime() + 864e5).toISOString().slice(0, 10);
  const weekday = ["воскресенье", "понедельник", "вторник", "среда", "четверг", "пятница", "суббота"][nowAstana.getUTCDay()];

  const clientLines = clients.map(c => {
    const prices = (c.prices || []).map(p => `${p.brand} ${p.grade} ${p.bag_kg}кг=${p.price_per_kg}тг/кг`).join(", ");
    return `- id:${c.id} | ${c.name}${c.org_name ? ` (${c.org_name})` : ""}${c.address ? ` | адрес: ${c.address}` : ""}${c.default_brand || c.default_bag_kg ? ` | обычно: ${c.default_brand || "?"} ${c.default_bag_kg || "?"}кг` : ""}${prices ? ` | цены: ${prices}` : " | цен нет"}`;
  }).join("\n");

  const bal = {};
  stock.forEach(s => { const k = `${s.brand}|${s.grade}|${s.bag_kg}`; if (!bal[k]) bal[k] = { brand: s.brand, grade: s.grade, bag_kg: s.bag_kg, bags: 0, kg: 0 }; bal[k].bags += Number(s.bags) || 0; bal[k].kg += Number(s.weight_kg) || 0; });
  const stockLines = Object.values(bal).filter(b => b.kg !== 0).map(b => `- ${b.brand} ${b.grade} ${b.bag_kg}кг: ${aiFmt(b.kg)} кг (${aiFmt(b.bags)} меш.)`).join("\n") || "склад пуст";

  const debt = {};
  orders.filter(o => o.status === "отгружена" && !o.paid).forEach(o => { const sum = o.bags * o.bag_kg * (o.price_per_kg || 0); if (sum > 0) { const k = o.clientId || ("nm:" + (o.clientName || "")); debt[k] = (debt[k] || 0) + sum; } });
  (payments || []).forEach(p => { const k = p.clientId || ("nm:" + (p.clientName || "")); if (debt[k] != null) debt[k] -= (p.amount || 0); });
  const debtLines = Object.entries(debt).filter(([, v]) => v > 0).sort((a, b) => b[1] - a[1]).map(([k, v]) => { const c = clients.find(x => x.id === k); return `- ${c ? c.name : k.replace("nm:", "")}: ${aiFmt(v)} тг`; }).join("\n") || "долгов нет";

  const cashBal = (cashbox || []).reduce((s, x) => s + (x.dir === "in" ? 1 : -1) * (x.amount || 0), 0);
  const driverLines = drivers.map(d => `- id:${d.id} | ${d.name}`).join("\n") || "нет";

  const prompt = `Ты — ИИ-помощник склада муки «Darad». Пользователь пишет задачу простым языком, ты определяешь, к чему она относится, и возвращаешь СТРОГО ОДИН JSON-объект без markdown и без пояснений вокруг.

СЕГОДНЯ ${today} (${weekday}). ЗАВТРА ${tomorrow}.
Бренды: ${AI_BRANDS.join(", ")}. Сорта муки: Высший сорт, Первый сорт. Фасовки мешков: 2, 5, 10, 25, 50 кг. Отруби — ОТДЕЛЬНЫЙ товар, не сорт муки и не марка ДАРАД/ДАЛА НАН: всегда "brand":"ОТРУБИ", "grade":"Отруби", мешки 20 кг.
Способы оплаты (method): ${AI_PAY_METHODS.join(", ")}.
Категории расходов (category): ${AI_EXPENSE_CATS.join(", ")}.

КЛИЕНТЫ (сопоставляй нечётко — по имени, организации, части адреса, с опечатками, латиница=кириллица):
${clientLines}

ОСТАТКИ СКЛАДА:
${stockLines}

ДОЛГИ КЛИЕНТОВ (уже с учётом внесённых оплат):
${debtLines}

ВОДИТЕЛИ/РАБОЧИЕ:
${driverLines}

Касса (подотчёт) сейчас: остаток ${aiFmt(cashBal)} тг.

ФОРМАТ ОТВЕТА — один JSON-объект:
{
  "kind": "action" | "answer" | "clarify",
  "text": "для answer или clarify — короткий ответ/уточняющий вопрос на русском",
  "action": "create_order | add_payment | cashbox | add_expense | add_truck | mark_paid",
  "params": { ... },
  "summary": "человекочитаемое описание того, ЧТО будет сделано (для карточки подтверждения), на русском",
  "warn": "предупреждение если что-то неточно (клиента нет в базе, цена не найдена и т.п.), иначе пустая строка"
}

ПРАВИЛА:
- Если это ВОПРОС (сколько долг, что на складе, остаток кассы, кто должен) — kind:"answer", ответь кратко по данным выше.
- Если данных не хватает для действия (не ясен клиент/сумма/что именно) — kind:"clarify" с конкретным вопросом.
- Иначе kind:"action" с одним из действий:

create_order (создать заявку): params { "clientId":"id или пустая строка", "clientName":"точное имя из списка", "date":"YYYY-MM-DD", "note":"", "trial":false, "positions":[{"brand":"","grade":"","bag_kg":50,"bags":10,"price_per_kg":0}] }
  • Дата: день недели → ближайшая будущая с этим днём; "завтра"=${tomorrow}; "сегодня"=${today}; не указана → завтра (${tomorrow}).
  • Если сорт/бренд/фасовка не названы — бери из «обычно»/прайса клиента. Цену бери из прайса клиента для этой позиции.
  • Если цена в прайсе не найдена и это НЕ проба — kind:"clarify", спроси цену.
  • "на пробу"/"бесплатно"/"тест" → trial:true, цены 0.
  • Клиента нет в списке → clientId:"" , warn:"клиента нет в базе — заявка создастся по имени".

add_payment (клиент внёс деньги в счёт долга): params { "clientId":"", "clientName":"", "amount":100000, "method":"Наличные", "date":"${today}", "note":"" }
  • Способ не указан → "Наличные". Дата не указана → сегодня.

cashbox (касса — приход/трата подотчётных денег): params { "dir":"in"|"out", "amount":5000, "date":"${today}", "note":"на что / от кого" }
  • "потратил/расход/купил" → dir:"out". "дали/приход/получил" → dir:"in". Дата не указана → сегодня.

add_expense (расход КОМПАНИИ, не касса): params { "category":"Прочее", "amount":50000, "date":"${today}", "note":"" }
  • Используй, если явно про расход компании (аренда, зарплата, грузчики, фура). «расход с кассы» — это НЕ сюда, это action cashbox с dir:"out".

add_truck (приедет фура/поставка муки на склад): params { "date":"YYYY-MM-DD", "driver_name":"", "car_number":"", "price":0, "note":"", "items":[{"brand":"","grade":"","bag_kg":50,"kg":20000}] }
  • Дата — когда приедет. items — что везёт (в КГ). Если позиции не названы — items:[] и warn:"состав фуры не указан".

mark_paid (отметить конкретную отгрузку клиента оплаченной за дату): params { "clientId":"", "clientName":"", "date":"YYYY-MM-DD", "method":"Наличные" }
  • Только если пользователь явно про оплату за конкретную дату отгрузки. Для «внёс сумму в счёт долга» используй add_payment.

summary всегда заполняй понятной фразой с ключевыми числами. Верни только JSON.

ЗАДАЧА ПОЛЬЗОВАТЕЛЯ: "${String(message).replace(/"/g, "'").slice(0, 800)}"`;

  const r = await fetch("https://api.anthropic.com/v1/messages", {
    method: "POST",
    headers: { "content-type": "application/json", "x-api-key": key, "anthropic-version": "2023-06-01" },
    body: JSON.stringify({ model: "claude-sonnet-5", max_tokens: 4000, messages: [{ role: "user", content: prompt }] }),
  });
  const data = await r.json();
  if (!r.ok) return { error: data?.error?.message || "Ошибка Anthropic API" };
  let raw = (data.content || []).map(b => b.text || "").join("").replace(/```json|```/g, "").trim();
  const first = raw.indexOf("{"), last = raw.lastIndexOf("}");
  if (first > 0 || last < raw.length - 1) raw = raw.slice(first, last + 1);
  let result;
  try { result = JSON.parse(raw); } catch { return { error: "Не смог разобрать задачу — переформулируй попроще.", raw: debug ? raw : undefined }; }
  return { result, raw: debug ? raw : undefined, stop_reason: data.stop_reason };
}
