/**
 * Olivetree Interiors — Closing Desk API (Cloudflare Worker + D1)
 *
 * Secrets (set by the GitHub deploy workflow):
 *   CRM_PIN       PIN shared with Bright + telecaller (header X-Pin)
 *   INGEST_KEY    key for WhatsApp webhooks (?key=...)
 *   META_TOKEN    optional — Page access token, to pull Meta Instant-Form leads
 *   META_PAGE_ID  optional — Facebook Page id that owns the lead forms
 *
 * Routes
 *   GET  /leads                 all leads                         (PIN)
 *   POST /leads   {lead}        create / update one lead          (PIN)
 *   POST /leads/import {leads}  bulk add, dedupe by phone         (PIN)
 *   DELETE /leads/:id                                             (PIN)
 *   POST /ingest?key=..         WhatsApp webhook (Evolution API or WhatsApp Cloud API) or
 *                               generic {name, phone, message, source}
 *   GET  /ingest                WhatsApp Cloud API verify (hub.challenge)
 *   POST /meta/pull             run the Meta lead-form pull now   (PIN)
 * Cron: every 30 min pulls new Meta lead-form leads (if META_TOKEN set).
 */

const CORS = {
  "Access-Control-Allow-Origin": "*",
  "Access-Control-Allow-Methods": "GET,POST,DELETE,OPTIONS",
  "Access-Control-Allow-Headers": "Content-Type,X-Pin",
};
const json = (o, s = 200) =>
  new Response(JSON.stringify(o), { status: s, headers: { "Content-Type": "application/json", ...CORS } });

const normPhone = (p) => {
  let d = String(p || "").replace(/\D/g, "");
  if (d.length > 10 && d.startsWith("91")) d = d.slice(2);
  if (d.length > 10 && d.startsWith("0")) d = d.replace(/^0+/, "");
  return d.slice(-10);
};
const nowIso = () => new Date().toISOString();
const todayIST = () => new Date(Date.now() + 5.5 * 3600e3).toISOString().slice(0, 10);
const uid = () => "L" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);

async function getLeadByPhone(db, phone) {
  const r = await db.prepare("SELECT data FROM leads WHERE phone=?").bind(phone).first();
  return r ? JSON.parse(r.data) : null;
}
async function saveLead(db, lead) {
  lead.updatedAt = nowIso();
  await db
    .prepare("INSERT INTO leads(id,phone,data,updated_at) VALUES(?,?,?,?) ON CONFLICT(id) DO UPDATE SET phone=excluded.phone,data=excluded.data,updated_at=excluded.updated_at")
    .bind(lead.id, lead.phone || null, JSON.stringify(lead), lead.updatedAt)
    .run();
  return lead;
}

/** Add an inbound inquiry, or note a new message on an existing lead. */
async function upsertInbound(db, { name, phone, message, source, adTitle }) {
  phone = normPhone(phone);
  if (phone.length !== 10) return { skipped: "bad phone" };
  const at = nowIso();
  const existing = await getLeadByPhone(db, phone);
  if (existing) {
    existing.history = existing.history || [];
    existing.history.push({ at, by: "WhatsApp", outcome: "Customer messaged", summary: (message || "").slice(0, 300) });
    existing.lastInbound = at;
    if (["Lost", "Not Reachable"].includes(existing.stage)) existing.stage = "Contacted";
    existing.nextFollowUp = todayIST(); // they came back — call today
    existing.flag = "Messaged again";
    await saveLead(db, existing);
    return { updated: existing.id };
  }
  const lead = {
    id: uid(), name: name || "", phone, source: source || "WhatsApp",
    adTitle: adTitle || "", firstMessage: (message || "").slice(0, 500),
    createdAt: at, stage: "New", nextFollowUp: todayIST(), attempts: 0,
    history: [{ at, by: source || "WhatsApp", outcome: "New inquiry", summary: (message || "").slice(0, 300) }],
  };
  await saveLead(db, lead);
  return { created: lead.id };
}

/** Pull Instant-Form leads from every lead form on the Page. */
async function pullMeta(env) {
  if (!env.META_TOKEN || !env.META_PAGE_ID) return { ok: false, error: "META_TOKEN / META_PAGE_ID not set" };
  const G = "https://graph.facebook.com/v21.0/";
  const forms = await (await fetch(`${G}${env.META_PAGE_ID}/leadgen_forms?fields=id,name&limit=100&access_token=${env.META_TOKEN}`)).json();
  if (forms.error) return { ok: false, error: forms.error.message };
  let added = 0;
  const since = Math.floor(Date.now() / 1000) - 3 * 86400;
  for (const f of forms.data || []) {
    const filt = encodeURIComponent(JSON.stringify([{ field: "time_created", operator: "GREATER_THAN", value: since }]));
    const res = await (await fetch(`${G}${f.id}/leads?fields=id,created_time,field_data,ad_name&filtering=${filt}&limit=200&access_token=${env.META_TOKEN}`)).json();
    for (const l of res.data || []) {
      const seen = await env.DB.prepare("SELECT 1 FROM seen_meta_leads WHERE meta_id=?").bind(l.id).first();
      if (seen) continue;
      const fd = {};
      (l.field_data || []).forEach((x) => (fd[x.name] = (x.values || [])[0]));
      const phone = fd.phone_number || fd.phone || fd.mobile || "";
      const name = fd.full_name || fd.name || "";
      const extra = Object.entries(fd).filter(([k]) => !/phone|name|email/i.test(k)).map(([k, v]) => `${k}: ${v}`).join(" · ");
      await upsertInbound(env.DB, { name, phone, message: `Meta form "${f.name}". ${extra}`, source: "Meta Lead Form", adTitle: l.ad_name || f.name });
      await env.DB.prepare("INSERT OR IGNORE INTO seen_meta_leads(meta_id) VALUES(?)").bind(l.id).run();
      added++;
    }
  }
  return { ok: true, added };
}

/** Parse Evolution API (Baileys) or WhatsApp Cloud API webhook bodies. */
function parseWebhook(b) {
  const out = [];
  // Evolution API: { event: "messages.upsert", data: {...} }
  if (b && b.event && b.data) {
    const arr = Array.isArray(b.data) ? b.data : [b.data];
    for (const d of arr) {
      const k = d.key || {};
      if (k.fromMe || !k.remoteJid || !k.remoteJid.endsWith("@s.whatsapp.net")) continue;
      const m = d.message || {};
      const text = m.conversation || (m.extendedTextMessage && m.extendedTextMessage.text) || (m.imageMessage && m.imageMessage.caption) || "";
      const ctx = (m.extendedTextMessage && m.extendedTextMessage.contextInfo) || {};
      const ad = ctx.externalAdReply;
      out.push({ name: d.pushName || "", phone: k.remoteJid.split("@")[0], message: text, source: ad ? "Meta Ad (WhatsApp)" : "WhatsApp", adTitle: ad ? ad.title || "" : "" });
    }
    return out;
  }
  // WhatsApp Cloud API
  if (b && b.entry) {
    for (const e of b.entry) for (const c of e.changes || []) {
      const v = c.value || {};
      const names = {};
      (v.contacts || []).forEach((x) => (names[x.wa_id] = x.profile && x.profile.name));
      for (const m of v.messages || []) {
        const ad = m.referral && m.referral.source_type === "ad";
        out.push({ name: names[m.from] || "", phone: m.from, message: (m.text && m.text.body) || `[${m.type}]`, source: ad ? "Meta Ad (WhatsApp)" : "WhatsApp", adTitle: ad ? m.referral.headline || "" : "" });
      }
    }
    return out;
  }
  // Generic
  if (b && b.phone) out.push({ name: b.name, phone: b.phone, message: b.message, source: b.source || "Manual", adTitle: b.adTitle });
  return out;
}

async function checkPin(req, env) {
  const ip = req.headers.get("CF-Connecting-IP") || "x";
  const now = Date.now();
  const f = await env.DB.prepare("SELECT n,until FROM pin_fails WHERE ip=?").bind(ip).first();
  if (f && f.until > now) return "locked";
  if (req.headers.get("X-Pin") === env.CRM_PIN) {
    if (f) await env.DB.prepare("DELETE FROM pin_fails WHERE ip=?").bind(ip).run();
    return "ok";
  }
  const n = (f ? f.n : 0) + 1;
  await env.DB.prepare("INSERT INTO pin_fails(ip,n,until) VALUES(?,?,?) ON CONFLICT(ip) DO UPDATE SET n=excluded.n,until=excluded.until")
    .bind(ip, n >= 8 ? 0 : n, n >= 8 ? now + 15 * 60e3 : 0).run();
  return "pin";
}

export default {
  async fetch(req, env) {
    const url = new URL(req.url);
    const p = url.pathname.replace(/\/+$/, "");
    if (req.method === "OPTIONS") return new Response(null, { headers: CORS });

    // ---- public webhook ----
    if (p === "/ingest") {
      if (req.method === "GET") {
        if (url.searchParams.get("hub.verify_token") === env.INGEST_KEY) return new Response(url.searchParams.get("hub.challenge") || "");
        return new Response("forbidden", { status: 403 });
      }
      if (url.searchParams.get("key") !== env.INGEST_KEY) return json({ ok: false, error: "key" }, 403);
      let body = {};
      try { body = await req.json(); } catch (e) {}
      const items = parseWebhook(body);
      const results = [];
      for (const it of items) results.push(await upsertInbound(env.DB, it));
      return json({ ok: true, results });
    }
    if (p === "" || p === "/") return json({ ok: true, app: "olivetree-closing-desk" });

    // ---- PIN-protected ----
    const auth = await checkPin(req, env);
    if (auth !== "ok") return json({ ok: false, error: auth }, 401);

    if (p === "/leads" && req.method === "GET") {
      const r = await env.DB.prepare("SELECT data FROM leads").all();
      return json({ ok: true, today: todayIST(), leads: r.results.map((x) => JSON.parse(x.data)) });
    }
    if (p === "/leads" && req.method === "POST") {
      const { lead } = await req.json();
      if (!lead) return json({ ok: false, error: "no lead" }, 400);
      lead.phone = normPhone(lead.phone);
      if (!lead.id) {
        const dup = lead.phone && (await getLeadByPhone(env.DB, lead.phone));
        if (dup) return json({ ok: false, error: "duplicate", lead: dup }, 409);
        lead.id = uid();
        lead.createdAt = lead.createdAt || nowIso();
      }
      try { return json({ ok: true, lead: await saveLead(env.DB, lead) }); }
      catch (e) { return json({ ok: false, error: String(e) }, 400); }
    }
    if (p === "/leads/import" && req.method === "POST") {
      const { leads } = await req.json();
      let added = 0, merged = 0;
      for (const l of leads || []) {
        l.phone = normPhone(l.phone);
        if (l.phone.length !== 10) continue;
        const ex = await getLeadByPhone(env.DB, l.phone);
        if (ex) {
          if (l.notes) { ex.notes = [ex.notes, l.notes].filter(Boolean).join("\n"); }
          for (const k of Object.keys(l)) if (!ex[k] && l[k]) ex[k] = l[k];
          await saveLead(env.DB, ex); merged++;
        } else {
          l.id = uid(); l.createdAt = l.createdAt || nowIso(); l.stage = l.stage || "New";
          l.history = l.history || [{ at: nowIso(), by: "Import", outcome: "Imported", summary: l.notes || "" }];
          await saveLead(env.DB, l); added++;
        }
      }
      return json({ ok: true, added, merged });
    }
    if (p.startsWith("/leads/") && req.method === "DELETE") {
      await env.DB.prepare("DELETE FROM leads WHERE id=?").bind(decodeURIComponent(p.slice(7))).run();
      return json({ ok: true });
    }
    if (p === "/meta/pull" && req.method === "POST") return json(await pullMeta(env));
    return json({ ok: false, error: "not found" }, 404);
  },

  async scheduled(event, env, ctx) {
    ctx.waitUntil(pullMeta(env));
  },
};
