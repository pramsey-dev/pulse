/* Every 10 minutes, ask for this month's and next month's open times for each meeting type,
   so the cached copies behind /api/bk stay fresh and visitors never hit a cold cache. */
const pad = n => String(n).padStart(2, "0");
const ymd = d => `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
function range(y, m) { // same range the booking page requests: day before the 1st to day after the last
  const from = new Date(Date.UTC(y, m, 0)), to = new Date(Date.UTC(y, m + 1, 1));
  return [ymd(from), ymd(to)];
}

export default async () => {
  const base = (process.env.URL || "https://pulse.victoriagillespieconsulting.com") + "/api/bk";
  const get = q => fetch(base + "?" + new URLSearchParams(q), { signal: AbortSignal.timeout(28000) }).then(r => r.json()).catch(() => null);
  const t = await get({ fn: "bkPubTypes" });
  const types = (t && t.ok && t.result && t.result.types) || [];
  const now = new Date(), months = [[now.getUTCFullYear(), now.getUTCMonth()], [now.getUTCFullYear(), now.getUTCMonth() + 1]];
  for (const ty of types) for (const [y, m] of months) { const [from, to] = range(y, m); await get({ fn: "bkPubSlots", slug: ty.slug, from, to }); }
  return new Response("ok");
};

export const config = { schedule: "*/10 * * * *" };
