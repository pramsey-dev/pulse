/* Public booking reads (meeting types and open times), served from Netlify's cache so visitors
   don't wait on Google Apps Script. Booking, rescheduling and cancelling still go straight to the script. */
const API = "https://script.google.com/macros/s/AKfycbwX7DVWeyj8A00pKqZJHMZSAUGt0at8B268LG4XGc2HwfmZyyi4bMXMBQ8NE5TW-icd/exec";
const DAY = /^\d{4}-\d{2}-\d{2}$/, SLUG = /^[a-z0-9-]{1,80}$/;

export default async (req) => {
  const u = new URL(req.url), fn = u.searchParams.get("fn");
  let args;
  if (fn === "bkPubTypes") args = [];
  else if (fn === "bkPubSlots") {
    const slug = u.searchParams.get("slug") || "", from = u.searchParams.get("from") || "", to = u.searchParams.get("to") || "";
    if (!SLUG.test(slug) || !DAY.test(from) || !DAY.test(to)) return json({ ok: false, error: "Bad request." }, 400, false);
    args = [slug, from, to];
  } else return json({ ok: false, error: "Not found." }, 404, false);
  try {
    const r = await fetch(API, { method: "POST", body: JSON.stringify({ fn, args }), redirect: "follow", signal: AbortSignal.timeout(25000) });
    const j = await r.json();
    return json(j, 200, !!j.ok);
  } catch (e) {
    return json({ ok: false, error: "The scheduler is busy. Please try again." }, 502, false);
  }
};

function json(body, status, cache) {
  const h = { "Content-Type": "application/json; charset=utf-8", "Cache-Control": "public, max-age=0, must-revalidate" };
  if (cache) { h["Netlify-CDN-Cache-Control"] = "public, durable, s-maxage=120, stale-while-revalidate=900"; h["Netlify-Vary"] = "query=fn|slug|from|to"; }
  else h["Netlify-CDN-Cache-Control"] = "no-store";
  return new Response(JSON.stringify(body), { status, headers: h });
}

export const config = { path: "/api/bk" };
