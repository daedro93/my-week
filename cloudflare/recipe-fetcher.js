/*
 * My Week recipe fetcher: a tiny Cloudflare Worker.
 *
 * The app sends it a recipe page's address. It opens the page, finds the recipe that the site
 * publishes for Google (schema.org "Recipe" data), and sends back only that recipe:
 * name, ingredients, steps, servings and times. It never returns the page itself, so it is
 * useless as a general web proxy, and it only answers your app (ALLOWED_ORIGINS).
 *
 * Paste this whole file into your Worker in the Cloudflare dashboard, then Deploy.
 */
const ALLOWED_ORIGINS = [
  'https://daedro93.github.io',   // the live app
  'http://localhost:8000',        // testing on your computer
  'http://127.0.0.1:8000'
];
const MAX_PAGE = 4_000_000;       // read at most ~4 MB of a page

export default {
  async fetch(request) {
    const origin = request.headers.get('Origin') || '';
    const allowed = ALLOWED_ORIGINS.includes(origin);
    const headers = {
      'Access-Control-Allow-Origin': allowed ? origin : ALLOWED_ORIGINS[0],
      'Access-Control-Allow-Methods': 'GET, OPTIONS',
      'Vary': 'Origin',
      'Content-Type': 'application/json; charset=utf-8',
      'Cache-Control': 'no-store'
    };
    const reply = (body, status = 200) => new Response(JSON.stringify(body), { status, headers });

    if (request.method === 'OPTIONS') return new Response(null, { status: 204, headers });
    if (request.method !== 'GET') return reply({ error: 'method' }, 405);
    if (!allowed) return reply({ error: 'not allowed' }, 403);

    let target;
    try { target = new URL(new URL(request.url).searchParams.get('url') || ''); } catch { return reply({ error: 'bad address' }, 400); }
    if (target.protocol !== 'https:' && target.protocol !== 'http:') return reply({ error: 'bad address' }, 400);

    let res;
    try {
      res = await fetch(target.toString(), {
        redirect: 'follow',
        headers: {
          'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0 Safari/537.36',
          'Accept': 'text/html,application/xhtml+xml',
          'Accept-Language': 'en-US,en;q=0.9,es;q=0.8'
        }
      });
    } catch { return reply({ error: 'could not open the page' }, 502); }
    if (!res.ok) return reply({ error: 'the page answered ' + res.status }, 502);
    if (!/html/i.test(res.headers.get('content-type') || '')) return reply({ error: 'not a web page' }, 415);

    let html = await res.text();
    if (html.length > MAX_PAGE) html = html.slice(0, MAX_PAGE);

    const recipe = findRecipe(html);
    if (!recipe) return reply({ error: 'no recipe found on this page', title: pageTitle(html) }, 404);
    return reply({ recipe: clean(recipe, res.url || target.toString()) });
  }
};

// ---------- find the schema.org Recipe in the page's JSON-LD blocks ----------
function findRecipe(html) {
  const re = /<script[^>]+type=["']?application\/ld\+json["']?[^>]*>([\s\S]*?)<\/script>/gi;
  let m;
  while ((m = re.exec(html))) {
    let data;
    try { data = JSON.parse(m[1].trim().replace(/^<!\[CDATA\[|\]\]>$/g, '')); } catch { continue; }
    const r = walk(data, 0);
    if (r) return r;
  }
  return null;
}
function isRecipe(o) {
  const t = o && o['@type'];
  return t === 'Recipe' || (Array.isArray(t) && t.includes('Recipe'));
}
function walk(o, depth) {
  if (!o || typeof o !== 'object' || depth > 6) return null;
  if (Array.isArray(o)) { for (const x of o) { const r = walk(x, depth + 1); if (r) return r; } return null; }
  if (isRecipe(o)) return o;
  if (o['@graph']) return walk(o['@graph'], depth + 1);
  if (o.mainEntity) return walk(o.mainEntity, depth + 1);
  return null;
}

// ---------- tidy the recipe into plain text ----------
function text(s) {
  return String(s == null ? '' : s)
    .replace(/<[^>]*>/g, ' ')
    .replace(/&nbsp;/gi, ' ').replace(/&amp;/gi, '&').replace(/&quot;/gi, '"').replace(/&apos;|&#39;|&#x27;/gi, "'")
    .replace(/&lt;/gi, '<').replace(/&gt;/gi, '>')
    .replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(+n))
    .replace(/&#x([0-9a-f]+);/gi, (_, n) => String.fromCodePoint(parseInt(n, 16)))
    .replace(/\s+/g, ' ').trim();
}
function minutes(iso) { // "PT1H30M" -> 90
  const m = /^P(?:(\d+)D)?T?(?:(\d+)H)?(?:(\d+)M)?/i.exec(String(iso || ''));
  if (!m) return 0;
  return (+m[1] || 0) * 1440 + (+m[2] || 0) * 60 + (+m[3] || 0);
}
function steps(ins) {
  const out = [];
  const add = (x, section) => {
    if (!x) return;
    if (typeof x === 'string') { text(x).split(/\n+/).forEach(t => t && out.push(t)); return; }
    if (Array.isArray(x)) { x.forEach(y => add(y, section)); return; }
    const type = x['@type'];
    if (type === 'HowToSection' || (Array.isArray(type) && type.includes('HowToSection')) || x.itemListElement) {
      const name = text(x.name);
      if (name) out.push(name + ':');
      add(x.itemListElement, name);
      return;
    }
    const t = text(x.text || x.name || x.description);
    if (t) out.push(t);
  };
  add(ins);
  return out.slice(0, 80);
}
function clean(r, url) {
  const yieldv = Array.isArray(r.recipeYield) ? r.recipeYield.find(y => /\D/.test(String(y))) || r.recipeYield[0] : r.recipeYield;
  return {
    name: text(r.name).slice(0, 120),
    description: text(r.description).slice(0, 600),
    servings: text(yieldv).slice(0, 40),
    totalMinutes: minutes(r.totalTime) || (minutes(r.prepTime) + minutes(r.cookTime)),
    ingredients: (Array.isArray(r.recipeIngredient) ? r.recipeIngredient : r.ingredients || []).map(text).filter(Boolean).slice(0, 80),
    steps: steps(r.recipeInstructions),
    source: url
  };
}
function pageTitle(html) { const m = /<title[^>]*>([\s\S]*?)<\/title>/i.exec(html); return m ? text(m[1]).slice(0, 120) : ''; }
