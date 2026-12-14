// "Radio": pick songs related to what's playing, like the autoplay in streaming apps.
// Everything comes from this library and this listener, with no online service:
//  - what you listen to: songs you finish after each other (and skip after each other),
//    how often a song is finished or skipped, and when it was last played;
//  - your playlists: songs (and artists) that share a playlist belong together;
//  - the files: same artist, same genre, close release year, nearby folders.
// Pure functions (no DOM, no network) so they can be tested: tests/radio.test.mjs.

// ---- listening memory: { s: { id: [plays, skips, lastPlayedMs] }, t: { "a>b": score } }
export const emptyMemory = () => ({ s: {}, t: {} });
const MAX_PAIRS = 30000;

// outcome: "play" (listened to most of it) or "skip" (moved on in the first 30 seconds).
// prevId: the song before it, only if that one was played (not skipped).
export function recordListen(mem, prevId, id, outcome, now = Date.now()) {
  const s = (mem.s[id] ||= [0, 0, 0]);
  if (outcome === "play") { s[0]++; s[2] = now; } else s[1]++;
  if (prevId && prevId !== id) {
    const k = `${prevId}>${id}`;
    const v = (mem.t[k] || 0) + (outcome === "play" ? 1 : -1);
    if (v) mem.t[k] = Math.max(-3, Math.min(10, v)); else delete mem.t[k];
  }
  const keys = Object.keys(mem.t);
  if (keys.length > MAX_PAIRS) {
    keys.sort((a, b) => Math.abs(mem.t[a]) - Math.abs(mem.t[b]));
    for (const k of keys.slice(0, keys.length - MAX_PAIRS * 0.8)) delete mem.t[k];
  }
}

// ---- normalising tags
const norm = (s) => (s || "").toLowerCase().normalize("NFKD").replace(/[̀-ͯ]/g, "").replace(/[^\p{L}\p{N}]+/gu, " ").trim();
// "Artist feat. Other", "A & B", "A, B" -> "artist" (the main artist).
export const artistKey = (t) => norm((t.albumArtist && !/various/i.test(t.albumArtist) ? t.albumArtist : t.artist || "")
  .split(/\s+(?:feat\.?|ft\.?|featuring|with|x|vs\.?)\s+|[,;&/]/i)[0]);
export const genreKeys = (t) => (t.genre || "").split(/[,;/|]/).map(norm).filter((g) => g && g !== "other" && g !== "unknown");
const segs = (t) => (t.folder || "").split("/").filter(Boolean);
const albumKey = (t) => `${norm(t.album)}|${artistKey(t)}`;


// Genre families, so "Ghetto Zouk", "Kizomba" and "Semba" (or "Hard Rock" and "Indie") count as close.
// Matched on whole words of the normalised genre; phrases ("afro house") before single words ("house").
const FAMILIES = Object.entries({
  lusoafro: "kizomba,semba,kuduro,zouk,ghetto zouk,tarraxinha,tarraxo,coladeira,funana,morna,batida,marrabenta,kazukuta,rebita,cabo love",
  afro: "afrobeat,afrobeats,afropop,afro pop,afro house,amapiano,highlife,gqom,bongo flava,ndombolo,soukous,makossa,coupe decale,african,afro",
  brazil: "mpb,samba,pagode,sertanejo,forro,axe,bossa nova,funk carioca,funk brasileiro,baile funk,arrocha,piseiro,brasil,brazilian,brasileira",
  latin: "reggaeton,salsa,bachata,merengue,cumbia,tango,bolero,ranchera,regional mexicano,dembow,latin,latino,urbano",
  reggae: "reggae,dancehall,ska,dub",
  hiphop: "hip hop,hiphop,rap,trap,drill,grime,r b,rnb,randb,neo soul,soul,funk,urban",
  electronic: "electronic,electronica,edm,house,techno,trance,dance,dubstep,drum and bass,drum n bass,dnb,electro,club,disco",
  rock: "rock,metal,punk,grunge,indie,alternative,emo,hardcore",
  pop: "pop,k pop,j pop,synthpop",
  jazz: "jazz,blues,swing,bebop",
  classical: "classical,classica,opera,orchestral,baroque,symphony,soundtrack",
  country: "country,folk,bluegrass,americana",
  gospel: "gospel,christian,worship,louvor,religious,religioso",
  world: "fado,flamenco,world",
}).flatMap(([f, list]) => list.split(",").map((p) => [f, ` ${p} `]))
  .sort((p, q) => q[1].split(" ").length - p[1].split(" ").length); // longer phrases first
const famCache = new Map();
export function genreFamily(g) {
  let f = famCache.get(g);
  if (f === undefined) famCache.set(g, (f = FAMILIES.find(([, p]) => ` ${g} `.includes(p))?.[0] || ""));
  return f;
}
const STOP = new Set(["music", "musica", "and", "the", "de", "da", "do", "of", "new", "old", "classic", "other"]);
const words = (gs) => gs.flatMap((g) => g.split(" ")).filter((w) => w.length > 2 && !STOP.has(w));
// How close two songs' genres are (0 when one has none).
function genreScore(gs, gc) {
  if (!gs.length || !gc.length) return 0;
  if (gs[0] === gc[0]) return 1.5;
  if (gs.some((g) => gc.includes(g))) return 1.1;
  const fs = new Set(gs.map(genreFamily).filter(Boolean));
  if (gc.some((g) => fs.has(genreFamily(g)))) return 0.9;
  const ws = new Set(words(gs));
  if (words(gc).some((w) => ws.has(w))) return 0.7;
  return -0.6;
}

// ---- index of the library, rebuilt when the library changes
export function buildIndex(tracks) {
  const add = (m, k, id) => { if (!k) return; let a = m.get(k); if (!a) m.set(k, (a = [])); a.push(id); };
  const byArtist = new Map(), byGenre = new Map(), byFamily = new Map(), byFolder = new Map(), byParent = new Map();
  const byId = new Map(), gen = new Map(), art = new Map(), artistGenres = new Map();
  for (const t of tracks) {
    const a = artistKey(t), g = genreKeys(t)[0];
    art.set(t.id, a);
    if (g) { let m = artistGenres.get(a); if (!m) artistGenres.set(a, (m = new Map())); m.set(g, (m.get(g) || 0) + 1); }
  }
  // Songs without a genre tag borrow their artist's most common genre.
  const artistGenre = new Map([...artistGenres].map(([a, m]) => [a, [...m].sort((p, q) => q[1] - p[1])[0][0]]));
  let root = null; // folders every song is inside (the music folder itself): not a sign of being related
  for (const t of tracks) {
    byId.set(t.id, t);
    const a = art.get(t.id);
    add(byArtist, a, t.id);
    const own = genreKeys(t), g = own.length ? own : artistGenre.has(a) ? [artistGenre.get(a)] : [];
    gen.set(t.id, g);
    for (const k of g) add(byGenre, k, t.id);
    for (const f of new Set(g.map(genreFamily).filter(Boolean))) add(byFamily, f, t.id);
    const p = segs(t);
    add(byFolder, p.join("/"), t.id);
    if (p.length > 1) add(byParent, p.slice(0, -1).join("/"), t.id);
    if (!root) root = p.slice();
    else { let i = 0; while (i < root.length && i < p.length && root[i] === p[i]) i++; root.length = i; }
  }
  return { tracks, byId, byArtist, byGenre, byFamily, byFolder, byParent, gen, root: root ? root.length : 0 };
}

// Artists that belong together: they share playlists, or you play one after the other.
export function artistLinks(index, playlists, mem) {
  const links = new Map();
  const bump = (a, b, w) => {
    if (!a || !b || a === b) return;
    for (const [x, y] of [[a, b], [b, a]]) {
      let m = links.get(x); if (!m) links.set(x, (m = new Map()));
      m.set(y, (m.get(y) || 0) + w);
    }
  };
  for (const p of Object.values(playlists || {})) {
    const arts = [...new Set(p.songs.map((id) => index.byId.get(id)).filter(Boolean).map(artistKey))].slice(0, 60);
    const w = arts.length > 1 ? 2 / arts.length : 0;
    for (let i = 0; i < arts.length; i++) for (let j = i + 1; j < arts.length; j++) bump(arts[i], arts[j], w);
  }
  for (const [k, v] of Object.entries(mem.t)) {
    if (v <= 0) continue;
    const [a, b] = k.split(">").map((id) => index.byId.get(id));
    if (a && b) bump(artistKey(a), artistKey(b), 0.4 * v);
  }
  return links;
}

const sample = (arr, n, rand) => {
  if (!arr || arr.length <= n) return arr || [];
  const out = new Set();
  while (out.size < n) out.add(arr[Math.floor(rand() * arr.length)]);
  return [...out];
};


// How related candidate c is to seed song s (0 = nothing in common).
function related(s, c, ctx) {
  let x = 0;
  const as = artistKey(s), ac = artistKey(c);
  if (as && as === ac) x += 1.2;
  else x += 2 * Math.min(1, ctx.links.get(as)?.get(ac) || 0);
  x += genreScore(ctx.gen.get(s.id) || genreKeys(s), ctx.gen.get(c.id) || genreKeys(c));
  if (s.year && c.year) { const d = Math.abs(s.year - c.year); x += d <= 3 ? 0.6 : d <= 8 ? 0.3 : 0; }
  const ps = segs(s), pc = segs(c);
  let common = 0;
  while (common < ps.length && common < pc.length && ps[common] === pc[common]) common++;
  x += 0.4 * Math.min(Math.max(0, common - ctx.root), 3);
  const pair = ctx.mem.t[`${s.id}>${c.id}`] || 0;
  x += pair > 0 ? 2.5 * Math.min(1, pair / 2) : 0.8 * pair;
  const together = ctx.inLists.get(s.id);
  if (together) for (const pl of ctx.inLists.get(c.id) || []) if (together.has(pl)) x += pl === ctx.fav ? 0.5 : 1.5;
  return x;
}
// A song counts as related only with real evidence: same or close genre, artist, playlist,
// album folder, or listening history. A close year alone isn't enough.
const RELATED = 0.85;

// Pick up to `count` songs that follow on from `seedIds` (most recent first).
// exclude: ids not to pick (already queued / just played).
// Returns fewer than `count` rather than unrelated songs (at least 5 if the library has them);
// autoplay then carries on from the last songs played.
export function pickRadio({ index, seedIds, playlists = {}, mem = emptyMemory(), exclude = new Set(),
  count = 10, fav = "fav", now = Date.now(), rand = Math.random, links }) {
  const seeds = seedIds.map((id) => index.byId.get(id)).filter(Boolean).slice(0, 3);
  if (!seeds.length || !index.tracks.length) return [];
  links ||= artistLinks(index, playlists, mem);
  const inLists = new Map();
  for (const [pid, p] of Object.entries(playlists)) for (const id of p.songs) {
    let s = inLists.get(id); if (!s) inLists.set(id, (s = new Set())); s.add(pid);
  }
  const ctx = { links, mem, inLists, fav, gen: index.gen || new Map(), root: index.root || 0 };

  // Gather candidates instead of scoring the whole library (stays fast with 50,000+ songs).
  const cand = new Set();
  const take = (ids, n) => { for (const id of sample(ids, Math.round(n), rand)) cand.add(id); };
  const gather = (s, k) => {
    const a = artistKey(s);
    take(index.byArtist.get(a), 80 * k);
    const near = [...(links.get(a) || [])].sort((p, q) => q[1] - p[1]).slice(0, 15);
    for (const [b] of near) take(index.byArtist.get(b), 40 * k);
    const g = ctx.gen.get(s.id) || genreKeys(s);
    for (const x of g) take(index.byGenre.get(x), 250 * k);
    for (const f of new Set(g.map(genreFamily).filter(Boolean))) take(index.byFamily?.get(f), 200 * k);
    const p = segs(s);
    take(index.byFolder.get(p.join("/")), 60 * k);
    if (p.length > 1) take(index.byParent.get(p.slice(0, -1).join("/")), 200 * k);
    for (const key of Object.keys(mem.t)) if (key.startsWith(`${s.id}>`) && mem.t[key] > 0) cand.add(key.slice(s.id.length + 1));
    for (const pid of inLists.get(s.id) || []) take(playlists[pid].songs, (pid === fav ? 60 : 150) * k);
  };
  // Each seed: [song, weight in the score, weight when deciding "related"]. The song playing counts most.
  const from = seeds.map((s, i) => [s, [1, 0.6, 0.35][i], [1, 0.8, 0.6][i]]);
  seeds.forEach((s) => gather(s, 1));
  take(index.tracks.map((t) => t.id), 150); // a little discovery (still has to be related)
  const skip = new Set([...exclude, ...seeds.map((s) => s.id)]);

  const rate = () => {
    const good = [], rest = [];
    for (const id of cand) {
      if (skip.has(id)) continue;
      const c = index.byId.get(id);
      if (!c) continue;
      let x = 0, best = 0;
      for (const [s, w, g] of from) {
        if (s === c) continue;
        const r = related(s, c, ctx);
        x += w * r;
        best = Math.max(best, g * r);
      }
      const [plays = 0, skips = 0, last = 0] = mem.s[id] || [];
      x += 0.3 * Math.log2(1 + plays);
      if (plays + skips >= 2) x -= 2 * (skips / (plays + skips));
      if (last && now - last < 3 * 3600e3) x -= 2; // heard in the last 3 hours
      x += rand() * 0.3; // so each radio is a bit different
      (best >= RELATED ? good : rest).push([x, c]);
    }
    good.sort((p, q) => q[0] - p[0]);
    rest.sort((p, q) => q[0] - p[0]);
    return [good, rest];
  };
  let [good, rest] = rate();
  // Not many related songs (a small genre, songs without tags): also follow the best related
  // songs by other artists, like a radio of related songs, instead of filling up at random.
  if (good.length && good.length < count * 3) {
    const seen = new Set(seeds.map(artistKey));
    for (const [, c] of good) {
      const a = artistKey(c);
      if (seen.has(a)) continue;
      seen.add(a);
      from.push([c, 0.3, 0.75]);
      gather(c, 0.5);
      if (from.length >= seeds.length + 4) break;
    }
    if (from.length > seeds.length) [good, rest] = rate();
  }

  // Choose from the best ones, mixing artists and albums like a good DJ.
  const out = [], artistCount = new Map(), albumCount = new Map();
  let lastArtist = artistKey(seeds[0]);
  // Shortlist the best songs, but only a few per artist, so one artist can't crowd out the rest.
  const shortlist = (scored) => {
    const pool = [], perArtist = new Map(), cap = Math.max(3, Math.ceil(count / 4));
    for (const [, c] of scored) {
      const a = artistKey(c), n = perArtist.get(a) || 0;
      if (n >= cap) continue;
      perArtist.set(a, n + 1);
      pool.push(c);
      if (pool.length >= Math.max(60, count * 4)) break;
    }
    return pool;
  };
  // Each pick takes the best song that keeps the mix varied; rules relax only if nothing fits.
  const perRadio = Math.max(2, Math.ceil(count / 10)); // songs per artist: 2 in 10, 3 in 30
  const fits = (c, strict) => {
    const a = artistKey(c);
    if (strict >= 1 && a === lastArtist) return false; // never the same artist twice in a row
    return strict < 2 || ((artistCount.get(a) || 0) < perRadio && (albumCount.get(albumKey(c)) || 0) < 2);
  };
  const fill = (pool, loosest, upTo) => {
    while (out.length < upTo && pool.length) {
      let i = -1;
      for (let strict = 2; strict >= loosest && i < 0; strict--) i = pool.findIndex((c) => fits(c, strict));
      if (i < 0) return;
      const [c] = pool.splice(i, 1);
      const a = artistKey(c), al = albumKey(c);
      out.push(c.id);
      artistCount.set(a, (artistCount.get(a) || 0) + 1);
      albumCount.set(al, (albumCount.get(al) || 0) + 1);
      lastArtist = a;
    }
  };
  const pool = shortlist(good), least = Math.min(count, 5);
  fill(pool, 1, count);
  fill(pool, 0, least); // a tiny library: allow the same artist twice in a row
  if (out.length < least) fill(shortlist(rest), 0, least); // nothing related at all: closest songs
  return out;
}

// Add up listening memories from several devices of the same account (each device keeps
// its own section in OneDrive, so nothing is counted twice or lost). Ignores malformed parts.
export function combineMemories(mems) {
  const out = emptyMemory();
  for (const m of mems) {
    if (!m || typeof m.s !== "object" || typeof m.t !== "object" || !m.s || !m.t) continue;
    for (const [id, v] of Object.entries(m.s)) {
      if (!Array.isArray(v)) continue;
      const o = (out.s[id] ||= [0, 0, 0]);
      o[0] += Number(v[0]) || 0;
      o[1] += Number(v[1]) || 0;
      o[2] = Math.max(o[2], Number(v[2]) || 0);
    }
    for (const [k, v] of Object.entries(m.t)) if (Number.isFinite(v)) out.t[k] = (out.t[k] || 0) + v;
  }
  for (const k of Object.keys(out.t)) out.t[k] = Math.max(-3, Math.min(10, out.t[k]));
  return out;
}
