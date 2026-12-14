// Run with: node tests/radio.test.mjs
import assert from "node:assert/strict";
import { buildIndex, pickRadio, recordListen, emptyMemory, artistKey } from "../radio.js";

let seed = 1;
const rand = () => ((seed = (seed * 16807) % 2147483647) / 2147483647);

const T = (id, artist, genre, folder, year = 2000, album = "A") => ({ id, title: id, artist, genre, folder, year, album });
const tracks = [
  T("r1", "Rocky", "Rock", "Rock/Rocky/A"), T("r2", "Rocky", "Rock", "Rock/Rocky/A"), T("r3", "Rocky", "Rock", "Rock/Rocky/B", 2001, "B"),
  T("s1", "Stone", "Rock", "Rock/Stone/X", 2002, "X"), T("s2", "Stone", "Rock", "Rock/Stone/X", 2002, "X"),
  T("j1", "Jazzy", "Jazz", "Jazz/Jazzy/J", 1960, "J"), T("j2", "Jazzy", "Jazz", "Jazz/Jazzy/J", 1960, "J"),
  T("p1", "Poppy", "Pop", "Pop/Poppy/P", 2015, "P"), T("p2", "Poppy feat. Rocky", "Pop", "Pop/Poppy/P", 2015, "P"),
];
const index = buildIndex(tracks);

// Main artist ignores featured guests.
assert.equal(artistKey(tracks[8]), "poppy");

// From a rock song: rock songs come first, never the seed itself, artists alternate.
const picks = pickRadio({ index, seedIds: ["r1"], count: 4, rand });
assert.ok(!picks.includes("r1"));
assert.ok(["r2", "r3", "s1", "s2"].includes(picks[0]) && ["r2", "r3", "s1", "s2"].includes(picks[1]), picks.join());
assert.ok(picks.slice(0, 2).every((id) => index.byId.get(id).genre === "Rock"), picks.join());

// Excluded songs are never picked.
assert.ok(!pickRadio({ index, seedIds: ["r1"], exclude: new Set(["r2", "s1"]), count: 5, rand }).some((id) => id === "r2" || id === "s1"));

// Listening teaches it: after you often play j1 right after r1, j1 comes up from r1.
const mem = emptyMemory();
for (let i = 0; i < 4; i++) recordListen(mem, "r1", "j1", "play", 0);
assert.equal(mem.t["r1>j1"], 4);
assert.ok(pickRadio({ index, seedIds: ["r1"], mem, count: 3, rand }).includes("j1"));

// Skips teach it too: a song you always skip sinks.
const mem2 = emptyMemory();
for (let i = 0; i < 5; i++) recordListen(mem2, null, "r2", "skip");
const p2 = pickRadio({ index, seedIds: ["r1"], mem: mem2, count: 3, rand });
assert.ok(!p2.includes("r2"), p2.join());

// Playlists link songs: p1 shares a playlist with r1, so it comes up despite another genre.
const playlists = { x: { name: "Mix", songs: ["r1", "p1"], updated: 1 } };
assert.ok(pickRadio({ index, seedIds: ["r1"], playlists, count: 3, rand }).includes("p1"));

// Works without genres, years or folders (plain filenames), and with unknown ids.
const bare = buildIndex([{ id: "a", artist: "X" }, { id: "b", artist: "X" }, { id: "c", artist: "Y" }]);
assert.equal(pickRadio({ index: bare, seedIds: ["a"], count: 5, rand }).length, 2);
assert.deepEqual(pickRadio({ index: bare, seedIds: ["nope"], count: 5, rand }), []);

// Big library stays fast.
const big = buildIndex(Array.from({ length: 55000 }, (_, i) => T(`b${i}`, `Artist ${i % 400}`, ["Rock", "Pop", "Jazz"][i % 3], `G${i % 3}/Artist ${i % 400}/Al${i % 4000}`, 1970 + (i % 50), `Al${i % 4000}`)));
const t0 = performance.now();
const bigPicks = pickRadio({ index: big, seedIds: ["b5"], count: 10, rand });
const ms = performance.now() - t0;
assert.equal(bigPicks.length, 10);
assert.ok(ms < 60, `took ${ms.toFixed(1)} ms`);
// Mixed artists: no artist twice in a row.
for (let i = 1; i < bigPicks.length; i++) assert.notEqual(big.byId.get(bigPicks[i]).artist, big.byId.get(bigPicks[i - 1]).artist);

console.log(`radio tests passed (55k library: ${ms.toFixed(1)} ms)`);

// One prolific artist can't take over a long radio (demo-like library: 120 songs per artist).
{
  const lib = buildIndex(Array.from({ length: 6000 }, (_, i) => {
    const artist = `Artist ${Math.floor(i / 120) + 1}`;
    return T(`d${i}`, artist, ["Rock", "Pop", "Jazz", "Electronic", "Hip-Hop"][Math.floor(i / 120) % 5], `${artist}/Album ${Math.floor(i / 12) + 1}`, 1970 + (Math.floor(i / 12) % 55), `Album ${Math.floor(i / 12) + 1}`);
  }));
  const r = pickRadio({ index: lib, seedIds: ["d0"], count: 30, rand });
  const counts = {};
  for (const id of r) counts[lib.byId.get(id).artist] = (counts[lib.byId.get(id).artist] || 0) + 1;
  assert.equal(r.length, 30);
  assert.ok(Math.max(...Object.values(counts)) <= 8, JSON.stringify(counts));
  assert.ok(Object.keys(counts).length >= 5, JSON.stringify(counts));
  // Same genre as the seed (Rock) dominates.
  assert.ok(r.filter((id) => lib.byId.get(id).genre === "Rock").length >= 20, r.map((id) => lib.byId.get(id).genre).join());
  console.log("radio variety:", JSON.stringify(counts));
}

// Phone + laptop of one account: counts add up, latest play wins, junk is ignored.
{
  const { combineMemories } = await import("../radio.js");
  const phone = { s: { a: [2, 1, 100] }, t: { "a>b": 2, "b>c": -2 } };
  const laptop = { s: { a: [1, 0, 300], b: [1, 0, 50] }, t: { "a>b": 1, "b>c": -2 } };
  const all = combineMemories([phone, laptop, null, { s: "x", t: 1 }, { s: { z: "bad" }, t: { q: "nan" } }]);
  assert.deepEqual(all.s.a, [3, 1, 300]);
  assert.deepEqual(all.s.b, [1, 0, 50]);
  assert.equal(all.t["a>b"], 3);
  assert.equal(all.t["b>c"], -3); // capped
  assert.equal(all.s.z, undefined);
  assert.equal(all.t.q, undefined);
  console.log("combine tests passed");
}

// A small genre in a big library (everything inside one "Music" folder): the radio stays in
// that kind of music and ends early instead of filling up with random songs.
{
  const { buildIndex: bi, pickRadio: pr } = await import(process.env.RADIO || "../radio.js");
  const kiz = [
    ...["Kizomba", "Kizomba", "Kizomba"].map((g, i) => T(`k-a${i}`, "Kiz A", g, "Music/Kiz A", 2015, "KA")),
    ...[0, 1, 2, 3, 4].map((i) => T(`k-b${i}`, "Zouk B", "Ghetto Zouk", "Music/Zouk B", 2016, `ZB${i}`)),
    ...[0, 1, 2, 3].map((i) => T(`k-c${i}`, "Semba C", "Semba", "Music/Semba C", 2014, `SC${i}`)),
    ...[0, 1, 2].map((i) => T(`k-d${i}`, "Kiz D", "Kizomba/Zouk", "Music/Kiz D", 2017, `KD${i}`)),
    T("k-e0", "Kiz E", "Kizomba", "Music/Kiz E", 2016, "KE"), // Kiz E's other songs have no genre tag
    ...[1, 2, 3].map((i) => T(`k-e${i}`, "Kiz E", "", "Music/Kiz E", 2016, `KE${i}`)),
  ];
  const others = Array.from({ length: 4000 }, (_, i) => T(`x${i}`, `Band ${i % 200}`, ["Rock", "Pop", "Jazz", "Hip-Hop"][i % 4], `Music/Band ${i % 200}`, 2015, `B${i % 800}`));
  const lib = bi([...kiz, ...others]);
  const r = pr({ index: lib, seedIds: ["k-a0"], count: 30, rand });
  const off = r.filter((id) => id.startsWith("x"));
  assert.ok(r.length >= 10, `only ${r.length}`);
  assert.equal(off.length, 0, `unrelated: ${off.map((id) => lib.byId.get(id).genre).join()}`);
  assert.ok(r.some((id) => id.startsWith("k-e") && id !== "k-e0"), "untagged songs of a kizomba artist count as kizomba");
  console.log(`small genre: ${r.length} related, 0 random`);
}
