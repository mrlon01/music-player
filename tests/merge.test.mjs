// Run with: node tests/merge.test.mjs
import assert from "node:assert/strict";
import { mergePlaylists } from "../merge.js";

const local = {
  playlists: {
    fav: { name: "Favorites", songs: ["a"], updated: 5 },
    p1: { name: "Road trip", songs: ["a"], updated: 10 },
    p2: { name: "Old", songs: [], updated: 1 },
  },
  deleted: {},
};
const remote = {
  playlists: {
    fav: { name: "Favorites", songs: ["a", "b"], updated: 8 }, // newer: wins
    p1: { name: "Road trip (older)", songs: [], updated: 3 }, // older: loses
    p3: { name: "From phone", songs: ["c"], updated: 7 },     // new: added
    bad: { name: 42 },                                          // malformed: ignored
  },
  deleted: { p2: 4, fav: 99 },                                  // p2 deleted after its last edit; fav can't be deleted
};

const m = mergePlaylists(local, remote);
assert.deepEqual(m.playlists.fav.songs, ["a", "b"]);
assert.equal(m.playlists.p1.name, "Road trip");
assert.equal(m.playlists.p3.name, "From phone");
assert.equal(m.playlists.p2, undefined);
assert.equal(m.playlists.bad, undefined);
assert.equal(m.deleted.p2, 4);

// A playlist edited after it was deleted elsewhere survives.
const revived = mergePlaylists({ playlists: { p9: { name: "Kept", songs: [], updated: 20 } }, deleted: {} }, { playlists: {}, deleted: { p9: 10 } });
assert.equal(revived.playlists.p9.name, "Kept");

// Garbage from the file doesn't throw.
assert.doesNotThrow(() => mergePlaylists(local, null));
assert.doesNotThrow(() => mergePlaylists(local, { playlists: "x", deleted: [1] }));
console.log("merge tests passed");
