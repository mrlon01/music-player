// Combine two copies of the playlists (this device's and the one saved in OneDrive).
// The newer version of each playlist wins; a deletion wins over older edits; Favorites can't be deleted.
// The remote copy comes from a file, so anything malformed in it is ignored.
export function mergePlaylists(local, remote, fav = "fav") {
  const ok = (p) => p && typeof p.name === "string" && Array.isArray(p.songs);
  const rp = remote && typeof remote.playlists === "object" ? remote.playlists : {};
  const rd = remote && typeof remote.deleted === "object" ? remote.deleted : {};
  const deleted = { ...local.deleted };
  for (const [id, t] of Object.entries(rd)) if (Number.isFinite(t)) deleted[id] = Math.max(t, deleted[id] || 0);
  const playlists = {};
  for (const id of new Set([...Object.keys(rp), ...Object.keys(local.playlists)])) {
    const a = local.playlists[id], b = ok(rp[id]) ? rp[id] : null;
    const win = !a ? b : !b ? a : (b.updated || 0) > (a.updated || 0) ? b : a;
    if (!win || (id !== fav && deleted[id] >= (win.updated || 0))) continue;
    playlists[id] = win;
  }
  return { playlists, deleted };
}
