// Cloud Music: a web player for the songs in your OneDrive.
// Sign-in uses Microsoft's MSAL library; files are listed and streamed through Microsoft Graph.
import {
  PublicClientApplication,
  InteractionRequiredAuthError,
} from "https://cdn.jsdelivr.net/npm/@azure/msal-browser@4.30.0/+esm";
import { readTags } from "./tags.js";
import * as FX from "./fx.js";
import * as DB from "./db.js";
import { mergePlaylists as mergePL } from "./merge.js";
import * as Radio from "./radio.js";

const CFG = Object.assign(
  { clientId: "", authority: "https://login.microsoftonline.com/common", musicFolder: "" },
  window.PLAYER_CONFIG || {},
);
// Files.Read.All (not just Files.Read) so folders opened from a share link also work.
const SCOPES = ["Files.Read.All"];
// Lets the app keep its own private folder in OneDrive (Apps/Cloud Music) for shared song info.
const APP_SCOPES = ["Files.ReadWrite.AppFolder"];
const GRAPH = "https://graph.microsoft.com/v1.0";
const AUDIO_EXT = /\.(mp3|m4a|m4b|aac|flac|wav|ogg|oga|opus|weba|webm|aiff?|caf)$/i;
const URL_TTL = 40 * 60 * 1000; // OneDrive download links last about an hour
const DEMO = new URLSearchParams(location.search).has("demo");
// "library", "tags" and "queue" live in IndexedDB; the rest in localStorage.
const LS = { library: "library", tags: "tags", queue: "queue", playlists: DEMO ? "playlists-demo" : "playlists", session: "cm.session", folder: "cm.folder", volume: "cm.volume", fx: "cm.fx", listen: DEMO ? "listen-demo" : "listen", listenOthers: DEMO ? "listen-others-demo" : "listen-others" };

const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => [...r.querySelectorAll(s)];
// Two players ("decks"): one plays while the other loads the next song, so the switch
// at the end of a song happens instantly, even with the screen off, and songs can overlap
// for crossfades. `audio` always points at the deck that's playing the current song.
const decks = [$("#audio"), $("#audio2")];
let audio = decks[0];
const otherDeck = () => (audio === decks[0] ? decks[1] : decks[0]);

// ---------------------------------------------------------------- icons
const ICONS = {
  play: "M8 5v14l11-7z",
  pause: "M6 19h4V5H6v14zm8-14v14h4V5h-4z",
  prev: "M6 6h2v12H6zm3.5 6l8.5 6V6z",
  next: "M6 18l8.5-6L6 6v12zM16 6v12h2V6h-2z",
  shuffle: "M10.59 9.17L5.41 4 4 5.41l5.17 5.17 1.42-1.41zM14.5 4l2.04 2.04L4 18.59 5.41 20 17.96 7.46 20 9.5V4h-5.5zm.33 9.41l-1.41 1.41 3.13 3.13L14.5 20H20v-5.5l-2.04 2.04-3.13-3.13z",
  repeat: "M7 7h10v3l4-4-4-4v3H5v6h2V7zm10 10H7v-3l-4 4 4 4v-3h12v-6h-2v4z",
  repeatOne: "M7 7h10v3l4-4-4-4v3H5v6h2V7zm10 10H7v-3l-4 4 4 4v-3h12v-6h-2v4zm-4-2V9h-1l-2 1v1h1.5v4H13z",
  queue: "M15 6H3v2h12V6zm0 4H3v2h12v-2zM3 16h8v-2H3v2zM17 6v8.18c-.31-.11-.65-.18-1-.18-1.66 0-3 1.34-3 3s1.34 3 3 3 3-1.34 3-3V8h3V6h-5z",
  volume: "M3 9v6h4l5 5V4L7 9H3zm13.5 3c0-1.77-1.02-3.29-2.5-4.03v8.05c1.48-.73 2.5-2.25 2.5-4.02zM14 3.23v2.06c2.89.86 5 3.54 5 6.71s-2.11 5.85-5 6.71v2.06c4.01-.91 7-4.49 7-8.77s-2.99-7.86-7-8.77z",
  more: "M12 8c1.1 0 2-.9 2-2s-.9-2-2-2-2 .9-2 2 .9 2 2 2zm0 2c-1.1 0-2 .9-2 2s.9 2 2 2 2-.9 2-2-.9-2-2-2zm0 6c-1.1 0-2 .9-2 2s.9 2 2 2 2-.9 2-2-.9-2-2-2z",
  down: "M16.59 8.59L12 13.17 7.41 8.59 6 10l6 6 6-6z",
  back: "M20 11H7.83l5.59-5.59L12 4l-8 8 8 8 1.41-1.41L7.83 13H20v-2z",
  note: "M12 3v10.55c-.59-.34-1.27-.55-2-.55-2.21 0-4 1.79-4 4s1.79 4 4 4 4-1.79 4-4V7h4V3h-6z",
  search: "M15.5 14h-.79l-.28-.27A6.47 6.47 0 0016 9.5 6.5 6.5 0 109.5 16c1.61 0 3.09-.59 4.23-1.57l.27.28v.79l5 4.99L20.49 19l-4.99-5zm-6 0C7.01 14 5 11.99 5 9.5S7.01 5 9.5 5 14 7.01 14 9.5 11.99 14 9.5 14z",
  folder: "M10 4H4c-1.1 0-2 .9-2 2v12c0 1.1.9 2 2 2h16c1.1 0 2-.9 2-2V8c0-1.1-.9-2-2-2h-8l-2-2z",
  heart: "M16.5 3c-1.74 0-3.41.81-4.5 2.09C10.91 3.81 9.24 3 7.5 3 4.42 3 2 5.42 2 8.5c0 3.78 3.4 6.86 8.55 11.54L12 21.35l1.45-1.32C18.6 15.36 22 12.28 22 8.5 22 5.42 19.58 3 16.5 3zm-4.4 15.55l-.1.1-.1-.1C7.14 14.24 4 11.39 4 8.5 4 6.5 5.5 5 7.5 5c1.54 0 3.04.99 3.57 2.36h1.87C13.46 5.99 14.96 5 16.5 5c2 0 3.5 1.5 3.5 3.5 0 2.89-3.14 5.74-7.9 10.05z",
  heartFill: "M12 21.35l-1.45-1.32C5.4 15.36 2 12.28 2 8.5 2 5.42 4.42 3 7.5 3c1.74 0 3.41.81 4.5 2.09C13.09 3.81 14.76 3 16.5 3 19.58 3 22 5.42 22 8.5c0 3.78-3.4 6.86-8.55 11.54L12 21.35z",
  radio: "M3.24 6.15C2.51 6.43 2 7.17 2 8v12c0 1.1.89 2 2 2h16c1.11 0 2-.9 2-2V8c0-1.11-.89-2-2-2H8.3l8.26-3.34L15.88 1 3.24 6.15zM7 20c-1.66 0-3-1.34-3-3s1.34-3 3-3 3 1.34 3 3-1.34 3-3 3zm13-8h-2v-2h-2v2H4V8h16v4z",
  playlistAdd: "M14 10H2v2h12v-2zm0-4H2v2h12V6zm4 8v-4h-2v4h-4v2h4v4h2v-4h4v-2h-4zM2 16h8v-2H2v2z",
  plus: "M19 13h-6v6h-2v-6H5v-2h6V5h2v6h6v2z",
  close: "M19 6.41L17.59 5 12 10.59 6.41 5 5 6.41 10.59 12 5 17.59 6.41 19 12 13.41 17.59 19 19 17.59 13.41 12z",
  edit: "M3 17.25V21h3.75L17.81 9.94l-3.75-3.75L3 17.25zM20.71 7.04a1 1 0 000-1.41l-2.34-2.34a1 1 0 00-1.41 0l-1.83 1.83 3.75 3.75 1.83-1.83z",
  trash: "M6 19c0 1.1.9 2 2 2h8c1.1 0 2-.9 2-2V7H6v12zM19 4h-3.5l-1-1h-5l-1 1H5v2h14V4z",
  tune: "M3 17v2h6v-2H3zM3 5v2h10V5H3zm10 16v-2h8v-2h-8v-2h-2v6h2zM7 9v2H3v2h4v2h2V9H7zm14 4v-2H11v2h10zm-6-4h2V7h4V5h-4V3h-2v6z",
};
const icon = (n) => `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="${ICONS[n]}"/></svg>`;
function hydrateIcons(root = document) {
  $$("[data-icon]", root).forEach((el) => {
    el.insertAdjacentHTML("afterbegin", icon(el.dataset.icon));
  });
}

// ---------------------------------------------------------------- helpers
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]);
function fmtTime(s) {
  if (!isFinite(s) || s < 0) s = 0;
  s = Math.floor(s);
  const h = Math.floor(s / 3600), m = Math.floor((s % 3600) / 60), ss = String(s % 60).padStart(2, "0");
  return h ? `${h}:${String(m).padStart(2, "0")}:${ss}` : `${m}:${ss}`;
}
function hue(str) { let h = 0; for (const ch of str) h = (h * 31 + ch.charCodeAt(0)) >>> 0; return h % 360; }
function artHTML(label, seed, extraClass = "") {
  const letter = (label || "").trim().charAt(0).toUpperCase() || "♪";
  return `<div class="art ${extraClass}" style="--h:${hue(seed || label || "")}">${esc(letter)}</div>`;
}
function shuffleArr(a) { for (let i = a.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); [a[i], a[j]] = [a[j], a[i]]; } return a; }
const songs = (n) => `${n} song${n === 1 ? "" : "s"}`;
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
let toastTimer;
function toast(msg, ms = 3500) {
  const el = $("#toast");
  el.textContent = msg;
  el.classList.add("show");
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => el.classList.remove("show"), ms);
}
function lsGet(k, fallback = null) { try { const v = localStorage.getItem(k); return v ? JSON.parse(v) : fallback; } catch { return fallback; } }
function lsSet(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { console.warn("Could not save", k, e); } }

function showScreen(name, text) {
  for (const id of ["setup", "signin", "loading", "library"]) $("#" + id).classList.toggle("hidden", id !== name);
  $("#searchWrap").classList.toggle("hidden", name !== "library");
  $("#settingsBtn").classList.toggle("hidden", name !== "library");
  if (text) $("#loadingText").textContent = text;
}

// ---------------------------------------------------------------- auth
let msal = null;
let account = null;
const redirectUri = location.origin + location.pathname.replace(/index\.html$/, "");

async function initAuth() {
  msal = new PublicClientApplication({
    auth: { clientId: CFG.clientId, authority: CFG.authority, redirectUri, postLogoutRedirectUri: redirectUri },
    cache: { cacheLocation: "localStorage" },
  });
  await msal.initialize();
  const result = await msal.handleRedirectPromise();
  account = result?.account || msal.getActiveAccount() || msal.getAllAccounts()[0] || null;
  if (account) msal.setActiveAccount(account);
}
// `interactive: false` means: if Microsoft needs the user to approve something, report it
// (err.needsConsent) instead of leaving the page to ask.
async function getToken(scopes = SCOPES, interactive = true) {
  try {
    return (await msal.acquireTokenSilent({ scopes, account })).accessToken;
  } catch (e) {
    if (e instanceof InteractionRequiredAuthError) {
      if (!interactive) { const err = new Error("Permission needed"); err.needsConsent = true; throw err; }
      await msal.acquireTokenRedirect({ scopes, account });
      return new Promise(() => {}); // page is navigating away
    }
    throw e;
  }
}

async function graph(pathOrUrl, opts = {}, attempt = 0) {
  const { scopes = SCOPES, interactive = true, method = "GET", body, headers = {} } = opts;
  const url = pathOrUrl.startsWith("https://") ? pathOrUrl : GRAPH + pathOrUrl;
  const res = await fetch(url, {
    method, body,
    headers: { ...headers, Authorization: `Bearer ${await getToken(scopes, interactive)}` },
    signal: AbortSignal.timeout(body ? 120000 : 30000),
  });
  if ((res.status === 429 || res.status === 503 || res.status === 504) && attempt < 5) {
    const wait = Number(res.headers.get("Retry-After")) * 1000 || 1000 * 2 ** attempt;
    await sleep(wait);
    return graph(pathOrUrl, opts, attempt + 1);
  }
  if (!res.ok) {
    let msg = res.statusText;
    try { msg = (await res.json()).error?.message || msg; } catch {}
    const err = new Error(msg || `HTTP ${res.status}`);
    err.status = res.status;
    throw err;
  }
  return res.json();
}

// ---------------------------------------------------------------- library
const state = {
  tracks: [], byId: new Map(), scannedAt: 0,
  view: "songs", filter: null, search: "", visible: [],
  baseQueue: [], queue: [], qIndex: -1, shuffle: false, repeat: "off",
};
const currentTrack = () => state.byId.get(state.queue[state.qIndex]) || null;
const getFolder = () => (localStorage.getItem(LS.folder) ?? CFG.musicFolder ?? "").replace(/^\/+|\/+$/g, "");
const encodePath = (p) => p.split("/").filter(Boolean).map(encodeURIComponent).join("/");
const albumArtist = (t) => t.albumArtist || t.artist;

// Only formats browsers can play. Skips playlists (.m3u), WMA, and the hidden "._" files
// macOS leaves next to songs copied onto other drives.
function isAudio(item) {
  return Boolean(item.file) && !item.name.startsWith("._") && AUDIO_EXT.test(item.name);
}

function toTrack(item, folderPath, parent = item.parentReference?.id || "") {
  const a = item.audio || {};
  const segs = folderPath ? folderPath.split("/") : [];
  let title = a.title, artist = a.artist, track = a.track || 0;
  if (!title) {
    title = item.name.replace(/\.[^.]+$/, "");
    const num = title.match(/^(\d{1,3})[\s.\-_]+(?=\D)/);
    if (num) { track = track || Number(num[1]); title = title.slice(num[0].length); }
    const parts = title.split(" - ");
    if (!artist && parts.length >= 2) { artist = parts.shift().trim(); title = parts.join(" - ").trim(); }
  }
  return {
    id: item.id,
    name: item.name,
    title: title || item.name,
    artist: artist || a.albumArtist || segs.at(-2) || "Unknown artist",
    albumArtist: a.albumArtist || "",
    album: a.album || segs.at(-1) || "Unknown album",
    track,
    disc: a.disc || 0,
    duration: a.duration ? a.duration / 1000 : 0,
    genre: a.genre || "",
    year: a.year || 0,
    folder: folderPath,
    parent,
    size: item.size || 0,
  };
}

function sortTracks(list) {
  const c = new Intl.Collator(undefined, { sensitivity: "base", numeric: true });
  return list.sort((x, y) =>
    c.compare(albumArtist(x), albumArtist(y)) || c.compare(x.album, y.album) ||
    x.disc - y.disc || x.track - y.track || c.compare(x.title, y.title));
}

// ---- song tags (artist/album/title read from inside the files), cached per device
let tagCache = {}; // id -> { s: file size, t: tags }; loaded from IndexedDB at start
const getTagCache = () => tagCache;
const indexTrack = (t) => { t._hay = `${t.title} ${t.artist} ${t.album} ${t.name} ${t.folder}`.toLowerCase(); };
function applyTags(t, tags) {
  if (tags.title) t.title = tags.title;
  if (tags.artist) t.artist = tags.artist;
  if (tags.album) t.album = tags.album;
  if (tags.albumArtist) t.albumArtist = tags.albumArtist;
  if (tags.track) t.track = tags.track;
  if (tags.disc) t.disc = tags.disc;
  const genre = (tags.genre || "").replace(/^\(\d+\)/, "").trim(); // ID3 "(17)Rock" -> "Rock"
  if (genre && !/^\d+$/.test(genre)) t.genre = genre;
  const year = parseInt(String(tags.year || "").slice(0, 4), 10); // "2019-05-01" -> 2019
  if (year > 1000) t.year = year;
  indexTrack(t);
}
// Cached tags count only if the file hasn't changed size since they were read.
const hasCachedTags = (t) => { const e = tagCache[t.id]; return Boolean(e) && e.s === t.size; };

// The saved library: { account, folder, driveId, rootId, rootName, scannedAt, deltaLink,
// folders: { id: [name, parentId] }, tracks }. Kept in IndexedDB (it outgrows localStorage).
let lib = null;

function loadTracks(tracks, scannedAt, info = {}) {
  state.driveId = info.driveId || "";
  state.rootName = info.rootName || "";
  for (const t of tracks) {
    if (hasCachedTags(t)) applyTags(t, tagCache[t.id].t);
    else indexTrack(t);
  }
  sortTracks(tracks);
  state.tracks = tracks;
  state.byId = new Map(tracks.map((t) => [t.id, t]));
  state.scannedAt = scannedAt;
}

function saveLibrary() {
  if (!lib || DEMO) return;
  lib.tracks = state.tracks.map(({ _hay, ...t }) => t);
  return DB.set(LS.library, lib);
}

const isShareLink = (f) => /^https?:\/\//i.test(f);
// Graph's /shares endpoint takes a sharing URL encoded as "u!" + unpadded base64url.
const shareId = (url) =>
  "u!" + btoa(String.fromCharCode(...new TextEncoder().encode(url))).replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");
const folderLabel = () => state.rootName || (isShareLink(getFolder()) ? "shared folder" : getFolder() || "Music");
const driveBase = () => (state.driveId ? `/drives/${state.driveId}` : "/me/drive");
const DELTA_SELECT = "$select=id,name,file,folder,size,audio,parentReference,deleted";

// Full scan: lists every folder (4 at a time). `quiet` keeps the current list on screen
// and scans in the background instead of showing the loading screen.
async function scanLibrary({ quiet = false } = {}) {
  const folder = getFolder();
  if (!quiet) showScreen("loading", "Finding your music…");
  let root;
  try {
    if (isShareLink(folder)) {
      const item = await graph(`/shares/${shareId(folder)}/driveItem?$select=id,name,folder,parentReference,remoteItem`);
      const target = item.remoteItem || item;
      root = { id: target.id, name: item.name, parentReference: target.parentReference };
    } else {
      root = await graph((folder ? `/me/drive/root:/${encodePath(folder)}` : "/me/drive/special/music") + "?$select=id,name,parentReference");
    }
  } catch (e) {
    if (quiet) throw e;
    if ([400, 403, 404].includes(e.status)) {
      showLibrary();
      $("#list").innerHTML = isShareLink(folder)
        ? `<div class="empty">Couldn't open that OneDrive link (${esc(e.message)}).<br>Make sure it's a link to a folder you own or that was shared with you, or type the folder name in <b>Settings</b> (⋮) instead.</div>`
        : `<div class="empty">Couldn't find the folder <b>${esc(folder || "Music")}</b> in your OneDrive.<br>Open <b>Settings</b> (⋮) and enter the folder where your songs are, or paste a OneDrive link to it.</div>`;
      openSettings();
      return;
    }
    throw e;
  }

  const driveId = root.parentReference?.driveId || "";
  const base = driveId ? `/drives/${driveId}` : "/me/drive";
  // Bookmark "now" in OneDrive's change feed first, so later syncs fetch only what changed.
  let deltaLink = "";
  let noDelta = false;
  try { deltaLink = (await graph(`${base}/items/${root.id}/delta?token=latest&${DELTA_SELECT}`))["@odata.deltaLink"] || ""; }
  catch { noDelta = true; } // e.g. a folder shared from someone else's OneDrive

  const tracks = [];
  const folders = { [root.id]: ["", null] };
  const pending = [{ id: root.id, path: "" }];
  let active = 0, done = 0;
  const progress = (text) => { if (quiet) setStatus(text); else $("#loadingText").textContent = text; };

  async function listFolder(f) {
    let url = `${base}/items/${f.id}/children?$top=999`; // no $select, so download links come back too
    while (url) {
      const page = await graph(url);
      for (const item of page.value) {
        if (item.folder) {
          folders[item.id] = [item.name, f.id];
          pending.push({ id: item.id, path: f.path ? `${f.path}/${item.name}` : item.name });
        } else if (isAudio(item)) {
          tracks.push(toTrack(item, f.path, f.id));
          const dl = item["@microsoft.graph.downloadUrl"];
          if (dl) urlCache.set(item.id, { url: dl, at: Date.now() });
        }
      }
      url = page["@odata.nextLink"];
    }
  }

  await new Promise((resolve, reject) => {
    const pump = () => {
      if (!pending.length && !active) return resolve();
      while (active < 4 && pending.length) {
        const f = pending.shift();
        active++;
        listFolder(f).then(() => {
          active--; done++;
          progress(`Scanning… ${tracks.length} songs in ${done} folders`);
          pump();
        }, reject);
      }
    };
    pump();
  });

  const scannedAt = Date.now();
  lib = { v: 2, account: account?.homeAccountId, folder, driveId, rootId: root.id, rootName: root.name, scannedAt, deltaLink, noDelta, folders, tracks: [] };
  const playingTrack = currentTrack();
  loadTracks(tracks, scannedAt, lib);
  await saveLibrary();
  if (quiet) { setStatus(""); keepQueueValid(playingTrack?.id, playingTrack); render(); }
  else { showLibrary(); toast(`Found ${songs(tracks.length)}`); }
}

// Quick sync: asks OneDrive only for what changed since last time (new, renamed, moved,
// deleted songs). Takes a second or two, even for a huge library.
let syncing = false;
async function syncLibrary() {
  if (DEMO || syncing || !lib) return;
  if (lib.noDelta && lib.deltaLink === "") return; // no change feed here: use Save & rescan for updates
  syncing = true;
  try {
    for (let tries = 0; tries < 2; tries++) {
      try { return await syncOnce(); } catch (e) {
        // The change feed can expire; then do a full background scan instead.
        if (e.status === 410 || /resync/i.test(e.message)) { lib.deltaLink = ""; continue; }
        console.warn("Sync failed", e);
        return;
      }
    }
  } finally {
    syncing = false;
    setStatus("");
  }
}

// Run a manual scan with the same lock, so a background sync can't save over it.
async function lockedScan() {
  while (syncing) await sleep(300);
  syncing = true;
  try { await scanLibrary(); } finally { syncing = false; }
}

async function syncOnce() {
  {
    // No change feed, or a library saved before genre/year were kept: one full background scan.
    if (!lib.deltaLink || !lib.folders || (lib.v || 1) < 2) { await scanLibrary({ quiet: true }); return; }
    const folders = { ...lib.folders };
    const byId = new Map(state.tracks.map((t) => [t.id, t]));
    let url = lib.deltaLink, changed = 0, added = 0;
    while (url) {
      const page = await graph(url);
      for (const item of page.value) {
        if (item.deleted) {
          delete folders[item.id];
          if (byId.delete(item.id)) changed++;
        } else if (item.folder) {
          const prev = folders[item.id];
          const next = item.id === lib.rootId ? ["", null] : [item.name, item.parentReference?.id];
          if (!prev || prev[0] !== next[0] || prev[1] !== next[1]) { folders[item.id] = next; changed++; }
        } else if (item.file && isAudio(item)) {
          const old = byId.get(item.id);
          if (!old || old.size !== item.size || old.name !== item.name || old.parent !== item.parentReference?.id) {
            if (!old) added++;
            byId.set(item.id, toTrack(item, "", item.parentReference?.id));
            changed++;
          }
        } else if (byId.delete(item.id)) changed++; // renamed to something that isn't music
      }
      url = page["@odata.nextLink"];
      if (!url) lib.deltaLink = page["@odata.deltaLink"] || lib.deltaLink;
      if (changed > 200) setStatus(`Updating library… ${changed} changes`);
    }
    lib.scannedAt = Date.now();
    if (!changed) { await saveLibrary(); return; }

    // Work out every song's folder path again (folders may have been renamed or moved),
    // and drop songs whose folder is no longer inside the music folder.
    const paths = new Map([[lib.rootId, ""]]);
    const pathOf = (id, depth = 0) => {
      if (paths.has(id)) return paths.get(id);
      const f = folders[id];
      const parent = f && depth < 64 ? pathOf(f[1], depth + 1) : null;
      const p = parent == null ? null : parent ? `${parent}/${f[0]}` : f[0];
      paths.set(id, p);
      return p;
    };
    const tracks = [];
    for (const t of byId.values()) {
      const p = pathOf(t.parent);
      if (p == null) continue;
      if (t.folder !== p) {
        const fresh = toTrack({ id: t.id, name: t.name, size: t.size, file: {} }, p, t.parent);
        Object.assign(t, hasCachedTags(t) ? { folder: p } : { ...fresh, genre: t.genre, year: t.year });
      }
      tracks.push(t);
    }
    lib.folders = folders;
    const playingTrack = currentTrack();
    loadTracks(tracks, lib.scannedAt, lib);
    await saveLibrary();
    keepQueueValid(playingTrack?.id, playingTrack);
    render();
    toast(added ? `Added ${songs(added)}` : "Library updated");
  }
}

// After the library changes, drop queue entries for songs that no longer exist.
function keepQueueValid(playingId, oldTrack) {
  // A song removed from OneDrive while playing keeps playing to the end, with its controls.
  if (playingId && !state.byId.has(playingId) && oldTrack && !audio.paused) state.byId.set(playingId, oldTrack);
  const known = (ids) => ids.filter((id) => state.byId.has(id));
  state.queue = known(state.queue);
  state.baseQueue = known(state.baseQueue);
  state.qIndex = playingId ? state.queue.indexOf(playingId) : -1;
  if (playingId && state.qIndex < 0 && !audio.paused) { state.queue.unshift(playingId); state.qIndex = 0; }
  saveQueue();
  renderPlayer();
}

function setStatus(text) {
  const el = $("#tagStatus");
  el.textContent = text;
  el.classList.toggle("hidden", !text);
}

async function loadCachedLibrary() {
  let c = await DB.get(LS.library);
  tagCache = (await DB.get(LS.tags)) || {};
  if (!c) {
    // One-time move from the old localStorage copy.
    c = lsGet("cm.library.v3");
    tagCache = lsGet("cm.tags.v1", {}) || {};
    if (Object.keys(tagCache).length) await DB.set(LS.tags, tagCache);
  }
  for (const k of ["cm.library", "cm.library.v2", "cm.library.v3", "cm.tags.v1"]) localStorage.removeItem(k);
  if (!c || c.account !== account?.homeAccountId || c.folder !== getFolder()) return false;
  lib = c;
  loadTracks(c.tracks, c.scannedAt, c);
  return true;
}

// Download links for a whole folder in one request (instead of one request per song).
const urlFolderDone = new Map(); // folder id -> when its links were fetched
async function seedFolderUrls(parentId) {
  if (!parentId || Date.now() - (urlFolderDone.get(parentId) || 0) < URL_TTL) return;
  urlFolderDone.set(parentId, Date.now());
  let url = `${driveBase()}/items/${parentId}/children?$top=999&$select=id,@microsoft.graph.downloadUrl`;
  while (url) {
    const page = await graph(url);
    for (const item of page.value) {
      const dl = item["@microsoft.graph.downloadUrl"];
      if (dl) urlCache.set(item.id, { url: dl, at: Date.now() });
    }
    url = page["@odata.nextLink"];
  }
}

// ---- favorites & playlists. Saved on the device, and synced through the app's private
// OneDrive folder (playlists.json) so they're the same on every device.
// { playlists: { id: { name, songs: [trackId], updated } }, deleted: { id: time } }
const FAV = "fav";
let PL = { playlists: {}, deleted: {} };
let favSet = new Set();
const isFav = (id) => favSet.has(id);
const plSync = lsGet("cm.plSync", { etag: "", dirty: false });

function ensureFav() {
  PL.playlists[FAV] ??= { name: "Favorites", songs: [], updated: 0 };
  favSet = new Set(PL.playlists[FAV].songs);
}
async function loadPlaylists() {
  const p = await DB.get(LS.playlists);
  if (p?.playlists) PL = p;
  ensureFav();
}
// Favorites first, then the rest by name; counts only songs still in the library.
function playlistList() {
  const c = new Intl.Collator(undefined, { sensitivity: "base", numeric: true });
  return Object.entries(PL.playlists)
    .map(([id, p]) => ({ id, name: p.name, count: p.songs.filter((s) => state.byId.has(s)).length }))
    .sort((a, b) => (a.id === FAV ? -1 : b.id === FAV ? 1 : c.compare(a.name, b.name)));
}
function playlistsChanged(id) {
  if (id && PL.playlists[id]) PL.playlists[id].updated = Date.now();
  radioData = null; // artist links come partly from playlists
  ensureFav();
  DB.set(LS.playlists, PL);
  plSync.dirty = true;
  lsSet("cm.plSync", plSync);
  clearTimeout(plPushTimer);
  plPushTimer = setTimeout(pushPlaylists, 1500);
  renderFavButtons();
  if (state.view === "playlists" || state.filter?.type === "playlist") render();
  else drawList(true);
  if ($("#plDialog").open) renderPlChoices();
}
// Add (on = true), remove (false) or toggle (undefined) a song. Returns whether it's now in the list.
function setInPlaylist(id, songId, on) {
  const p = PL.playlists[id];
  if (!p) return false;
  const has = p.songs.includes(songId);
  if (on === undefined) on = !has;
  if (on === has) return has;
  p.songs = on ? [...p.songs, songId] : p.songs.filter((s) => s !== songId);
  playlistsChanged(id);
  return on;
}
function createPlaylist(name) {
  const id = "p" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
  PL.playlists[id] = { name, songs: [], updated: Date.now() };
  playlistsChanged(id);
  return id;
}
function renamePlaylist(id, name) {
  if (!PL.playlists[id] || id === FAV) return;
  PL.playlists[id].name = name;
  playlistsChanged(id);
}
function deletePlaylist(id) {
  if (id === FAV) return;
  delete PL.playlists[id];
  PL.deleted[id] = Date.now();
  playlistsChanged();
}

function renderFavButtons() {
  const t = currentTrack();
  const on = Boolean(t && isFav(t.id));
  $$('[data-act="fav"]').forEach((b) => {
    b.classList.toggle("on", on);
    b.setAttribute("aria-pressed", String(on));
    b.setAttribute("aria-label", on ? "Remove from Favorites" : "Add to Favorites");
    setIcon(b, on ? "heartFill" : "heart");
    const lbl = b.querySelector(".lbl");
    if (lbl) lbl.textContent = on ? "In Favorites" : "Favorite";
  });
}

// "Add to playlist" window: tick the playlists the song should be in, or create a new one.
let plDialogSong = null;
function openPlDialog(songId) {
  const t = state.byId.get(songId);
  if (!t) return;
  plDialogSong = songId;
  $("#plSong").textContent = `${t.title} · ${t.artist}`;
  $("#plNewName").value = "";
  renderPlChoices();
  if (!$("#plDialog").open) $("#plDialog").showModal();
}
function renderPlChoices() {
  $("#plChoices").innerHTML = playlistList().map((p) => `<label class="pl-choice">
      <input type="checkbox" data-pl="${esc(p.id)}" ${PL.playlists[p.id].songs.includes(plDialogSong) ? "checked" : ""}>
      <span>${p.id === FAV ? `<span class="fav-mark">${icon("heartFill")}</span>` : ""}${esc(p.name)}</span><small>${songs(p.count)}</small></label>`).join("");
}
// Small window asking for a name. Resolves to the trimmed name, or null when cancelled.
function askName(title, value) {
  const d = $("#nameDialog");
  $("#nameTitle").textContent = title;
  $("#nameInput").value = value;
  d.returnValue = "";
  d.showModal();
  $("#nameInput").select();
  return new Promise((resolve) => d.addEventListener("close", () => {
    const name = $("#nameInput").value.trim();
    resolve(d.returnValue === "ok" && name ? name : null);
  }, { once: true }));
}

// ---- playlist sync
const PL_FILE = "/me/drive/special/approot:/playlists.json";
let plPushTimer = 0, plBusy = false;

// Merge the OneDrive copy into ours (rules and tests in merge.js). Returns whether anything changed.
function mergePlaylists(remote) {
  const before = JSON.stringify(PL);
  PL = mergePL(PL, remote, FAV);
  radioData = null;
  ensureFav();
  return JSON.stringify(PL) !== before;
}

async function pullPlaylists() {
  if (!canShare) return false;
  try {
    const { etag, res } = await appFile(PL_FILE);
    if (etag !== plSync.etag) {
      if (mergePlaylists(await res.json().catch(() => null))) {
        await DB.set(LS.playlists, PL);
        renderFavButtons();
        if (state.view === "playlists" || state.filter?.type === "playlist") render(); else drawList(true);
      }
      plSync.etag = etag;
      lsSet("cm.plSync", plSync);
    }
    return true;
  } catch (e) {
    if (e.status === 404) { plSync.etag = ""; return true; } // no playlists saved in OneDrive yet
    shareRefused(e);
    return false;
  }
}

async function pushPlaylists() {
  if (!canShare || shareNeedsOK || plBusy) return;
  plBusy = true;
  try {
    for (let attempt = 0; attempt < 3; attempt++) {
      if (!(await pullPlaylists())) return; // merge other devices' changes first
      try {
        const item = await appGraph(`${PL_FILE}:/content`, {
          method: "PUT", body: JSON.stringify(PL),
          headers: { "Content-Type": "application/json", ...(plSync.etag ? { "If-Match": plSync.etag } : {}) },
        });
        Object.assign(plSync, { etag: item.eTag, dirty: false });
        lsSet("cm.plSync", plSync);
        return;
      } catch (e) {
        if (e.status !== 412 && e.status !== 409) return shareRefused(e);
      }
    }
  } finally {
    plBusy = false;
  }
}
async function syncPlaylists() {
  if (await pullPlaylists() && plSync.dirty) pushPlaylists();
}

// ---- listening history, shared by all devices of one account (each account has its own):
// approot:/listening.json.gz = { v: 1, devices: { deviceId: { mem, at } } }.
// Each device writes only its own section; radio adds them all up (Radio.combineMemories).
const LISTEN_FILE = "/me/drive/special/approot:/listening.json.gz";
const deviceId = localStorage.getItem("cm.device") || (() => {
  const id = crypto.randomUUID();
  localStorage.setItem("cm.device", id);
  return id;
})();
const listenSync = lsGet("cm.listenSync", { etag: "", dirty: false });
let listenOthers = {}; // other devices' sections, as last downloaded
let listenBusy = false;
async function pullListening() {
  if (!canShare) return false;
  try {
    const { etag, res } = await appFile(LISTEN_FILE);
    let devices = {};
    try { devices = JSON.parse(await gunzipText(res))?.devices || {}; } catch { console.warn("Listening history file was unreadable; starting it again"); }
    const yearAgo = Date.now() - 365 * 864e5; // forget devices unused for a year
    listenOthers = Object.fromEntries(Object.entries(typeof devices === "object" ? devices : {})
      .filter(([id, d]) => id !== deviceId && d?.mem && d.at > yearAgo));
    otherMem = Radio.combineMemories(Object.values(listenOthers).map((d) => d.mem));
    DB.set(LS.listenOthers, otherMem);
    radioData = null;
    listenSync.etag = etag;
    lsSet("cm.listenSync", listenSync);
    return true;
  } catch (e) {
    if (e.status === 404) { listenOthers = {}; listenSync.etag = ""; return true; } // none saved yet
    shareRefused(e);
    return false;
  }
}
async function pushListening() {
  if (!canShare || shareNeedsOK || listenBusy || !listenSync.dirty) return;
  listenBusy = true;
  try {
    for (let attempt = 0; attempt < 3; attempt++) {
      if (!(await pullListening())) return; // keep the other devices' latest sections
      const body = await gzip(JSON.stringify({ v: 1, devices: { ...listenOthers, [deviceId]: { mem: listenMem, at: Date.now() } } }));
      try {
        const item = await appGraph(`${LISTEN_FILE}:/content`, {
          method: "PUT", body,
          headers: { "Content-Type": "application/gzip", ...(listenSync.etag ? { "If-Match": listenSync.etag } : {}) },
        });
        Object.assign(listenSync, { etag: item.eTag, dirty: false });
        lsSet("cm.listenSync", listenSync);
        return;
      } catch (e) {
        if (e.status !== 412 && e.status !== 409) return shareRefused(e); // 412: another device saved first
      }
    }
  } finally {
    listenBusy = false;
  }
}
async function syncListening() {
  if (await pullListening() && listenSync.dirty) pushListening();
}

// ---- shared song info: one file in the app's private OneDrive folder, so each song's tags are
// read once in total instead of once per device. Gzipped JSON: { itemId: { s: size, t: tags } }.
const SHARE_FILE = "/me/drive/special/approot:/song-info.json.gz";
const canShare = !DEMO && "CompressionStream" in window && "DecompressionStream" in window;
const shareInfo = lsGet("cm.share", { etag: "" }); // version of the shared file this device last merged
let shareNew = 0;        // songs this device knows that the shared file doesn't
let shareNeedsOK = false;
let pushing = false;
const appGraph = (path, opts = {}) => graph(path, { ...opts, scopes: APP_SCOPES, interactive: false });

function shareRefused(e) {
  if (!e.needsConsent) { console.warn("Song info sharing", e); return; }
  shareNeedsOK = true;
  if (!lsGet("cm.shareDismissed")) $("#shareOffer").classList.remove("hidden");
}

// Download a file from the app's OneDrive folder: { etag, res }. Throws err.status 404 if it doesn't exist.
async function appFile(path) {
  let meta = await appGraph(`${path}?$select=id,eTag,@microsoft.graph.downloadUrl`);
  if (!meta["@microsoft.graph.downloadUrl"]) meta = await appGraph(path); // OneDrive sometimes leaves the link out
  const link = meta["@microsoft.graph.downloadUrl"];
  if (!link) throw new Error(`OneDrive didn't return a download link for ${path}`);
  const res = await fetch(link, { signal: AbortSignal.timeout(120000) });
  if (!res.ok) throw new Error(`${path}: HTTP ${res.status}`);
  return { etag: meta.eTag, res };
}

// Gzipped files in the app folder (OneDrive sometimes serves them already unzipped).
async function gunzipText(res) {
  const buf = new Uint8Array(await res.arrayBuffer());
  const gz = buf[0] === 0x1f && buf[1] === 0x8b;
  return gz ? new Response(new Blob([buf]).stream().pipeThrough(new DecompressionStream("gzip"))).text()
    : new TextDecoder().decode(buf);
}
const gzip = (text) => new Response(new Blob([text]).stream().pipeThrough(new CompressionStream("gzip"))).blob();

async function readShared() {
  const { etag, res } = await appFile(SHARE_FILE);
  const data = JSON.parse(await gunzipText(res));
  return { etag, data: data && typeof data === "object" ? data : {} };
}

// Download what other devices have read and add it to this device's copy.
// Returns true when this device is up to date with the shared copy (or there is none yet).
async function pullShared() {
  if (!canShare) return false;
  let shared;
  try {
    shared = await readShared();
  } catch (e) {
    if (e.status === 404) { shareNew = Object.keys(tagCache).length; shareInfo.etag = ""; return true; } // nobody has shared yet
    shareRefused(e);
    return false;
  }
  if (shared.etag !== shareInfo.etag) {
    let added = 0;
    for (const [id, e] of Object.entries(shared.data)) {
      if (!e || typeof e.t !== "object" || !Number.isFinite(e.s)) continue; // skip anything malformed in the file
      const t = state.byId.get(id), mine = tagCache[id];
      const better = t ? e.s === t.size && (!mine || mine.s !== t.size) : !mine;
      if (better) { tagCache[id] = e; if (t) { added++; applyTags(t, e.t); } }
    }
    if (added) {
      await DB.set(LS.tags, tagCache);
      sortTracks(state.tracks);
      saveLibrary();
      render();
      renderPlayer();
      toast(`Song info for ${songs(added)} came from your other devices`, 4000);
    }
    shareInfo.etag = shared.etag;
    lsSet("cm.share", shareInfo);
  }
  shareNew = Object.keys(tagCache).filter((id) => shared.data[id]?.s !== tagCache[id].s).length;
  return true;
}

// Upload this device's song info (merged with the latest shared copy) if it adds anything.
async function pushShared() {
  if (!canShare || shareNeedsOK || pushing || !shareNew) return;
  pushing = true;
  try {
    for (let attempt = 0; attempt < 3; attempt++) {
      // Never upload without first merging the latest shared copy, or other devices' work could be lost.
      if (!(await pullShared()) || shareNeedsOK || !shareNew) return;
      const sent = shareNew; // songs read while uploading stay counted for the next upload
      const body = await gzip(JSON.stringify(tagCache));
      try {
        const item = await appGraph(`${SHARE_FILE}:/content`, {
          method: "PUT", body,
          // Only replace the version we just merged, so two devices can't overwrite each other.
          headers: { "Content-Type": "application/gzip", ...(shareInfo.etag ? { "If-Match": shareInfo.etag } : {}) },
        });
        shareInfo.etag = item.eTag;
        lsSet("cm.share", shareInfo);
        shareNew = Math.max(0, shareNew - sent);
        return;
      } catch (e) {
        if (e.status !== 412 && e.status !== 409) return shareRefused(e); // 412: another device saved first; merge again
      }
    }
  } finally {
    pushing = false;
  }
  if (shareNew && !tagRunning) pushShared(); // the pass finished during the upload: share the rest
}

let tagRun = 0;
let tagRunning = false;
async function readAllTags() {
  if (DEMO) return;
  const run = ++tagRun;
  // Go folder by folder, so each folder's download links come in one request.
  const todo = state.tracks.filter((t) => !hasCachedTags(t)).sort((a, b) => (a.parent || "").localeCompare(b.parent || ""));
  if (!todo.length) return;
  const cache = tagCache;
  let done = 0, failed = 0, sinceSave = 0;
  const show = () => setStatus(`Reading artist & album info… ${done} / ${todo.length}`);
  show();
  const save = () => { DB.set(LS.tags, cache); sinceSave = 0; };

  async function one(t) {
    for (let attempt = 0; attempt < 2; attempt++) {
      try {
        const c = urlCache.get(t.id);
        if (!t.src && (!c || Date.now() - c.at > URL_TTL)) await seedFolderUrls(t.parent).catch(() => {});
        const tags = await readTags(await streamUrl(t));
        cache[t.id] = { s: t.size, t: tags };
        shareNew++;
        applyTags(t, tags);
        if (t.id === state.queue[state.qIndex]) renderPlayer();
        return;
      } catch (e) {
        urlCache.delete(t.id); // link may have expired; get a fresh one and try once more
        urlFolderDone.delete(t.parent);
        if (attempt) failed++;
      }
    }
  }

  let next = 0;
  tagRunning = true;
  await Promise.all(Array.from({ length: 6 }, async () => {
    while (next < todo.length && run === tagRun) {
      await one(todo[next++]);
      done++;
      if (++sinceSave >= 500) save();
      if (shareNew >= 2000) pushShared(); // share progress along the way, in case the app gets closed
      if (done % 25 === 0) show();
    }
  }));
  if (run !== tagRun) return;
  tagRunning = false;
  save();
  sortTracks(state.tracks);
  saveLibrary();
  render();
  setStatus("");
  toast(failed ? `Song info updated (${failed} files couldn't be read)` : "Song info updated", 4000);
}

function demoTracks() {
  const d = [
    ["Sunrise", "The Demo Band", "First Light", "demo/sunrise.wav"],
    ["Morning Walk", "The Demo Band", "First Light", "demo/walk.wav"],
    ["Coffee Break", "The Demo Band", "First Light", "demo/coffee.wav"],
    ["Night Drive", "Synth Sample", "City Lights", "demo/walk.wav"],
    ["Neon Rain", "Synth Sample", "City Lights", "demo/sunrise.wav"],
    ["Lullaby", "Quiet Hours", "Sleepy Tunes", "demo/coffee.wav"],
  ];
  return d.map(([title, artist, album, src], i) => ({
    id: `demo${i}`, name: src.split("/")[1], title, artist, albumArtist: "", album,
    track: i + 1, disc: 0, duration: 0, folder: `${artist}/${album}`, src,
    genre: ["Pop", "Pop", "Pop", "Electronic", "Electronic", "Ambient"][i], year: [2019, 2019, 2019, 2021, 2021, 2015][i],
  })).concat(bigDemo(Number(new URLSearchParams(location.search).get("demo")) || 0));
}
// ?demo=55000 adds that many made-up songs, to check the player stays fast with a huge library.
function bigDemo(n) {
  const srcs = ["demo/sunrise.wav", "demo/walk.wav", "demo/coffee.wav"];
  return Array.from({ length: n }, (_, i) => {
    const artist = `Artist ${Math.floor(i / 120) + 1}`, album = `Album ${Math.floor(i / 12) + 1}`;
    return { id: `big${i}`, name: `song${i}.wav`, title: `Song number ${i + 1}`, artist, albumArtist: "", album,
      track: (i % 12) + 1, disc: 0, duration: 0, folder: `${artist}/${album}`, src: srcs[i % 3],
      genre: ["Rock", "Pop", "Jazz", "Electronic", "Hip-Hop"][Math.floor(i / 120) % 5], year: 1970 + (Math.floor(i / 12) % 55) };
  });
}

// ---------------------------------------------------------------- rendering
// An album is its name plus its album artist, or plus its folder when there's no album artist,
// so compilations with a different artist on every track stay together.
// (Separator must survive a round trip through an HTML attribute, so not \u0000.)
const albumKey = (t) => `${t.album}‖${t.albumArtist || t.folder}`;
function albumArtistLabel(ts) {
  if (ts[0].albumArtist) return ts[0].albumArtist;
  return new Set(ts.map((t) => t.artist)).size === 1 ? ts[0].artist : "Various artists";
}

function filteredTracks() {
  let list = state.tracks;
  const f = state.filter;
  if (f?.type === "album") {
    list = list.filter((t) => albumKey(t) === f.key)
      .sort((x, y) => x.disc - y.disc || x.track - y.track || x.title.localeCompare(y.title));
  }
  else if (f?.type === "artist") list = list.filter((t) => t.artist === f.value);
  else if (f?.type === "folder") list = list.filter((t) => t.folder === f.value);
  else if (f?.type === "playlist") list = (PL.playlists[f.value]?.songs || []).map((id) => state.byId.get(id)).filter(Boolean);
  const terms = state.search.trim().toLowerCase().split(/\s+/).filter(Boolean);
  if (terms.length) list = list.filter((t) => terms.every((w) => t._hay.includes(w)));
  return list;
}

function groupTracks(keyFn) {
  const m = new Map();
  for (const t of state.tracks) {
    const k = keyFn(t);
    if (!m.has(k)) m.set(k, []);
    m.get(k).push(t);
  }
  return [...m.entries()].sort((a, b) => a[0].localeCompare(b[0], undefined, { sensitivity: "base", numeric: true }));
}

function songRow(t, i, extraClass = "") {
  const inPlaylist = state.filter?.type === "playlist";
  const act = inPlaylist
    ? `<button class="row-act" data-remove="${esc(t.id)}" aria-label="Remove from this playlist" title="Remove from playlist">${icon("close")}</button>`
    : `<button class="row-act" data-add="${esc(t.id)}" aria-label="Add to playlist" title="Add to playlist">${icon("playlistAdd")}</button>`;
  const fav = isFav(t.id) ? `<span class="fav-mark" aria-label="Favorite">${icon("heartFill")}</span>` : "";
  return `<div class="row ${extraClass}" data-i="${i}" data-id="${esc(t.id)}" tabindex="0" role="button" aria-label="${esc(`${t.title}, ${t.artist}`)}">
    <div class="num"><span>${i + 1}</span>${icon("play")}</div>
    <div class="meta"><div class="title">${fav}${esc(t.title)}</div><div class="sub">${esc(t.artist)} · ${esc(t.album)}</div></div>
    <div class="col-album">${esc(t.album)}</div>
    <div class="dur">${t.duration ? fmtTime(t.duration) : ""}</div>
    ${act}
  </div>`;
}

// ---- A–Z index down the right edge: tap or drag to jump through long lists
const AZ_LETTERS = "#ABCDEFGHIJKLMNOPQRSTUVWXYZ".split("");
let azFirst = new Map(); // letter -> first item index
const letterOf = (s) => {
  const ch = String(s || "").trim().normalize("NFD").charAt(0).toUpperCase();
  return ch >= "A" && ch <= "Z" ? ch : "#";
};
function buildAZ(items, key) {
  const az = $("#azIndex");
  const show = Boolean(key) && items.length > 60;
  az.classList.toggle("hidden", !show);
  $("#library").classList.toggle("has-az", show);
  azFirst = new Map();
  if (!show) return;
  items.forEach((x, i) => { const l = letterOf(key(x)); if (!azFirst.has(l)) azFirst.set(l, i); });
  az.innerHTML = AZ_LETTERS.map((l) => `<span class="${azFirst.has(l) ? "" : "off"}" data-l="${l}">${l}</span>`).join("");
}
function jumpToLetter(l) {
  // Letters with no items jump to the next letter that has some.
  let i = azFirst.get(l);
  for (let k = AZ_LETTERS.indexOf(l); i === undefined && k < AZ_LETTERS.length; k++) i = azFirst.get(AZ_LETTERS[k]);
  if (i === undefined || !VL.rowH) return;
  const list = $("#list");
  list.scrollTop = $("#vl").offsetTop + Math.floor(i / VL.cols) * VL.rowH;
  drawList();
  const b = $("#azBubble") || document.body.appendChild(Object.assign(document.createElement("div"), { id: "azBubble", className: "az-bubble" }));
  b.textContent = l;
  b.classList.add("show");
  clearTimeout(b._t);
  b._t = setTimeout(() => b.classList.remove("show"), 500);
}
function setupAZ() {
  const az = $("#azIndex");
  const pick = (e) => {
    const el = document.elementFromPoint(az.getBoundingClientRect().left + 10, e.clientY);
    const l = el?.closest?.("[data-l]")?.dataset.l;
    if (l && l !== az._last) { az._last = l; jumpToLetter(l); }
  };
  az.addEventListener("pointerdown", (e) => { az._last = null; az.setPointerCapture(e.pointerId); pick(e); e.preventDefault(); });
  az.addEventListener("pointermove", (e) => { if (az.hasPointerCapture(e.pointerId)) pick(e); });
}

const count = (n, word) => `${n.toLocaleString()} ${word}${n === 1 ? "" : "s"}`;

// ---- virtual list: only the rows near the screen exist in the page, so a list of
// 50,000 songs scrolls as smoothly as one of 50.
const VL = { items: null, html: null, grid: false, rowH: 0, cols: 1, from: -1, to: -1 };

function mountList(items, html, grid = false, key = null) {
  const list = $("#list");
  buildAZ(items, key);
  // Redraws in the background must not jump the list to the top; Back returns to the old spot.
  const keep = state.restoreScroll ?? list.scrollTop;
  state.restoreScroll = null;
  Object.assign(VL, { items, html, grid, rowH: 0, cols: 1, from: -1, to: -1 });
  list.innerHTML = `<div id="vl" style="position:relative"><div id="vlWin" class="${grid ? "grid vl-grid" : ""}"></div></div>`;
  drawList();
  if (keep && VL.rowH) { list.scrollTop = keep; drawList(); }
}

function measureList() {
  const win = $("#vlWin");
  const n = Math.min(VL.items.length, 40);
  win.style.top = "0px";
  win.innerHTML = VL.items.slice(0, n).map((x, i) => VL.html(x, i)).join("");
  const els = [...win.children];
  if (!els.length || !els[0].offsetHeight) return false; // not on screen yet
  const top0 = els[0].offsetTop;
  VL.cols = Math.max(1, els.filter((e) => e.offsetTop === top0).length);
  const second = els[VL.cols];
  VL.rowH = second ? second.offsetTop - top0 : els[0].offsetHeight;
  VL.from = VL.to = -1;
  return true;
}

function drawList(force = false) {
  if (!VL.items || !$("#vl")) return;
  if ((!VL.rowH || force) && !measureList()) return;
  const list = $("#list"), vl = $("#vl"), win = $("#vlWin");
  const rows = Math.ceil(VL.items.length / VL.cols);
  vl.style.height = `${rows * VL.rowH}px`;
  const top = list.scrollTop - vl.offsetTop;
  const first = Math.max(0, Math.floor(top / VL.rowH) - 10);
  const last = Math.min(rows, Math.ceil((top + list.clientHeight) / VL.rowH) + 10);
  const from = first * VL.cols, to = Math.min(VL.items.length, last * VL.cols);
  if (!force && from === VL.from && to === VL.to) return;
  VL.from = from; VL.to = to;
  const az = $("#azIndex");
  if (!az.classList.contains("hidden")) az.style.top = `${list.offsetTop + 4}px`;
  win.style.position = "absolute";
  win.style.left = win.style.right = "0";
  win.style.top = `${first * VL.rowH}px`;
  win.innerHTML = VL.items.slice(from, to).map((x, k) => VL.html(x, from + k)).join("");
  markPlayingRow();
}

function render() {
  const list = $("#list");
  $$(".tabs button").forEach((b) => b.classList.toggle("active", b.dataset.view === state.view));
  const f = state.filter;
  $("#crumb").classList.toggle("hidden", !f);
  if (f) {
    $("#crumbKind").textContent = f.type;
    $("#crumbTitle").textContent = f.type === "playlist" ? PL.playlists[f.value]?.name || f.label : f.label;
  }
  const editable = f?.type === "playlist" && f.value !== FAV;
  $("#plEditBtn").classList.toggle("hidden", !editable);
  $("#plDeleteBtn").classList.toggle("hidden", !editable);
  VL.items = null;
  buildAZ([], null);
  renderLibBar(null);

  if (!state.tracks.length) {
    list.innerHTML = `<div class="empty">No songs found in <b>${esc(folderLabel())}</b>.<br>Use Settings (⋮) to pick the folder that holds your music.</div>`;
    return;
  }

  if (f || state.view === "songs" || state.search.trim()) {
    const tracks = filteredTracks();
    state.visible = tracks.map((t) => t.id);
    if (!tracks.length) {
      list.innerHTML = f?.type === "playlist" && !state.search.trim()
        ? `<div class="empty">No songs here yet.<br>Tap ${icon("playlistAdd")} next to any song, or ${icon("heart")} while one is playing.</div>`
        : `<div class="empty">No songs match “${esc(state.search)}”.</div>`;
      return;
    }
    // The A–Z index follows the order songs are sorted in (by artist), but not inside an album or search.
    const plain = !f && !state.search.trim();
    mountList(tracks, (t, i) => songRow(t, i), false, plain || f?.type === "folder" ? albumArtist : null);
    if (!f) renderLibBar(state.search.trim() ? `${tracks.length.toLocaleString()} found` : count(tracks.length, "song"), true);
    return;
  }

  state.visible = [];
  if (state.view === "albums") {
    const groups = groupTracks(albumKey);
    renderLibBar(count(groups.length, "album"));
    mountList(groups, ([k, ts]) => {
      const album = ts[0].album, artist = albumArtistLabel(ts);
      return `<button class="album" data-filter="album" data-value="${esc(album)}" data-key="${esc(k)}">
        ${artHTML(album, album + artist)}
        <div class="title">${esc(album)}</div><div class="sub">${esc(artist)} · ${songs(ts.length)}</div>
      </button>`;
    }, true, ([, ts]) => ts[0].album);
  } else if (state.view === "artists") {
    const groups = groupTracks((t) => t.artist);
    renderLibBar(count(groups.length, "artist"));
    mountList(groups, ([artist, ts]) => `<div class="row group" data-filter="artist" data-value="${esc(artist)}" tabindex="0" role="button">
      ${artHTML(artist, artist)}<div class="title">${esc(artist)}</div><div class="count">${songs(ts.length)}</div></div>`, false, ([a]) => a);
  } else if (state.view === "playlists") {
    const pls = playlistList();
    renderLibBar(count(pls.length, "playlist"));
    mountList([{ create: true }, ...pls], (p) => p.create
      ? `<div class="row group pl pl-new" data-newpl tabindex="0" role="button"><div class="art pl-art">${icon("plus")}</div><div class="title">New playlist</div><div></div></div>`
      : `<div class="row group pl" data-filter="playlist" data-value="${esc(p.id)}" tabindex="0" role="button">
          <div class="art pl-art" style="--h:${p.id === FAV ? 340 : hue(p.name)}">${icon(p.id === FAV ? "heartFill" : "queue")}</div>
          <div class="title">${esc(p.name)}</div><div class="count">${songs(p.count)}</div></div>`);
  } else if (state.view === "folders") {
    const groups = groupTracks((t) => t.folder);
    renderLibBar(count(groups.length, "folder"));
    mountList(groups, ([folder, ts]) => `<div class="row group folder" data-filter="folder" data-value="${esc(folder)}" tabindex="0" role="button">
      <div class="art" style="--h:${hue(folder)}">${icon("folder")}</div>
      <div><div class="title">${esc(folder.split("/").at(-1) || "(top folder)")}</div><div class="sub">${esc(folder || folderLabel())}</div></div>
      <div class="count">${songs(ts.length)}</div></div>`, false, ([folder]) => folder);
  }
}

// Count above the list, plus Play all / Shuffle for song lists.
function renderLibBar(text, withButtons = false) {
  $("#libBar").classList.toggle("hidden", !text);
  $("#libCount").textContent = text || "";
  $("#libPlay").classList.toggle("hidden", !withButtons);
  $("#libShuffle").classList.toggle("hidden", !withButtons);
}

function markPlayingRow() {
  const id = state.queue[state.qIndex];
  $$("#list .row.playing").forEach((r) => r.classList.remove("playing"));
  if (id) $(`#list .row[data-id="${CSS.escape(id)}"]`)?.classList.add("playing");
}

function showLibrary() {
  showScreen("library");
  render();
}

// ---------------------------------------------------------------- queue & playback
const urlCache = new Map(); // track id -> { url, at }
let loadSeq = 0;
let retriedCurrent = false;
let errorStreak = 0;
let pendingStart = 0;

async function streamUrl(t) {
  if (t.src) return t.src;
  const c = urlCache.get(t.id);
  if (c && Date.now() - c.at < URL_TTL) return c.url;
  const itemPath = `${state.driveId ? `/drives/${state.driveId}` : "/me/drive"}/items/${t.id}`;
  let item = await graph(`${itemPath}?$select=id,@microsoft.graph.downloadUrl`);
  if (!item["@microsoft.graph.downloadUrl"]) item = await graph(itemPath);
  const url = item["@microsoft.graph.downloadUrl"];
  if (!url) throw new Error("OneDrive didn't return a download link");
  urlCache.set(t.id, { url, at: Date.now() });
  return url;
}

function setQueue(ids, start, shuffle = state.shuffle) {
  autoIds.clear();
  state.baseQueue = ids.slice();
  if (shuffle) {
    const first = ids[start];
    const rest = shuffleArr(ids.filter((_, i) => i !== start));
    state.queue = first !== undefined ? [first, ...rest] : rest;
    state.qIndex = 0;
  } else {
    state.queue = ids.slice();
    state.qIndex = start;
  }
  saveQueue();
}

// ---- the two decks
let masterVol = 1;
// Set a deck's loudness as a fraction (0..1) of the volume slider.
function setLevel(el, f) {
  el._f = f;
  if (FX.setFade(el, f)) el.volume = masterVol;
  else el.volume = Math.max(0, Math.min(1, masterVol * f));
}
function clearDeck(el) {
  el.pause();
  el._trackId = null;
  if (el.getAttribute("src")) { el.removeAttribute("src"); el.load(); }
  setLevel(el, 1);
}
// Make `el` the deck for queue position i (it must already hold that song).
function switchTo(el, i) {
  const old = audio;
  audio = el;
  state.qIndex = i;
  retriedCurrent = false;
  setLevel(el, el._f ?? 1);
  renderPlayer();
  saveSession();
  const t = currentTrack();
  if (t) loadArt(t, el.currentSrc || el.src);
  return old;
}
const deckReady = (el, id) => el._trackId === id && !el.error && Date.now() - (el._at || 0) < URL_TTL;

// The Web Audio graph is only needed for the equalizer, or for fades on devices where
// audio.volume does nothing (iPhone). It must be started from a tap.
const needGraph = () => fx.eq || (fx.xfade && !FX.volumeWorks);
function userGesture() {
  if (needGraph() && FX.ensureGraph(decks)) decks.forEach((d) => setLevel(d, d._f ?? 1));
  FX.resume();
  unlockDecks();
}
// iPhone only lets a player start by itself if it was first started from a tap.
let unlocked = FX.volumeWorks;
function unlockDecks() {
  if (unlocked) return;
  unlocked = true;
  const el = otherDeck();
  if (el.getAttribute("src")) return;
  el.src = silentWav();
  el.play().then(() => { if (!el._trackId) clearDeck(el); }).catch(() => {});
}
function silentWav() {
  const n = 800, b = new Uint8Array(44 + n), v = new DataView(b.buffer);
  const str = (o, s) => [...s].forEach((c, i) => (b[o + i] = c.charCodeAt(0)));
  str(0, "RIFF"); v.setUint32(4, 36 + n, true); str(8, "WAVEfmt "); v.setUint32(16, 16, true);
  v.setUint16(20, 1, true); v.setUint16(22, 1, true); v.setUint32(24, 8000, true); v.setUint32(28, 8000, true);
  v.setUint16(32, 1, true); v.setUint16(34, 8, true); str(36, "data"); v.setUint32(40, n, true);
  b.fill(128, 44);
  return URL.createObjectURL(new Blob([b], { type: "audio/wav" }));
}

async function playIndex(i, { autoplay = true, startAt = 0, fade = false } = {}) {
  if (i < 0 || i >= state.queue.length) return;
  // Skipping while a song plays: blend into the new one if crossfade is on.
  if (fade && fx.xfade && autoplay && !audio.paused && audio._trackId && state.queue[i] !== audio._trackId) return skipWithFade(i);
  cancelFade();
  const id = state.queue[i];
  const t = state.byId.get(id);
  const seq = ++loadSeq;
  // Already loaded in the other deck (for example, pressing Next): switch to it straight away.
  const other = otherDeck();
  if (deckReady(other, id) && !startAt) {
    const old = switchTo(other, i);
    clearDeck(old);
    other.currentTime = 0;
    if (autoplay) other.play().catch(() => {});
    return;
  }
  state.qIndex = i;
  retriedCurrent = false;
  renderPlayer();
  saveSession();
  try {
    const url = await streamUrl(t);
    if (seq !== loadSeq) return;
    if (other._trackId === id) clearDeck(other);
    audio._trackId = id;
    audio._at = urlCache.get(id)?.at || Date.now();
    setLevel(audio, 1);
    audio.src = url;
    loadArt(t, url);
    if (startAt) audio.addEventListener("loadedmetadata", () => { audio.currentTime = startAt; }, { once: true });
    if (autoplay) await audio.play();
  } catch (e) {
    if (seq !== loadSeq || e.name === "AbortError" || e.name === "NotAllowedError") return;
    console.error(e);
    toast(`Couldn't load “${t.title}”: ${e.message}`);
  }
}

// ---- crossfade when you press Next / Previous
const SKIP_FADE_MAX = 3; // seconds: a skip should feel quick even with a long crossfade setting
let skipping = 0; // loadSeq of the skip that is loading its song
const isSkipping = () => skipping !== 0 && skipping === loadSeq;
// Wait until a deck has enough of its song to start playing.
function canPlay(el, ms) {
  if (el.readyState >= 3) return Promise.resolve();
  return new Promise((ok, fail) => {
    const done = (e) => {
      clearTimeout(timer);
      el.removeEventListener("canplay", done);
      el.removeEventListener("error", done);
      e?.type === "canplay" ? ok() : fail(new Error("not ready"));
    };
    const timer = setTimeout(done, ms);
    el.addEventListener("canplay", done);
    el.addEventListener("error", done);
  });
}
async function skipWithFade(i) {
  cancelFade(); // a blend already running ends now
  const id = state.queue[i], t = state.byId.get(id), seq = ++loadSeq;
  const from = audio, to = otherDeck();
  skipping = seq;
  state.qIndex = i; // show the new song straight away; the old one keeps playing while this one loads
  renderPlayer();
  saveSession();
  try {
    if (!deckReady(to, id)) {
      const url = await streamUrl(t);
      if (seq !== loadSeq) return;
      to.pause();
      to._trackId = id;
      to._at = urlCache.get(id)?.at || Date.now();
      setLevel(to, 0);
      to.src = url;
    }
    setLevel(to, 0);
    to.currentTime = 0;
    await canPlay(to, 8000);
  } catch {
    if (seq !== loadSeq) return;
    skipping = 0;
    clearDeck(to); // couldn't blend: load it the normal way
    return playIndex(i);
  }
  if (seq !== loadSeq) return;
  skipping = 0;
  if (from.paused) { // paused while loading (or the old song ended): no blend needed
    const play = from.ended;
    switchTo(to, i);
    setLevel(to, 1);
    clearDeck(from);
    if (play) to.play().catch(() => {});
    return;
  }
  beginFade(from, to, i, Math.min(fx.xfadeSec, SKIP_FADE_MAX), true);
}

// ---- radio and autoplay: related songs, chosen by radio.js
let listenMem = Radio.emptyMemory();
let listenCur = null; // { id, pos, dur } of the song playing now
let listenPrevPlayed = null; // the song before it, if it was listened to (not skipped)
let listenTimer = 0;
const saveListen = () => { clearTimeout(listenTimer); DB.set(LS.listen, listenMem); lsSet("cm.listenSync", listenSync); };
// Called whenever the current song may have changed: learn from how the last one went.
function noteTrack(t) {
  if (listenCur?.id === t?.id) return;
  if (listenCur) {
    const { id, pos, dur } = listenCur;
    const played = pos >= 30 && (!dur || pos >= dur * 0.5 || pos >= 240);
    if (played || (pos < 30 && dur > 45)) {
      Radio.recordListen(listenMem, listenPrevPlayed, id, played ? "play" : "skip");
      listenPrevPlayed = played ? id : null;
      radioData = null;
      listenSync.dirty = true;
      clearTimeout(listenTimer);
      listenTimer = setTimeout(saveListen, 5000);
    }
  }
  listenCur = t ? { id: t.id, pos: 0, dur: t.duration || 0 } : null;
}
let otherMem = Radio.emptyMemory(); // this account's other devices, added up
let radioIndex = null; // { tracks, index }: rebuilt only when the library changes
let radioData = null; // { mem, links }: rebuilt after listening, playlist or other-device changes
function radioPicks(seedIds, count, exclude) {
  if (radioIndex?.tracks !== state.tracks) { radioIndex = { tracks: state.tracks, index: Radio.buildIndex(state.tracks) }; radioData = null; }
  const { index } = radioIndex;
  if (!radioData) {
    const mem = Radio.combineMemories([listenMem, otherMem]);
    radioData = { mem, links: Radio.artistLinks(index, PL.playlists, mem) };
  }
  return Radio.pickRadio({ index, seedIds, count, exclude, playlists: PL.playlists, mem: radioData.mem, fav: FAV, links: radioData.links });
}
const autoIds = new Set(); // queue entries added by autoplay
// End of the queue: add songs related to the last few played (like streaming apps' autoplay).
let autoFailedAt = -1; // queue length when autoplay last found nothing (don't retry every tick)
function autoExtend() {
  if (!fx.autoplay || state.repeat !== "off" || !state.queue.length || autoFailedAt === state.queue.length) return false;
  const seeds = state.queue.slice(Math.max(0, state.qIndex - 2), state.qIndex + 1).reverse();
  // Skip what was queued recently (in a small library, only the most recent half of it).
  const recent = Math.min(300, Math.floor(state.tracks.length / 2));
  const picks = radioPicks(seeds, 10, new Set([...seeds, ...(recent ? state.queue.slice(-recent) : [])]));
  if (!picks.length) { autoFailedAt = state.queue.length; return false; }
  picks.forEach((id) => autoIds.add(id));
  state.queue.push(...picks);
  state.baseQueue.push(...picks);
  saveQueue();
  if ($("#sheet").classList.contains("open")) renderQueue();
  return true;
}
// "Start radio": this song, then a fresh list of related songs.
function startRadio(id) {
  const t = state.byId.get(id);
  if (!t) return;
  const picks = radioPicks([id], 30, new Set([id]));
  const playing = currentTrack()?.id === id;
  state.shuffle = false;
  setQueue([id, ...picks], 0, false);
  picks.forEach((p) => autoIds.add(p));
  renderPlayer();
  renderQueue();
  if (!playing) playIndex(0);
  toast(`Radio from “${t.title}”: ${songs(picks.length)} related`);
}

function nextIndex() {
  const i = state.qIndex + 1;
  if (i < state.queue.length) return i;
  return state.repeat === "all" ? 0 : -1;
}

// Load the next song into the idle deck shortly before the current one ends.
const PRELOAD_AT = 60; // seconds before the end
let preparing = null;
async function prepareNext() {
  if (fading || isSkipping() || state.repeat === "one") return;
  if (nextIndex() < 0) autoExtend();
  const i = nextIndex();
  if (i < 0) return;
  const id = state.queue[i];
  const el = otherDeck();
  if (deckReady(el, id) || preparing === id) return;
  const t = state.byId.get(id);
  if (!t) return;
  preparing = id;
  try {
    const url = await streamUrl(t);
    if (otherDeck() !== el || fading || state.queue[nextIndex()] !== id) return;
    el.pause();
    el._trackId = id;
    el._at = urlCache.get(id)?.at || Date.now();
    setLevel(el, 1);
    el.src = url;
    el.load();
  } catch {} finally {
    preparing = null;
  }
}

// ---- crossfade
let fx = Object.assign({ xfade: false, xfadeSec: 6, autoplay: true, eq: false, preset: "flat", bands: FX.PRESETS.flat.bands }, lsGet(LS.fx, {}));
let fading = null; // { from, to, len }
let fadeTimer = 0;
const fadeLength = (dur) => Math.min(fx.xfadeSec, dur / 3);

// Runs several times a second while a song plays.
function onTick() {
  const dur = audio.duration;
  if (!isFinite(dur) || dur <= 0 || audio.paused || isSkipping()) return;
  const left = dur - audio.currentTime;
  if (left <= PRELOAD_AT) prepareNext();
  if (fx.xfade && !fading && state.repeat !== "one" && left <= fadeLength(dur) && left > 0.5) startFade();
}

function startFade() {
  const i = nextIndex();
  if (i < 0) return;
  const to = otherDeck();
  if (!deckReady(to, state.queue[i]) || to.readyState < 2) return; // not loaded yet; try again next tick
  beginFade(audio, to, i, Math.max(0.5, audio.duration - audio.currentTime), false);
}

// Blend from one deck into the other over `len` seconds. `timed`: the blend runs on the clock
// (skips); otherwise it follows the time left in the old song (end of a song).
function beginFade(from, to, i, len, timed) {
  fading = { from, to, len, timed, start: performance.now() };
  setLevel(to, 0);
  switchTo(to, i);
  to.play().catch(() => cancelFade());
  // With Web Audio running, hand the whole fade to the audio engine for a perfectly smooth blend.
  const steps = Array.from({ length: 129 }, (_, k) => k / 128);
  fading.scheduled = FX.scheduleFade(from, steps.map(fadeOut), fading.len) && FX.scheduleFade(to, steps.map(fadeIn), fading.len);
  fadeTimer = setInterval(stepFade, 40);
}

// Fade curves: an S-shaped progress (slow start, slow finish) fed into equal-power
// curves, so neither song jumps in or drops out and the overall loudness stays steady.
const ease = (p) => p * p * (3 - 2 * p);
const fadeOut = (p) => Math.cos((ease(p) * Math.PI) / 2);
const fadeIn = (p) => Math.sin((ease(p) * Math.PI) / 2);

function stepFade() {
  if (!fading) return;
  const { from, to, len } = fading;
  const left = from.duration - from.currentTime;
  const p = from.ended ? 1
    : fading.timed ? Math.min(1, (performance.now() - fading.start) / (len * 1000))
    : Math.min(1, Math.max(0, 1 - left / len));
  if (!fading.scheduled) {
    setLevel(from, fadeOut(p));
    setLevel(to, fadeIn(p));
  }
  if (p >= 1) finishFade();
}

function finishFade() {
  if (!fading) return;
  clearInterval(fadeTimer);
  const { from, to } = fading;
  fading = null;
  FX.stopFade(from);
  FX.stopFade(to);
  clearDeck(from);
  setLevel(to, 1);
}
// Stop a blend early (skipping, pausing): drop the old song, full volume on the new one.
const cancelFade = finishFade;

function next(auto = false) {
  if (!state.queue.length) return;
  if (auto && isSkipping()) return; // the old song ended while the skipped-to song loads
  if (auto && state.repeat === "one") { audio.currentTime = 0; audio.play(); return; }
  let i = nextIndex();
  if (i < 0 && autoExtend()) i = nextIndex();
  if (i < 0) {
    if (auto) { audio.pause(); audio.currentTime = 0; return; }
    i = 0;
  }
  if (auto) {
    // The next song is normally already loaded in the other deck. Start it right here,
    // with no waiting, so the phone doesn't suspend the page between songs.
    const el = otherDeck();
    if (deckReady(el, state.queue[i])) {
      const old = switchTo(el, i);
      setLevel(el, 1);
      el.play().catch(() => playIndex(i));
      clearDeck(old);
      return;
    }
  }
  playIndex(i, { fade: !auto });
}

function prev() {
  if (!state.queue.length) return;
  if (audio.currentTime > 3) { audio.currentTime = 0; return; }
  let i = state.qIndex - 1;
  if (i < 0) i = state.repeat === "all" ? state.queue.length - 1 : 0;
  playIndex(i, { fade: true });
}

function togglePlay() {
  userGesture();
  if (!currentTrack()) {
    const ids = state.visible.length ? state.visible : state.tracks.map((t) => t.id);
    if (!ids.length) return;
    setQueue(ids, 0);
    return playIndex(0);
  }
  if (!audio.src) return playIndex(state.qIndex, { startAt: pendingStart });
  if (audio.paused) audio.play().catch(() => {});
  else { cancelFade(); audio.pause(); }
}

function toggleShuffle() {
  state.shuffle = !state.shuffle;
  const cur = state.queue[state.qIndex];
  if (state.shuffle) {
    const rest = shuffleArr(state.baseQueue.filter((id) => id !== cur));
    state.queue = cur ? [cur, ...rest] : rest;
    state.qIndex = cur ? 0 : -1;
  } else {
    state.queue = state.baseQueue.slice();
    state.qIndex = cur ? state.queue.indexOf(cur) : -1;
  }
  toast(state.shuffle ? "Shuffle on" : "Shuffle off", 1500);
  renderPlayer();
  saveQueue();
  onTick();
}

function cycleRepeat() {
  state.repeat = { off: "all", all: "one", one: "off" }[state.repeat];
  toast({ off: "Repeat off", all: "Repeat all", one: "Repeat this song" }[state.repeat], 1500);
  renderPlayer();
  saveSession();
  onTick();
}

function playFromVisible(i, shuffle = state.shuffle) {
  userGesture();
  state.shuffle = shuffle;
  setQueue(state.visible, i, shuffle);
  playIndex(state.qIndex);
}

// ---------------------------------------------------------------- cover art (read from the playing file)
const artCache = new Map(); // track id -> object URL, or "" when the file has no picture
async function loadArt(t, url) {
  if (artCache.has(t.id) || t.src) return;
  try {
    const tags = await readTags(url, { wantPicture: true });
    artCache.set(t.id, tags.picture ? URL.createObjectURL(tags.picture) : "");
    if (!hasCachedTags(t) && (tags.title || tags.artist)) applyTags(t, tags);
    if (artCache.size > 40) { // keep memory small
      const [oldId, oldUrl] = artCache.entries().next().value;
      if (oldUrl) URL.revokeObjectURL(oldUrl);
      artCache.delete(oldId);
    }
    if (t.id === state.queue[state.qIndex]) renderPlayer();
  } catch {}
}

// ---------------------------------------------------------------- player UI
function setIcon(btn, name) { btn.querySelector("svg")?.remove(); btn.insertAdjacentHTML("afterbegin", icon(name)); }

function renderPlayer() {
  const t = currentTrack();
  noteTrack(t);
  $("#player").classList.toggle("hidden", !t);
  document.documentElement.style.setProperty("--player-h", t ? `${$("#player").offsetHeight || 84}px` : "0px");
  if (!t) return;
  $$('[data-np="title"]').forEach((e) => (e.textContent = t.title));
  $$('[data-np="artist"]').forEach((e) => (e.textContent = t.artist));
  $$('[data-np="album"]').forEach((e) => (e.textContent = t.album));
  const cover = artCache.get(t.id);
  $$('[data-np="art"]').forEach((e) => {
    e.style.setProperty("--h", hue(t.album + albumArtist(t)));
    e.style.backgroundImage = cover ? `url("${cover}")` : "";
    e.style.backgroundSize = cover ? "cover" : "";
    e.textContent = cover ? "" : (t.album || t.title).trim().charAt(0).toUpperCase() || "♪";
  });
  renderFavButtons();
  $$('[data-act="shuffle"]').forEach((b) => b.classList.toggle("on", state.shuffle));
  $$('[data-act="repeat"]').forEach((b) => {
    b.classList.toggle("on", state.repeat !== "off");
    setIcon(b, state.repeat === "one" ? "repeatOne" : "repeat");
  });
  renderPlayState();
  updateTime();
  markPlayingRow();
  if ($("#sheet").classList.contains("open")) renderQueue();
  document.title = `${t.title} · ${t.artist}`;
  updateMediaSession(t);
}

function renderPlayState() {
  $$('[data-act="play"]').forEach((b) => setIcon(b, audio.paused ? "play" : "pause"));
  if ("mediaSession" in navigator) navigator.mediaSession.playbackState = audio.paused ? "paused" : "playing";
}

let seeking = false;
function trackDuration() {
  return isFinite(audio.duration) && audio.duration > 0 ? audio.duration : currentTrack()?.duration || 0;
}
function updateTime() {
  const dur = trackDuration();
  const cur = audio.src ? audio.currentTime : pendingStart;
  $$('[data-np="dur"]').forEach((e) => (e.textContent = fmtTime(dur)));
  if (seeking) return;
  $$('[data-np="cur"]').forEach((e) => (e.textContent = fmtTime(cur)));
  const p = dur ? Math.min(1000, (cur / dur) * 1000) : 0;
  $$(".seek").forEach((s) => { s.value = p; s.style.setProperty("--p", `${p / 10}%`); });
}

// Shows the songs around the current one (a queue can hold the whole library).
function renderQueue() {
  const ql = $("#queueList");
  if (!state.queue.length) { ql.innerHTML = `<div class="empty">Nothing queued.</div>`; return; }
  const from = Math.max(0, state.qIndex - 3), to = Math.min(state.queue.length, Math.max(state.qIndex, 0) + 150);
  ql.innerHTML = state.queue.slice(from, to).map((id, k) => {
    const i = from + k, t = state.byId.get(id);
    if (!t) return "";
    const cls = i === state.qIndex ? "playing" : i < state.qIndex ? "past" : "";
    const label = autoIds.has(id) && !autoIds.has(state.queue[i - 1])
      ? `<div class="q-label">${icon("radio")}Autoplay · similar songs</div>` : "";
    return label + songRow(t, i, cls).replace('class="row', 'class="row qrow');
  }).join("") + (to < state.queue.length ? `<div class="empty">…and ${songs(state.queue.length - to)} more</div>` : "");
}

let sheetOpener = null;
function openSheet() {
  sheetOpener = document.activeElement;
  setTimeout(() => $("#closeSheet").focus({ preventScroll: true }), 50);
  $("#app").classList.add("sheet-open");
  setTimeout(() => drawList(true), 300); // the list got narrower on desktop
  $("#sheet").classList.add("open");
  $("#sheet").setAttribute("aria-hidden", "false");
  renderQueue();
  $(".sheet-body").scrollTop = 0;
}
function closeSheet() {
  if ($("#sheet").contains(document.activeElement)) sheetOpener?.focus?.({ preventScroll: true });
  $("#app").classList.remove("sheet-open");
  setTimeout(() => drawList(true), 300);
  $("#sheet").classList.remove("open");
  $("#sheet").setAttribute("aria-hidden", "true");
}

// ---------------------------------------------------------------- lock screen / media keys
function updateMediaSession(t) {
  if (!("mediaSession" in navigator)) return;
  const cover = artCache.get(t.id);
  navigator.mediaSession.metadata = new MediaMetadata({
    title: t.title, artist: t.artist, album: t.album,
    artwork: cover
      ? [{ src: cover }]
      : [{ src: new URL("icons/icon-512.png", location.href).href, sizes: "512x512", type: "image/png" }],
  });
}
function setupMediaSession() {
  if (!("mediaSession" in navigator)) return;
  const handlers = {
    play: () => togglePlay(),
    pause: () => { cancelFade(); audio.pause(); },
    previoustrack: () => prev(),
    nexttrack: () => next(),
    seekbackward: (d) => (audio.currentTime = Math.max(0, audio.currentTime - (d.seekOffset || 10))),
    seekforward: (d) => (audio.currentTime = Math.min(trackDuration(), audio.currentTime + (d.seekOffset || 10))),
    seekto: (d) => (audio.currentTime = d.seekTime),
  };
  for (const [k, fn] of Object.entries(handlers)) {
    try { navigator.mediaSession.setActionHandler(k, fn); } catch {}
  }
}
let lastPos = 0;
function updatePositionState() {
  if (!("mediaSession" in navigator) || !navigator.mediaSession.setPositionState) return;
  const now = Date.now();
  if (now - lastPos < 1000) return;
  lastPos = now;
  const duration = audio.duration;
  if (!isFinite(duration) || duration <= 0) return;
  try {
    navigator.mediaSession.setPositionState({ duration, playbackRate: audio.playbackRate, position: Math.min(audio.currentTime, duration) });
  } catch {}
}

// ---------------------------------------------------------------- session persistence
let lastSave = 0;
// The small part (position, current song) goes to localStorage every few seconds; the queue,
// which can hold tens of thousands of songs, goes to IndexedDB only when it changes.
function saveSession() {
  lastSave = Date.now();
  lsSet(LS.session, {
    curId: state.queue[state.qIndex], qIndex: state.qIndex,
    shuffle: state.shuffle, repeat: state.repeat, time: audio.src ? audio.currentTime : pendingStart,
  });
}
function saveQueue() {
  DB.set(LS.queue, { queue: state.queue, baseQueue: state.baseQueue });
  saveSession();
}
async function restoreSession() {
  const s = lsGet(LS.session);
  if (!s) return;
  const q = (await DB.get(LS.queue)) || s; // older versions kept the queue in the session
  const known = (ids) => (ids || []).filter((id) => state.byId.has(id));
  const curId = s.curId ?? q.queue?.[s.qIndex];
  state.queue = known(q.queue);
  state.baseQueue = known(q.baseQueue);
  state.shuffle = !!s.shuffle;
  state.repeat = ["off", "all", "one"].includes(s.repeat) ? s.repeat : "off";
  state.qIndex = state.queue.indexOf(curId);
  if (state.qIndex < 0) { state.queue = []; state.baseQueue = []; return; }
  pendingStart = s.time || 0;
  renderPlayer();
}

// ---------------------------------------------------------------- settings
function openSettings() {
  const d = $("#settings");
  $("#folderInput").value = getFolder();
  $("#accountLine").textContent = DEMO ? "Demo mode: sample songs only." : account ? `Signed in as ${account.name || ""} (${account.username})` : "";
  $("#libraryStats").textContent = state.scannedAt
    ? `${songs(state.tracks.length)} (${state.tracks.filter(hasCachedTags).length} with song info) · last scanned ${new Date(state.scannedAt).toLocaleString()}`
    : "";
  $("#rescanBtn").disabled = DEMO;
  $("#signoutBtn").textContent = DEMO ? "Exit demo" : "Sign out";
  if (!d.open) d.showModal();
}

// ---- crossfade & equalizer settings
const saveFx = () => lsSet(LS.fx, fx);
function eqTrackStyle(input) {
  // Colour the slider from the middle (0 dB) to the knob.
  const p = ((Number(input.value) + 12) / 24) * 100;
  const a = Math.min(50, p), b = Math.max(50, p);
  input.style.background = `linear-gradient(to right, var(--bg3) ${a}%, var(--accent) ${a}%, var(--accent) ${b}%, var(--bg3) ${b}%)`;
}
function renderFx() {
  $("#xfadeOn").checked = fx.xfade;
  $("#autoplayOn").checked = fx.autoplay;
  $("#xfadeSec").value = fx.xfadeSec;
  $("#xfadeSec").style.setProperty("--p", `${((fx.xfadeSec - 1) / 11) * 100}%`);
  $("#xfadeVal").textContent = `${fx.xfadeSec} s`;
  $("#xfadeRow").classList.toggle("off", !fx.xfade);
  $("#eqOn").checked = fx.eq;
  $("#eqBody").classList.toggle("off", !fx.eq);
  $("#eqPreset").value = fx.preset in FX.PRESETS ? fx.preset : "custom";
  $$("#eqBands input").forEach((s, i) => {
    s.value = fx.bands[i] || 0;
    eqTrackStyle(s);
    s.closest(".band").querySelector(".db").textContent = `${s.value > 0 ? "+" : ""}${s.value}`;
  });
}
function applyFx() {
  if (needGraph()) userGesture(); // settings changes come from taps, so Web Audio may start here
  FX.applyEQ(fx.eq, fx.bands);
  saveFx();
  renderFx();
  if (!fx.xfade) cancelFade();
}
function setupFxUI() {
  $("#eqPreset").innerHTML = Object.entries(FX.PRESETS).map(([k, p]) => `<option value="${k}">${esc(p.name)}</option>`).join("")
    + `<option value="custom" disabled>Custom</option>`;
  $("#eqBands").innerHTML = FX.EQ_LABELS.map((l, i) => `<div class="band">
      <span class="db"></span>
      <div class="slot"><input type="range" min="-12" max="12" step="1" data-band="${i}" aria-label="${l} Hz"></div>
      <span>${l}</span></div>`).join("");
  $("#xfadeOn").addEventListener("change", (e) => { fx.xfade = e.target.checked; applyFx(); });
  $("#autoplayOn").addEventListener("change", (e) => { fx.autoplay = e.target.checked; saveFx(); });
  $("#xfadeSec").addEventListener("input", (e) => { fx.xfadeSec = Number(e.target.value); saveFx(); renderFx(); });
  $("#eqOn").addEventListener("change", (e) => { fx.eq = e.target.checked; applyFx(); });
  $("#eqPreset").addEventListener("change", (e) => {
    fx.preset = e.target.value;
    fx.bands = FX.PRESETS[fx.preset].bands.slice();
    if (!fx.eq) fx.eq = true;
    applyFx();
  });
  $("#eqReset").addEventListener("click", () => { fx.preset = "flat"; fx.bands = FX.PRESETS.flat.bands.slice(); applyFx(); });
  $("#eqBands").addEventListener("input", (e) => {
    const i = Number(e.target.dataset.band);
    if (Number.isNaN(i)) return;
    fx.bands = fx.bands.slice();
    fx.bands[i] = Number(e.target.value);
    fx.preset = Object.keys(FX.PRESETS).find((k) => FX.PRESETS[k].bands.every((v, j) => v === fx.bands[j])) || "custom";
    if (!fx.eq) fx.eq = true;
    applyFx();
  });
  FX.applyEQ(fx.eq, fx.bands); // remembered until the audio graph starts on the first tap
  renderFx();
}

// ---------------------------------------------------------------- events
function bindUI() {
  setupFxUI();
  hydrateIcons();

  $("#signinBtn").addEventListener("click", () => msal.loginRedirect({ scopes: [...SCOPES, ...APP_SCOPES], prompt: "select_account" }));
  $("#settingsBtn").addEventListener("click", openSettings);
  $("#shareAllow").addEventListener("click", () => msal.acquireTokenRedirect({ scopes: [...SCOPES, ...APP_SCOPES], account }));
  $("#shareDismiss").addEventListener("click", () => { lsSet("cm.shareDismissed", true); $("#shareOffer").classList.add("hidden"); });

  $(".tabs").addEventListener("click", (e) => {
    const b = e.target.closest("button[data-view]");
    if (!b) return;
    state.view = b.dataset.view;
    state.filter = null;
    render();
    $("#list").scrollTop = 0;
  });

  let searchTimer;
  $("#search").addEventListener("input", (e) => {
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => { state.search = e.target.value; render(); $("#list").scrollTop = 0; }, 120);
  });

  $("#list").addEventListener("click", async (e) => {
    const add = e.target.closest("[data-add]");
    if (add) return openPlDialog(add.dataset.add);
    const rem = e.target.closest("[data-remove]");
    if (rem) {
      const t = state.byId.get(rem.dataset.remove);
      setInPlaylist(state.filter.value, rem.dataset.remove, false);
      return toast(`Removed “${t?.title || "song"}”`);
    }
    if (e.target.closest("[data-newpl]")) {
      const name = await askName("New playlist", "");
      if (name) { createPlaylist(name); render(); toast(`Created “${name}”`); }
      return;
    }
    const row = e.target.closest(".row[data-i]");
    if (row) return playFromVisible(Number(row.dataset.i));
    const g = e.target.closest("[data-filter]");
    if (g) {
      const type = g.dataset.filter, value = g.dataset.value;
      state.backScroll = $("#list").scrollTop;
      state.filter = {
        type, value, key: g.dataset.key,
        label: type === "folder" ? value.split("/").at(-1) || folderLabel() : type === "playlist" ? PL.playlists[value]?.name || "" : value,
      };
      render();
      $("#list").scrollTop = 0;
    }
  });
  $("#backBtn").addEventListener("click", () => {
    state.filter = null;
    state.restoreScroll = state.backScroll || 0; // back to where you were in the list
    render();
  });
  $("#libPlay").addEventListener("click", () => state.visible.length && playFromVisible(0, false));
  $("#libShuffle").addEventListener("click", () => state.visible.length && playFromVisible(Math.floor(Math.random() * state.visible.length), true));
  $("#soundBtn").addEventListener("click", () => { openSettings(); $("#settings .fx-box")?.scrollIntoView({ block: "start" }); });
  // Favorites & playlists
  $("#plEditBtn").addEventListener("click", async () => {
    const id = state.filter?.value;
    const name = await askName("Rename playlist", PL.playlists[id]?.name || "");
    if (name) { renamePlaylist(id, name); render(); }
  });
  $("#plDeleteBtn").addEventListener("click", () => {
    const id = state.filter?.value, p = PL.playlists[id];
    if (!p || !confirm(`Delete the playlist “${p.name}”? The songs stay in your library.`)) return;
    deletePlaylist(id);
    state.filter = null;
    render();
    toast(`Deleted “${p.name}”`);
  });
  $("#plChoices").addEventListener("change", (e) => {
    const id = e.target.dataset.pl;
    if (id && plDialogSong) setInPlaylist(id, plDialogSong, e.target.checked);
  });
  const createFromDialog = () => {
    const name = $("#plNewName").value.trim();
    if (!name || !plDialogSong) return;
    const id = createPlaylist(name);
    setInPlaylist(id, plDialogSong, true);
    $("#plNewName").value = "";
    renderPlChoices();
    toast(`Added to “${name}”`);
  };
  $("#plCreate").addEventListener("click", createFromDialog);
  $("#plNewName").addEventListener("keydown", (e) => { if (e.key === "Enter") { e.preventDefault(); createFromDialog(); } });

  // Keyboard: Enter on a focused song or group opens/plays it.
  document.addEventListener("keydown", (e) => {
    if (e.key === "Enter" && e.target.matches?.(".row[tabindex]")) { e.preventDefault(); e.target.click(); }
  });
  setupAZ();
  $("#playAllBtn").addEventListener("click", () => state.visible.length && playFromVisible(0, false));
  $("#shuffleAllBtn").addEventListener("click", () => state.visible.length && playFromVisible(Math.floor(Math.random() * state.visible.length), true));

  document.addEventListener("click", (e) => {
    const b = e.target.closest("[data-act]");
    if (!b) return;
    ({
      play: togglePlay, prev, next: () => next(), shuffle: toggleShuffle, repeat: cycleRepeat,
      fav: () => { const t = currentTrack(); if (t) { const on = setInPlaylist(FAV, t.id); toast(on ? "Added to Favorites" : "Removed from Favorites", 1500); } },
      addpl: () => { const t = currentTrack(); if (t) openPlDialog(t.id); },
      radio: () => { const t = currentTrack(); if (t) startRadio(t.id); },
    })[b.dataset.act]?.();
  });

  $("#openSheet").addEventListener("click", openSheet);
  $("#queueBtn").addEventListener("click", () => ($("#sheet").classList.contains("open") ? closeSheet() : openSheet()));
  $("#closeSheet").addEventListener("click", closeSheet);
  $("#queueList").addEventListener("click", (e) => {
    const row = e.target.closest(".row[data-i]");
    if (row) { userGesture(); playIndex(Number(row.dataset.i)); }
  });

  // Seek bars
  $$(".seek").forEach((s) => {
    s.addEventListener("input", () => {
      seeking = true;
      const t = (s.value / 1000) * trackDuration();
      s.style.setProperty("--p", `${s.value / 10}%`);
      $$('[data-np="cur"]').forEach((e) => (e.textContent = fmtTime(t)));
    });
    s.addEventListener("change", () => {
      seeking = false;
      const t = (s.value / 1000) * trackDuration();
      if (audio.src) audio.currentTime = t;
      else { pendingStart = t; updateTime(); }
    });
  });

  // Volume
  const vol = $("#volume");
  vol.value = lsGet(LS.volume, 1);
  masterVol = Number(vol.value);
  decks.forEach((d) => setLevel(d, 1));
  vol.style.setProperty("--p", `${vol.value * 100}%`);
  vol.addEventListener("input", () => {
    masterVol = Number(vol.value);
    decks.forEach((d) => setLevel(d, d._f ?? 1));
    vol.style.setProperty("--p", `${vol.value * 100}%`);
    lsSet(LS.volume, masterVol);
  });

  // Audio decks. Only events from the deck playing the current song count.
  const on = (type, fn) => decks.forEach((d) => d.addEventListener(type, (e) => { if (e.target === audio) fn(e); }));
  on("play", () => { FX.resume(); renderPlayState(); });
  on("pause", () => { renderPlayState(); saveSession(); });
  on("playing", () => { errorStreak = 0; pendingStart = 0; });
  on("loadedmetadata", updateTime);
  on("timeupdate", () => {
    if (listenCur && audio._trackId === listenCur.id) {
      listenCur.pos = Math.max(listenCur.pos, audio.currentTime);
      if (isFinite(audio.duration)) listenCur.dur = audio.duration;
    }
    updateTime();
    updatePositionState();
    onTick();
    if (Date.now() - lastSave > 5000) saveSession();
  });
  decks.forEach((d) => d.addEventListener("timeupdate", () => { if (fading?.from === d) stepFade(); }));
  on("ended", () => next(true));
  // A song that fails while waiting in the idle deck is simply loaded again later.
  decks.forEach((d) => d.addEventListener("error", () => { if (d !== audio) d._trackId = null; }));
  on("error", async () => {
    const el = audio;
    const t = currentTrack();
    if (!t || !el.getAttribute("src") || el.src.startsWith("blob:")) return;
    const code = el.error?.code;
    // Expired link? Fetch a fresh one once and resume where we were.
    if (!t.src && !retriedCurrent && code !== 4) {
      retriedCurrent = true;
      const pos = el.currentTime;
      urlCache.delete(t.id);
      try {
        const url = await streamUrl(t);
        if (el !== audio || currentTrack() !== t) return;
        el._at = urlCache.get(t.id)?.at || Date.now();
        el.src = url;
        el.addEventListener("loadedmetadata", () => { el.currentTime = pos; }, { once: true });
        await el.play();
        return;
      } catch {}
    }
    errorStreak++;
    toast(`Can't play “${t.title}”${code === 4 ? " (this browser doesn't support that file type)" : ""}.${errorStreak < 5 ? " Skipping…" : ""}`);
    if (errorStreak < 5) setTimeout(() => next(true), 1200);
  });

  // Settings
  $("#rescanBtn").addEventListener("click", async () => {
    localStorage.setItem(LS.folder, $("#folderInput").value.trim().replace(/^\/+|\/+$/g, ""));
    $("#settings").close();
    try { await lockedScan(); pullShared().then(readAllTags).then(pushShared); } catch (e) { showLibrary(); toast("Scan failed: " + e.message, 6000); }
  });
  $("#signoutBtn").addEventListener("click", () => {
    if (DEMO) { location.href = redirectUri; return; }
    localStorage.removeItem(LS.session);
    localStorage.removeItem("cm.share");
    localStorage.removeItem("cm.plSync");
    Promise.all([DB.del(LS.library), DB.del(LS.tags), DB.del(LS.queue), DB.del(LS.playlists)]).finally(() => msal.logoutRedirect({ account }));
  });

  // Keyboard shortcuts
  document.addEventListener("keydown", (e) => {
    if (e.target.matches("input, textarea") || e.metaKey || e.ctrlKey || e.altKey || $("#settings").open) {
      if (e.key === "Escape" && e.target.id === "search") e.target.blur();
      return;
    }
    const k = e.key;
    if (k === " ") { e.preventDefault(); togglePlay(); }
    else if (k === "ArrowRight") audio.currentTime = Math.min(trackDuration(), audio.currentTime + 5);
    else if (k === "ArrowLeft") audio.currentTime = Math.max(0, audio.currentTime - 5);
    else if (k === "n" || k === "N") next();
    else if (k === "p" || k === "P") prev();
    else if (k === "/") { e.preventDefault(); $("#search").focus(); }
    else if (k === "Escape") closeSheet();
  });

  setupMediaSession();
  window.addEventListener("resize", () => {
    document.documentElement.style.setProperty("--player-h", currentTrack() ? `${$("#player").offsetHeight}px` : "0px");
    drawList(true);
  });
  let drawPending = false;
  $("#list").addEventListener("scroll", () => {
    if (drawPending) return;
    drawPending = true;
    requestAnimationFrame(() => { drawPending = false; drawList(); });
  }, { passive: true });
}

// ---------------------------------------------------------------- start
async function main() {
  bindUI();

  await loadPlaylists();
  listenMem = (await DB.get(LS.listen)) || Radio.emptyMemory();
  otherMem = (await DB.get(LS.listenOthers)) || Radio.emptyMemory();
  if (DEMO) {
    loadTracks(demoTracks(), 0);
    showLibrary();
    restoreSession();
    return;
  }

  if (!CFG.clientId || CFG.clientId.startsWith("PASTE")) return showScreen("setup");

  showScreen("loading", "Signing in…");
  try {
    await initAuth();
  } catch (e) {
    console.error(e);
    showScreen("signin");
    toast("Sign-in problem: " + e.message, 6000);
    return;
  }
  if (!account) return showScreen("signin");

  if (await loadCachedLibrary()) {
    showLibrary();
    await restoreSession();
    // Pick up songs added, moved or deleted in OneDrive since last time, get song info other
    // devices already read, read what's still missing, then share it.
    syncLibrary().then(pullShared).then(readAllTags).then(pushShared);
    syncPlaylists();
    syncListening();
  } else {
    try {
      await scanLibrary();
      await restoreSession();
      pullShared().then(readAllTags).then(pushShared);
      syncPlaylists();
      syncListening();
    } catch (e) {
      console.error(e);
      showLibrary();
      toast("Couldn't read your OneDrive: " + e.message, 6000);
    }
  }
}

main();

// Share new listening history with the account's other devices now and then.
setInterval(pushListening, 10 * 60 * 1000);

// Coming back to the app after a while: check OneDrive for changes.
document.addEventListener("visibilitychange", () => {
  if (document.visibilityState === "hidden") { saveListen(); pushListening(); }
  if (document.visibilityState === "visible" && lib && Date.now() - lib.scannedAt > 10 * 60 * 1000) {
    syncLibrary().then(pullShared).then(readAllTags).then(pushShared);
    syncPlaylists();
    syncListening();
  }
});

if ("serviceWorker" in navigator && (location.protocol === "https:" || location.hostname === "localhost")) {
  navigator.serviceWorker.register("sw.js").catch(() => {});
}
