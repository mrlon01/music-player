// Minimal tag reader for MP3 (ID3v2.2/2.3/2.4) and FLAC (Vorbis comments + picture).
// Reads only the first bytes of a file with HTTP Range requests.

const FIRST_CHUNK = 8 * 1024;
const MAX_TAG = 1024 * 1024; // never read more than 1 MB of tag data

async function fetchRange(url, start, end) {
  // Time limit so one stalled download can't block the whole background pass.
  const res = await fetch(url, { headers: { Range: `bytes=${start}-${end}` }, signal: AbortSignal.timeout(20000) });
  if (!res.ok) { const e = new Error(`HTTP ${res.status}`); e.status = res.status; throw e; }
  const buf = new Uint8Array(await res.arrayBuffer());
  // A server that ignores Range sends the whole file; only keep what we asked for.
  return buf.length > end - start + 1 ? buf.subarray(0, end - start + 1) : buf;
}

const latin1 = new TextDecoder("latin1");
const utf8 = new TextDecoder("utf-8");
const utf16le = new TextDecoder("utf-16le");
const utf16be = new TextDecoder("utf-16be");

const synchsafe = (b, o) => ((b[o] & 127) << 21) | ((b[o + 1] & 127) << 14) | ((b[o + 2] & 127) << 7) | (b[o + 3] & 127);
const be32 = (b, o) => ((b[o] << 24) | (b[o + 1] << 16) | (b[o + 2] << 8) | b[o + 3]) >>> 0;
const be24 = (b, o) => (b[o] << 16) | (b[o + 1] << 8) | b[o + 2];
const le32 = (b, o) => (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)) >>> 0;

function decodeText(enc, bytes) {
  let s;
  if (enc === 0) s = latin1.decode(bytes);
  else if (enc === 3) s = utf8.decode(bytes);
  else if (enc === 2) s = utf16be.decode(bytes);
  else if (bytes[0] === 0xfe && bytes[1] === 0xff) s = utf16be.decode(bytes.subarray(2));
  else if (bytes[0] === 0xff && bytes[1] === 0xfe) s = utf16le.decode(bytes.subarray(2));
  else s = utf16le.decode(bytes);
  // ID3v2.4 allows several values separated by NUL; keep the first.
  return s.split("\u0000").find((x) => x.trim())?.trim() || "";
}

// Find the end of a NUL-terminated string in a given encoding.
function textEnd(b, o, enc) {
  if (enc === 1 || enc === 2) {
    for (let i = o; i + 1 < b.length; i += 2) if (b[i] === 0 && b[i + 1] === 0) return i;
  } else {
    for (let i = o; i < b.length; i++) if (b[i] === 0) return i;
  }
  return b.length;
}

function removeUnsync(b) {
  const out = new Uint8Array(b.length);
  let j = 0;
  for (let i = 0; i < b.length; i++) {
    out[j++] = b[i];
    if (b[i] === 0xff && b[i + 1] === 0x00) i++;
  }
  return out.subarray(0, j);
}

const ID3_FIELDS = {
  TIT2: "title", TT2: "title",
  TPE1: "artist", TP1: "artist",
  TPE2: "albumArtist", TP2: "albumArtist",
  TALB: "album", TAL: "album",
  TRCK: "track", TRK: "track",
  TPOS: "disc", TPA: "disc",
  TCON: "genre", TCO: "genre",
  TDRC: "year", TYER: "year", TYE: "year",
};

function parseID3(b, wantPicture) {
  const ver = b[3];
  const flags = b[5];
  const size = synchsafe(b, 6);
  let tag = b.subarray(10, Math.min(b.length, 10 + size));
  if (ver < 4 && flags & 0x80) tag = removeUnsync(tag);
  let pos = 0;
  if (flags & 0x40 && ver >= 3) pos += ver === 4 ? synchsafe(tag, 0) : be32(tag, 0) + 4; // skip extended header
  const out = {};
  const idLen = ver === 2 ? 3 : 4;
  const hdrLen = ver === 2 ? 6 : 10;
  while (pos + hdrLen <= tag.length) {
    const id = String.fromCharCode(...tag.subarray(pos, pos + idLen));
    if (!/^[A-Z0-9]+$/.test(id)) break; // padding
    const fsize = ver === 2 ? be24(tag, pos + 3) : ver === 4 ? synchsafe(tag, pos + 4) : be32(tag, pos + 4);
    const fflags = ver === 2 ? 0 : tag[pos + 9];
    const start = pos + hdrLen;
    const end = start + fsize;
    if (fsize <= 0 || end > tag.length) break; // frame continues beyond what we fetched
    let data = tag.subarray(start, end);
    if (ver === 4 && fflags & 0x02) data = removeUnsync(data);
    if (ver === 4 && fflags & 0x01) data = data.subarray(4); // data length indicator
    const field = ID3_FIELDS[id];
    if (field && data.length > 1 && !out[field]) out[field] = decodeText(data[0], data.subarray(1));
    else if (wantPicture && !out.picture && (id === "APIC" || id === "PIC")) {
      const enc = data[0];
      let o = 1, mime;
      if (id === "PIC") { const fmt = latin1.decode(data.subarray(1, 4)).toLowerCase(); mime = fmt === "png" ? "image/png" : "image/jpeg"; o = 4; }
      else { const e = textEnd(data, o, 0); mime = latin1.decode(data.subarray(o, e)) || "image/jpeg"; o = e + 1; }
      o += 1; // picture type
      o = textEnd(data, o, enc) + (enc === 1 || enc === 2 ? 2 : 1); // description
      if (!mime.includes("/")) mime = `image/${mime.toLowerCase() === "png" ? "png" : "jpeg"}`;
      out.picture = new Blob([data.slice(o)], { type: mime });
    }
    pos = end;
  }
  return out;
}

const VORBIS_FIELDS = { TITLE: "title", ARTIST: "artist", ALBUMARTIST: "albumArtist", "ALBUM ARTIST": "albumArtist", ALBUM: "album", TRACKNUMBER: "track", DISCNUMBER: "disc", GENRE: "genre", DATE: "year" };

function parseFLAC(b, wantPicture) {
  const out = {};
  let pos = 4;
  while (pos + 4 <= b.length) {
    const last = b[pos] & 0x80, type = b[pos] & 0x7f, len = be24(b, pos + 1);
    const start = pos + 4, end = start + len;
    if (end > b.length) break;
    if (type === 4) {
      let o = start + 4 + le32(b, start);
      const count = le32(b, o); o += 4;
      for (let i = 0; i < count && o + 4 <= end; i++) {
        const l = le32(b, o); o += 4;
        const kv = utf8.decode(b.subarray(o, o + l)); o += l;
        const eq = kv.indexOf("=");
        const f = VORBIS_FIELDS[kv.slice(0, eq).toUpperCase()];
        if (f && !out[f]) out[f] = kv.slice(eq + 1).trim();
      }
    } else if (type === 6 && wantPicture && !out.picture) {
      let o = start + 4;
      const ml = be32(b, o); o += 4;
      const mime = latin1.decode(b.subarray(o, o + ml)); o += ml;
      o += 4 + be32(b, o); // description
      o += 16; // width, height, depth, colours
      const pl = be32(b, o); o += 4;
      out.picture = new Blob([b.slice(o, o + pl)], { type: mime || "image/jpeg" });
    }
    if (last) break;
    pos = end;
  }
  return out;
}

// How many bytes the tag block at the start of the file needs (0 if unknown format).
function tagLength(b) {
  if (b[0] === 0x49 && b[1] === 0x44 && b[2] === 0x33) return 10 + synchsafe(b, 6) + (b[5] & 0x10 ? 10 : 0);
  if (b[0] === 0x66 && b[1] === 0x4c && b[2] === 0x61 && b[3] === 0x43) {
    let pos = 4;
    while (pos + 4 <= b.length) {
      const last = b[pos] & 0x80;
      pos += 4 + be24(b, pos + 1);
      if (last) return pos;
    }
    return Math.max(pos + 64 * 1024, b.length * 2); // more blocks than we fetched; guess
  }
  return 0;
}

function parse(b, wantPicture) {
  if (b[0] === 0x49 && b[1] === 0x44 && b[2] === 0x33) return parseID3(b, wantPicture);
  if (b[0] === 0x66 && b[1] === 0x4c && b[2] === 0x61 && b[3] === 0x43) return parseFLAC(b, wantPicture);
  return {};
}

const num = (s) => parseInt(String(s || "").split("/")[0], 10) || 0;

/**
 * Read tags from a file URL. Returns { title, artist, album, albumArtist, track, disc }
 * (only the fields found), plus `picture` (a Blob) when wantPicture is true.
 */
export async function readTags(url, { wantPicture = false } = {}) {
  let b = await fetchRange(url, 0, FIRST_CHUNK - 1);
  const need = Math.min(tagLength(b), MAX_TAG);
  let tags = parse(b, wantPicture);
  const missing = !tags.title || (wantPicture && !tags.picture);
  if (missing && need > b.length) {
    b = await fetchRange(url, 0, need - 1);
    tags = parse(b, wantPicture);
  }
  const out = {};
  for (const k of ["title", "artist", "album", "albumArtist"]) if (tags[k]) out[k] = tags[k];
  if (tags.track) out.track = num(tags.track);
  if (tags.disc) out.disc = num(tags.disc);
  if (tags.picture?.size > 100) out.picture = tags.picture;
  return out;
}
