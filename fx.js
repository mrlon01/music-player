// Sound effects: a 10-band equalizer, plus per-player volume used for crossfades.
// Uses the Web Audio API. The audio graph is only built when it's actually needed
// (equalizer on, or crossfade on a device that ignores audio.volume, like iPhone),
// because once a player is routed through Web Audio it can't be taken back out.

export const EQ_FREQS = [31, 62, 125, 250, 500, 1000, 2000, 4000, 8000, 16000];
export const EQ_LABELS = ["31", "62", "125", "250", "500", "1k", "2k", "4k", "8k", "16k"];

export const PRESETS = {
  flat:       { name: "Flat",            bands: [0, 0, 0, 0, 0, 0, 0, 0, 0, 0] },
  bass:       { name: "Bass boost",      bands: [6, 5, 4, 2, 0, 0, 0, 0, 0, 0] },
  treble:     { name: "Treble boost",    bands: [0, 0, 0, 0, 0, 1, 2, 4, 5, 6] },
  vocal:      { name: "Vocal",           bands: [-2, -2, -1, 1, 3, 4, 3, 1, 0, -1] },
  rock:       { name: "Rock",            bands: [4, 3, 2, 0, -1, -1, 1, 2, 3, 4] },
  pop:        { name: "Pop",             bands: [-1, 1, 3, 4, 2, 0, -1, -1, 1, 2] },
  electronic: { name: "Electronic",      bands: [5, 4, 1, 0, -2, 1, 0, 1, 4, 5] },
  jazz:       { name: "Jazz",            bands: [3, 2, 1, 2, -1, -1, 0, 1, 2, 3] },
  classical:  { name: "Classical",       bands: [4, 3, 2, 1, -1, -1, 0, 2, 3, 4] },
  latenight:  { name: "Quiet listening", bands: [5, 4, 2, 0, -1, 0, 0, 1, 3, 4] },
};

// Can this browser change a player's volume? iPhone and iPad always report 1.
export const volumeWorks = (() => {
  try { const a = new Audio(); a.volume = 0.5; return a.volume === 0.5; } catch { return true; }
})();

let ctx = null;
let preamp = null;
let filters = [];
const gains = new Map(); // audio element -> GainNode used for fading

export const graphActive = () => Boolean(ctx);

export function ensureGraph(elements) {
  if (!ctx) {
    const AC = window.AudioContext || window.webkitAudioContext;
    if (!AC) return false;
    ctx = new AC({ latencyHint: "playback" });
    preamp = ctx.createGain();
    filters = EQ_FREQS.map((f, i) => {
      const n = ctx.createBiquadFilter();
      n.type = i === 0 ? "lowshelf" : i === EQ_FREQS.length - 1 ? "highshelf" : "peaking";
      n.frequency.value = f;
      n.Q.value = 1.1;
      n.gain.value = 0;
      return n;
    });
    let last = preamp;
    for (const n of filters) { last.connect(n); last = n; }
    last.connect(ctx.destination);
    applyEQ(pendingEQ.on, pendingEQ.bands);
  }
  for (const el of elements) {
    if (gains.has(el)) continue;
    const g = ctx.createGain();
    ctx.createMediaElementSource(el).connect(g);
    g.connect(preamp);
    gains.set(el, g);
  }
  resume();
  return true;
}

export function resume() {
  if (ctx && ctx.state !== "running") ctx.resume().catch(() => {});
}

// Fade level for one player (0..1). Smoothed so stepwise updates don't click.
export function setFade(el, v) {
  const g = gains.get(el);
  if (!g) return false;
  if (g._curveUntil > ctx.currentTime) return true; // a scheduled fade is running; let it finish
  holdGain(g);
  g.gain.setTargetAtTime(v, ctx.currentTime, 0.03);
  return true;
}
function holdGain(g) {
  const now = ctx.currentTime;
  if (g.gain.cancelAndHoldAtTime) g.gain.cancelAndHoldAtTime(now);
  else { const v = g.gain.value; g.gain.cancelScheduledValues(now); g.gain.setValueAtTime(v, now); }
  g._curveUntil = 0;
}
// Run a whole fade on the audio thread: perfectly smooth, even when the page is in the background.
export function scheduleFade(el, curve, seconds) {
  const g = gains.get(el);
  if (!g) return false;
  holdGain(g);
  const now = ctx.currentTime;
  g.gain.setValueCurveAtTime(Float32Array.from(curve), now, seconds);
  g._curveUntil = now + seconds;
  return true;
}
// Stop a scheduled fade early.
export function stopFade(el) {
  const g = gains.get(el);
  if (g) holdGain(g);
}

let pendingEQ = { on: false, bands: PRESETS.flat.bands };
export function applyEQ(on, bands) {
  pendingEQ = { on, bands: bands.slice() };
  if (!ctx) return;
  const now = ctx.currentTime;
  filters.forEach((n, i) => n.gain.setTargetAtTime(on ? bands[i] || 0 : 0, now, 0.05));
  // Lower the overall level by most of the biggest boost so loud songs don't distort.
  const boost = on ? Math.max(0, ...bands) : 0;
  preamp.gain.setTargetAtTime(Math.pow(10, (-boost * 0.75) / 20), now, 0.05);
}
