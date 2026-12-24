// The surfaces of the Material colours look, painted here so nothing is downloaded: soft, matte and a little grainy,
// like a coloured technical illustration
import { CanvasTexture, RepeatWrapping, SRGBColorSpace } from "three";
import { dice } from "./parts.js";

const N = 512, TAU = Math.PI * 2;
// Smooth noise from -1 to 1 that repeats at the edge of the tile, with p by q cells to a tile
function noise(seed) {
  const r = dice(seed), at = Array.from({ length: 4096 }, () => r() * 2 - 1), s = t => t * t * (3 - 2 * t);
  return (u, v, p, q) => {
    const x = (u % 1 + 1) % 1 * p, y = (v % 1 + 1) % 1 * q, i = Math.floor(x), j = Math.floor(y), a = s(x - i), b = s(y - j);
    const g = (X, Y) => at[((h => h ^ h >>> 13)(Math.imul(X % p, 374761393) + Math.imul(Y % q, 668265263) + p * 1274126177 | 0) >>> 5) & 4095];
    return (g(i, j) * (1 - a) + g(i + 1, j) * a) * (1 - b) + (g(i, j + 1) * (1 - a) + g(i + 1, j + 1) * a) * b;
  };
}
const cloud = (n, u, v) => n(u, v, 4, 4) * 0.6 + n(u, v, 9, 9) * 0.4;

// How much lighter or darker each point is, about -1 to 1. Every surface has the tooth of the paper
let fine = 170; // cells of it to the tile, so it is the same size on every surface
const tooth = (n, u, v, r) => n(u, v, fine, fine) * 0.75 + (r - 0.5) * 0.6;
const paper = (n, u, v, r) => cloud(n, u, v) * 0.35 + tooth(n, u, v, r) * 0.6;
const wash = (n, u, v, r) => cloud(n, u, v) * 0.45 + n(u, v, 40, 40) * 0.2 + tooth(n, u, v, r) * 0.9; // watercolour
const wool = (n, u, v, r) => n(u, v, 1, 7) * 0.45 + n(u, v, 3, 30) * 0.32 + n(u, v, 24, 110) * 0.3 + tooth(n, u, v, r) * 0.65;
const lumber = (n, u, v, r) => n(u + 0.02 * n(u, v, 2, 2), v, 34, 1) * 0.5 + n(u, v, 90, 2) * 0.4 + tooth(n, u, v, r) * 0.35;
const plywood = (n, u, v, r) => n(u, v, 130, 3) * 0.1 + n(u, v, 3, 1) * 0.25 + tooth(n, u, v, r) * 0.4;
const speck = k => (n, u, v, r) => cloud(n, u, v) * 0.3 + tooth(n, u, v, r) * 0.8 + (r > 1 - k ? -0.9 : 0);
const brushed = (n, u, v, r) => n(u, v, 3, 3) * 0.3 + n(u, v, 200, 5) * 0.12 + tooth(n, u, v, r) * 0.45;
const bumps = (n, u, v, r) => n(u, v, 16, 16) * 0.7 + n(u, v, 34, 34) * 0.4 + tooth(n, u, v, r) * 0.4;

// Many thin marks scattered over the tile, running on across its edges. mark = [length, width, lean, bend, colour] of one
function scatter(g, many, seed, mark) {
  const r = dice(seed);
  g.lineCap = "round";
  for (let i = 0; i < many; i++) {
    const x = r() * N, y = r() * N, [long, wide, turn, bend, colour] = mark(r), a = Math.cos(turn) * long, b = Math.sin(turn) * long;
    g.strokeStyle = colour; g.lineWidth = wide;
    for (const X of [x, x - N]) for (const Y of [y, y - N, y + N]) {
      if (X + long < 0 || Y + long < 0 || Y - long > N) continue;
      g.beginPath(); g.moveTo(X, Y); g.quadraticCurveTo(X + a / 2 - b * bend, Y + b / 2 + a * bend, X + a, Y + b); g.stroke();
    }
  }
}
// Pale broken threads that wander along a mineral wool board, row under row, over a loose weave of shorter ones
const fibres = g => {
  const r = dice(31);
  scatter(g, 2600, 37, q => [2 + q() * 9, 0.7 + q() * 0.6, (q() - 0.5) * 0.3, 0, q() < 0.6 ? `rgba(252,241,204,${0.08 + q() * 0.2})` : `rgba(140,114,54,${0.05 + q() * 0.13})`]);
  g.lineCap = "round";
  for (let y = 4; y < N - 4; y += 5 + r() * 8) for (let x = r() * 60, end = x + N; x < end;) {
    const long = 8 + r() * r() * 90, strong = 0.09 + r() * 0.24, tall = 1 + r() * 1.2; let Y = y + (r() - 0.5) * 3;
    for (const X of [x, x - N]) { g.strokeStyle = `rgba(253,243,208,${strong})`; g.lineWidth = tall; g.beginPath(); g.moveTo(X, Y); g.quadraticCurveTo(X + long / 2, Y + (r() - 0.5) * 5, X + long, Y + (r() - 0.5) * 3); g.stroke(); }
    x += long + r() * r() * 46;
  }
};
// The figure of a plywood face: faint lines that run nearly straight up the sheet, each its own way and unevenly apart, shaded
// on one side and fading in and out, with a few narrow pointed arches nested between them
const figure = g => {
  const r = dice(43), wave = () => { const a = r() * TAU, b = r() * TAU, c = 2 + r() * 3.5, d = 1 + r() * 1.7; return y => c * Math.sin(y / N * TAU + a) + d * Math.sin(y / N * TAU * 2 + b); };
  const line = (path, from, to, dark) => {
    const a = r() * TAU, b = r() * TAU, step = 4;
    for (let y = from; y < to; y += step) {
      const k = dark * (to - from < N ? Math.min(1, (to - y) / 85) : 1) * Math.max(0, 0.6 + 0.35 * Math.sin(y / N * TAU + a) + 0.25 * Math.sin(y / N * TAU * 2 + b));
      for (const [wide, off, much] of [[7, 3.5, 0.22], [3.5, 1.7, 0.32], [1.6, 0, 0.55]]) for (const X of [0, -N, N]) for (const Y of [0, -N]) { g.strokeStyle = `rgba(186,112,62,${k * much})`; g.lineWidth = wide; g.beginPath(); g.moveTo(path(y) - off + X, y + Y); g.lineTo(path(y + step) - off + X, y + step + Y); g.stroke(); }
    }
  };
  g.lineCap = "butt";
  const arches = [[95, 60, 170], [262, 300, 210], [430, 130, 150]];
  for (let x = 6; x < N - 8; x += 9 + r() * r() * 42) if (!arches.some(q => Math.abs(q[0] - x) < 17)) { const w = wave(), X = x; line(y => X + w(y), 0, N, 0.13 + r() * 0.17); }
  for (const [x, top, tall] of arches) { const w = wave(); for (let i = 0; i < 2; i++) for (const side of [-1, 1]) { const T = top + i * 44 + r() * 8, wide = 15.5 - i * 6.5; line(y => x + w(y) + side * wide * Math.sqrt(Math.min(1, Math.max(0, y - T) / (tall * 0.8))), T, T + tall, 0.19); } }
};
// Wood strands pressed into a board, 2 to 5 inches long and lying mostly along it
const strands = g => {
  const r = dice(61), tones = ["#F3DDB0", "#EBCF9B", "#DDB97E", "#E6C68F", "#D2A96C", "#F0D6A6"];
  g.lineWidth = 0.7;
  for (let i = 0; i < 900; i++) {
    const x = r() * N, y = r() * N, long = 42 + r() * 64, wide = 8 + r() * 13, turn = (r() + r() - 1) * 1.1, slant = r() * 9;
    g.fillStyle = tones[r() * 6 | 0]; g.strokeStyle = `rgba(140,98,48,${0.15 + r() * 0.3})`; g.globalAlpha = 0.75;
    for (const X of [x, x - N, x + N]) for (const Y of [y, y - N, y + N]) {
      if (Math.abs(X - N / 2) > N / 2 + 60 || Math.abs(Y - N / 2) > N / 2 + 60) continue;
      g.save(); g.translate(X, Y); g.rotate(turn); g.beginPath(); g.moveTo(-long / 2, -wide / 2); g.lineTo(long / 2 - slant, -wide / 2); g.lineTo(long / 2, wide / 2); g.lineTo(slant - long / 2, wide / 2); g.closePath(); g.fill(); g.stroke(); g.restore();
    }
  }
  g.globalAlpha = 1;
};

// Rounded stones packed together, each a little different, over the dark between them
function pebbles(g) {
  const r = dice(23), at = [];
  for (let i = 0; i < 9000 && at.length < 260; i++) { // the biggest first, never on top of each other
    const s = 27 - 19 * Math.min(1, i / 5000), x = r() * N, y = r() * N, gap = (a, b) => Math.min(Math.abs(a - b), N - Math.abs(a - b));
    if (at.every(q => Math.hypot(gap(q[0], x), gap(q[1], y)) > (q[2] + s) * 0.9)) at.push([x, y, s]);
  }
  for (const [x, y, s] of at) {
    const turn = r() * TAU, wide = s * (0.9 + r() * 0.16), high = s * (0.72 + r() * 0.2), t = 0.8 + r() * 0.3, warm = r() * 16, rgb = [214, 205 - warm * 0.4, 188 - warm].map(k => Math.min(255, k * t) | 0);
    for (const X of [x, x - N, x + N]) for (const Y of [y, y - N, y + N]) {
      if (X < -40 || Y < -40 || X > N + 40 || Y > N + 40) continue;
      const f = g.createRadialGradient(X - s * 0.35, Y - s * 0.4, s * 0.1, X, Y, s); f.addColorStop(0, `rgb(${rgb.map(k => Math.min(255, k + 22))})`); f.addColorStop(1, `rgb(${rgb.map(k => k * 0.78 | 0)})`);
      g.fillStyle = f; g.strokeStyle = "#5A5145"; g.lineWidth = 1.6; g.beginPath(); g.ellipse(X, Y, wide, high, turn, 0, TAU); g.fill(); g.stroke();
    }
  }
}

// look: [colour, inches to a tile, how strong the marks are, shade of each point, extra marks]
// The whole tile is one washer: dark ribs out from a pale centre
function rays(g) {
  const r = dice(31);
  for (let i = 0; i < 420; i++) { const a = Math.round(r() * 26) / 26 * Math.PI * 2 + r() * 0.06, d = N * (0.09 + r() * 0.36), e = d + N * (0.015 + r() * 0.04); g.strokeStyle = `rgba(10,11,12,${0.35 + r() * 0.5})`; g.lineWidth = N * 0.022; g.beginPath(); g.moveTo(N / 2 + d * Math.cos(a), N / 2 + d * Math.sin(a)); g.lineTo(N / 2 + e * Math.cos(a), N / 2 + e * Math.sin(a)); g.stroke(); }
  g.fillStyle = "#8B9093"; g.beginPath(); g.arc(N / 2, N / 2, N * 0.045, 0, 7); g.fill();
}
export const SURFACE = {
  batt: ["#D3BC84", 26, 0.085, wool, fibres], board: ["#D5BF87", 26, 0.085, wool, fibres],
  wood: ["#F0CB98", 16, 0.12, lumber], plywood: ["#F7D2A0", 64, 0.07, plywood, figure], ply: ["#E8C88F", 24, 0.06, paper, strands], zip: ["#86A878", 24, 0.05, paper], tape: ["#4B4F50", 24, 0.05, paper],
  siding: ["#9AA3AF", 30, 0.09, brushed], brick: ["#C08A73", 12, 0.15, speck(0.02)], mortar: ["#DEDAD0", 12, 0.08, paper], stucco: ["#F1EADC", 14, 0.1, speck(0.02)],
  metal: ["#C6C9CB", 24, 0.06, brushed], panel: ["#E3E6E7", 30, 0.05, brushed], cladding: ["#C2C8CC", 24, 0.06, brushed], roofing: ["#8D9296", 24, 0.07, brushed],
  washer: ["#3A3D3F", 24, 0.12, speck(0.05), rays],
  concrete: ["#D3D0C9", 22, 0.1, speck(0.015)], stone: ["#A39A8A", 13, 0.06, paper, pebbles], shingle: ["#7B7B7A", 14, 0.16, speck(0.03)],
  gypsum: ["#FAFAF8", 30, 0.03, paper], kraft: ["#E4D2B9", 30, 0.06, paper], sheath: ["#DAD9D1", 24, 0.07, paper], glassmat: ["#DCE3D2", 24, 0.07, paper], deck: ["#CFCDC7", 24, 0.08, paper],
  foam: ["#F5E9C2", 22, 0.07, bumps], wrb: ["#A9AFB2", 30, 0.05, paper], abi: ["#6EA5CF", 24, 0.1, wash], under: ["#D9DADB", 24, 0.06, paper], bpaper: ["#C2A988", 30, 0.09, paper],
  vcl: ["#F4F6F6", 30, 0.03, paper], poly: ["#E6F0F4", 30, 0.03, paper]
};
// The line round a surface: its own colour, deepened, as a pencil line over a wash looks. Greys and whites get a cool one
export function lineOf(look) {
  const [r, g, b] = [1, 3, 5].map(i => parseInt(SURFACE[look][0].slice(i, i + 2), 16)), warm = (r - b) / 255, k = 0.5, grey = (r + g + b) / 3;
  return warm > 0.12 ? `rgb(${r * 0.46 | 0},${g * 0.37 | 0},${b * 0.27 | 0})` : `rgb(${[r, g, b].map(q => (q * 0.4 + grey * 0.6) * k | 0)})`;
}
// The shade on a surface: its own colour, much deeper
export const shadeOf = look => "#" + [1, 3, 5].map(i => (parseInt(SURFACE[look][0].slice(i, i + 2), 16) * 0.3 | 0).toString(16).padStart(2, "0")).join("");
const made = {};
export function surface(look) {
  if (made[look]) return made[look];
  const [colour, size, strong, shade, extra] = SURFACE[look], c = document.createElement("canvas"); c.width = c.height = N;
  const g = c.getContext("2d"), base = [1, 3, 5].map(i => parseInt(colour.slice(i, i + 2), 16));
  if (extra) { g.fillStyle = colour; g.fillRect(0, 0, N, N); extra(g); }
  const wet = base[0] - base[2] > 40 ? [0.7, 1.02, 1.5] : [1, 1.16, 1.32], d = extra ? g.getImageData(0, 0, N, N) : g.createImageData(N, N), r = dice(77), n = noise(look.length * 991 + 17);
  fine = Math.round(size * 9);
  for (let y = 0, i = 0; y < N; y++) for (let x = 0; x < N; x++, i += 4) {
    const s = shade(n, x / N, y / N, r()) * strong;
    // Darker goes warm rather than grey, and yellow on wood and wool, as pencil on a colour wash does
    for (let k = 0; k < 3; k++) d.data[i + k] = (extra ? d.data[i + k] : base[k]) * (1 + s * (s < 0 ? wet[k] : 0.6));
    d.data[i + 3] = 255;
  }
  g.putImageData(d, 0, 0);
  const t = new CanvasTexture(c); t.wrapS = t.wrapT = RepeatWrapping; t.colorSpace = SRGBColorSpace; t.anisotropy = 8; t.repeat.setScalar(24 / size);
  return made[look] = t;
}
