// Builds the two Christmas scenes (extension/scenes/christmas.css and snowypines.css). CSS gradients only, painted once;
// the only motion is snow: three tiles of flakes, each slid down by exactly one tile so it loops with no seam.
// Usage: node scripts/christmas-scenes.js extension/scenes
const fs = require("fs"), path = require("path"), out = process.argv[2];
let seed = 7; const rnd = () => ((seed = (seed * 16807) % 2147483647) - 1) / 2147483646;
const f = (n) => +n.toFixed(2);

// a pine: tiers of triangles (each a conic wedge in its own box, so it stops at the tier's bottom), a trunk, and lights.
// side: "left" | "right" (x measured from that edge, in vmin); base: vmin above the bottom; h, w: vmin
function pine({ side, x, base, h, w, c, c2, tiers = 4, lights = [], n = 0, trunk = "#2b1c14" }) {
  const g = [], L = [], th = h * .44;
  if (trunk) g.push(`linear-gradient(${trunk},${trunk}) ${side} ${f(x + w / 2 - w * .04)}vmin bottom ${f(base - 1)}vmin/${f(w * .08)}vmin ${f(h * .14)}vmin no-repeat`);
  for (let k = tiers - 1; k >= 0; k--) {
    const top = k * (h - th) / (tiers - 1), tw = w * (.42 + .58 * k / (tiers - 1)), bot = base + h - top - th;
    const a = Math.atan(tw / 2 / th) * 180 / Math.PI;
    g.unshift(`conic-gradient(from ${f(180 - a)}deg at 50% 0,${k % 2 && c2 ? c2 : c} 0 ${f(2 * a)}deg,#0000 0) ${side} ${f(x + (w - tw) / 2)}vmin bottom ${f(bot)}vmin/${f(tw)}vmin ${f(th)}vmin no-repeat`);
  }
  for (let i = 0; i < n; i++) {                                   // lights scattered inside the outline
    const dy = .12 + .84 * rnd(), half = (w / 2) * dy * .82, dx = (rnd() * 2 - 1) * half, col = lights[i % lights.length];
    const r = .32 + rnd() * .22;
    L.push(`radial-gradient(circle,${col} 0 ${f(r)}vmin,${col}66 ${f(r * 1.7)}vmin,#0000 ${f(r * 3.4)}vmin) ${side} ${f(x + w / 2 + dx - 2)}vmin bottom ${f(base + h * (1 - dy) - 2)}vmin/4vmin 4vmin no-repeat`);
  }
  return { tree: g, lights: L };
}
// a tile of flakes: [count, min radius, max radius, colour, soft]
function snow(tile, count, r0, r1, soft) {
  const g = [];
  for (let i = 0; i < count; i++) {
    const x = f(rnd() * 100), y = f(rnd() * 100), r = f(r0 + rnd() * (r1 - r0));
    g.push(soft ? `radial-gradient(circle at ${x}% ${y}%,#fff 0 ${f(r * .35)}vmin,#ffffff70 ${f(r * .7)}vmin,#0000 ${r}vmin)`
      : `radial-gradient(circle at ${x}% ${y}%,#fff 0 ${r}vmin,#0000 ${f(r + .16)}vmin)`);
  }
  return `background:${g.join(",")};background-size:${tile}vmin ${tile}vmin`;
}
const snowLayers = (S, a, b, c) => [
  `${S}>i:nth-child(${a[0]}){inset:-${a[1]}vmin 0 0;${snow(a[1], 10, .14, .26)};opacity:.8;animation:xs-${a[1]} ${a[2]}s linear infinite;will-change:transform}`,
  `${S}>i:nth-child(${b[0]}){inset:-${b[1]}vmin 0 0;${snow(b[1], 9, .3, .5)};opacity:.9;animation:xs-${b[1]} ${b[2]}s linear infinite;will-change:transform}`,
  `${S}>i:nth-child(${c[0]}){inset:-${c[1]}vmin 0 0;${snow(c[1], 5, .9, 1.4, true)};animation:xs-${c[1]} ${c[2]}s linear infinite;will-change:transform}`,
  ...[a, b, c].map((l) => `@keyframes xs-${l[1]}{to{transform:translate3d(0,${l[1]}vmin,0)}}`),
];

// ---------- Christmas Eve: an arched window at night, garland and lights around it, candles on the sill; outside, a town square
// with a great lit tree and snow falling. Layers: scene (outside), 1-3 snow, 4 the window and the room (in front of the snow).
{
  const S = "#ww-bg[data-scene=christmas]";
  const WALL = "#1d130e", FRAME = "#120b07", CX = 50, CY = 42, RX = 43, RY = 36, L0 = 50 - RX, R0 = 50 + RX, SILL = 90;
  const bh = f(CY / 100 * 100), ry2 = f(RY / CY * 100);           // the arch, drawn in a box the height of its top half
  const room = [];
  // garland: leafy puffs and warm lights along the arch and down both sides, just outside the frame
  const arc = [];
  for (let i = 0; i <= 34; i++) { const t = Math.PI * i / 34; arc.push([CX - RX * Math.cos(t), CY - RY * Math.sin(t), -Math.cos(t), -Math.sin(t)]); }
  for (let y = CY + 3; y <= SILL - 2; y += 3.2) arc.push([L0, y, -1, 0], [R0, y, 1, 0]);
  const puffs = [], bulbs = [];
  arc.forEach(([x, y, nx, ny], i) => {
    for (const [o, col, r] of [[.6, "#1d4a2c", 2.3], [1.6, "#2c6b3d", 1.7]]) puffs.push(`radial-gradient(circle at calc(${f(x)}% + ${f(nx * (o + rnd()))}vmin) calc(${f(y)}% + ${f(ny * (o + rnd()))}vmin),${col} 0 ${f(r * (.8 + rnd() * .4))}vmin,#0000 ${f(r * 1.25)}vmin)`);
    if (i % 2 == 0) { const col = ["#ffd98a", "#fff1c9", "#ffcf6b"][i % 3]; bulbs.push(`radial-gradient(circle at calc(${f(x)}% + ${f(nx * 1.4)}vmin) calc(${f(y)}% + ${f(ny * 1.4)}vmin),${col} 0 .45vmin,${col}88 .75vmin,${col}22 2.2vmin,#0000 3.4vmin)`); }
  });
  // candles on the sill, with a warm glow
  const candles = [];
  for (const [x, h] of [[11, 7], [14.5, 4.5], [85, 5.5], [88.5, 8]]) {
    candles.push(`radial-gradient(ellipse .55vmin 1vmin at ${x}% calc(${SILL}% - ${f(h + 1)}vmin),#fff6d0 0 40%,#ffb347 70%,#0000)`,
      `radial-gradient(circle at ${x}% calc(${SILL}% - ${f(h + 1)}vmin),#ffb34766,#ffb34718 7vmin,#0000 16vmin)`,
      `linear-gradient(90deg,#0000 calc(${x}% - 1.2vmin),#f3e6cc 0 calc(${x}% + 1.2vmin),#0000 0) 0 calc(${SILL}% - ${f(h)}vmin)/100% ${f(h)}vmin no-repeat`);
  }
  // a wrapped gift on the sill: a box whose bottom sits on the sill (bottom offset 10% of the free space + 10% of its height)
  const G = `left 30vmin bottom calc(${100 - SILL}% + .5vmin)/7vmin 5vmin no-repeat`;
  const gift = [`linear-gradient(90deg,#0000 44%,#e8b84a 0 56%,#0000 0) ${G}`, `linear-gradient(#0000 38%,#e8b84a 0 52%,#0000 0) ${G}`, `linear-gradient(#b3202c,#8e1b25) ${G}`];
  room.push(...bulbs, ...candles, ...gift, ...puffs,
    // the arch: wall outside an ellipse, a wooden frame on its edge
    `radial-gradient(${RX}% ${ry2}% at 50% 100%,#0000 calc(100% - 1.6vmin),${FRAME} 0 100%,${WALL} 0) 0 0/100% ${bh}% no-repeat`,
    // sides and sill
    `linear-gradient(#0000 ${SILL}%,#5a3a22 0 calc(${SILL}% + .5vmin),#3a2416 0 calc(${SILL}% + 3vmin),#140c08 0)`,
    `linear-gradient(90deg,${WALL} ${L0}%,${FRAME} 0 calc(${L0}% + 1.6vmin),#0000 0 calc(${R0}% - 1.6vmin),${FRAME} 0 ${R0}%,${WALL} 0)`,
    // glazing bars
    `linear-gradient(90deg,#0000 calc(28% - .5vmin),${FRAME} 0 calc(28% + .5vmin),#0000 0 calc(50% - .6vmin),${FRAME} 0 calc(50% + .6vmin),#0000 0 calc(72% - .5vmin),${FRAME} 0 calc(72% + .5vmin),#0000 0)`,
    `linear-gradient(#0000 calc(${CY}% - .6vmin),${FRAME} 0 calc(${CY}% + .6vmin),#0000 0 calc(66% - .5vmin),${FRAME} 0 calc(66% + .5vmin),#0000 0)`,
    // the room's warm light on the wall
    `radial-gradient(40% 50% at 0 100%,#ff9f4318,#0000)`, `radial-gradient(40% 50% at 100% 100%,#ff9f4318,#0000)`);
  // outside: the tree (right of centre), string lights across the square, the town, the sky
  const T = pine({ side: "right", x: 18, base: 9, h: 62, w: 40, c: "#123d26", c2: "#17492e", tiers: 5, n: 46, lights: ["#ffd98a", "#fff1c9", "#ff5a5f", "#ffcf6b", "#e8b84a"] });
  const star = `radial-gradient(circle,#fff8dc 0 .7vmin,#ffe08a 1vmin,#ffd98a44 3vmin,#0000 7vmin) right 32vmin bottom 64vmin/16vmin 16vmin no-repeat`;
  const town = [];
  let x = 0;
  while (x < 200) {
    const w = 14 + rnd() * 16, h = 30 + rnd() * 18, c = ["#231b2b", "#2a2030", "#1f1a28"][town.length % 3];
    const lit = rnd() > .3 ? "#ffd27a" : "#c98f4a";
    town.push(`repeating-linear-gradient(${c} 0 1.6vmin,#0000 0 3.4vmin) left ${f(x + 1.5)}vmin bottom 4vmin/${f(w - 3)}vmin ${f(h - 7)}vmin no-repeat`,
      `repeating-linear-gradient(90deg,#0000 0 1.3vmin,${lit} 0 2.5vmin,#0000 0 3.9vmin,#5b4636 0 5.1vmin,#0000 0 6.5vmin,${lit} 0 7.7vmin,#0000 0 9vmin) left ${f(x + 1.5)}vmin bottom 4vmin/${f(w - 3)}vmin ${f(h - 7)}vmin no-repeat`,
      `linear-gradient(${c},${c}) left ${f(x)}vmin bottom 0/${f(w)}vmin ${f(h)}vmin no-repeat`);
    x += w;
  }
  const strings = [];
  for (let i = 0; i < 40; i++) { const xx = i * 2.5, sag = Math.sin((i % 20) / 20 * Math.PI) * 6; strings.push(`radial-gradient(circle at ${f(xx + 1.25)}% calc(100% - ${f(40 - sag)}vmin),#ffe4a0 0 .3vmin,#ffe4a044 .8vmin,#0000 1.4vmin)`); }
  const sky = [`radial-gradient(circle at 18% 22%,#fff 0 .12vmin,#0000 .25vmin) 0 0/23vmin 19vmin`, `radial-gradient(circle at 70% 60%,#ffffffb0 0 .1vmin,#0000 .22vmin) 0 0/31vmin 27vmin`];
  const bgL = [star, ...T.lights, ...T.tree,
    `radial-gradient(28vmin 18vmin at calc(100% - 38vmin) calc(100% - 12vmin),#ffcf6b40,#0000)`,
    `linear-gradient(#0000 calc(100% - 9vmin),#b9c3d6 0,#e7ecf4)`,
    ...strings, ...town,
    `radial-gradient(60% 40% at 70% 100%,#ffb34733,#0000)`, ...sky, `linear-gradient(#040a1c,#0b1736 55%,#1d2244)`];
  const css = [
    `/* Christmas Eve: an arched window at night with a garland and warm lights, candles on the sill; outside, a town square with a great lit tree. Painted once; the only motion is the snow. assets: keep layer 4 */`,
    `${S}{background:${bgL.join(",")}}`,
    ...snowLayers(S, [1, 26, 30], [2, 48, 19], [3, 90, 13]),
    `${S}>i:nth-child(4){background:${room.join(",")}}`,
  ].join("\n") + "\n";
  fs.writeFileSync(path.join(out, "christmas.css"), css); console.log("christmas", css.length);
}

// ---------- Snowy Pines: a misty watercolour forest of pines strung with golden lights, soft bokeh, snow falling.
// Layers: scene (mist, bokeh, far pines), 1 near pines and the snowy ground, 2-4 snow (in front of everything).
{
  const S = "#ww-bg[data-scene=snowypines]";
  const far = [], mid = [], near = [], lights = [];
  const gold = ["#ffd65a", "#ffe58f", "#f6c343", "#fff2b8"];
  // far pines: pale and small, across the whole width from both sides
  for (let i = 0; i < 12; i++) { const side = i % 2 ? "right" : "left"; const p = pine({ side, x: (i >> 1) * 15 + rnd() * 6, base: 14 + rnd() * 6, h: 34 + rnd() * 16, w: 13 + rnd() * 5, c: i % 3 ? "#a9cbbf" : "#9cc2b5", tiers: 5, trunk: "" }); far.push(...p.tree); }
  for (let i = 0; i < 8; i++) { const side = i % 2 ? "right" : "left"; const p = pine({ side, x: (i >> 1) * 22 + 8 + rnd() * 6, base: 8 + rnd() * 5, h: 44 + rnd() * 16, w: 18 + rnd() * 5, c: "#6fa596", c2: "#78ad9e", tiers: 7, trunk: "", n: 6, lights: ["#ffe58f", "#fff2b8"] }); mid.push(...p.tree); lights.push(...p.lights); }
  const nearL = [];
  for (const [side, x, h, w] of [["left", -3, 82, 30], ["left", 22, 60, 22], ["right", -2, 88, 32], ["right", 26, 58, 21], ["left", 46, 44, 16], ["right", 50, 46, 17]]) {
    const p = pine({ side, x, base: 4, h, w, c: "#1f5a4c", c2: "#246454", tiers: 9, trunk: "#2c3a33", n: Math.round(h / 4.5), lights: gold });
    near.push(...p.tree); nearL.push(...p.lights);
  }
  const bokeh = [];
  for (let i = 0; i < 14; i++) { const r = 4 + rnd() * 9; bokeh.push(`radial-gradient(circle at ${f(rnd() * 100)}% ${f(rnd() * 60)}%,#fffbe8${["66", "44", "33"][i % 3]} 0 ${f(r * .55)}vmin,#0000 ${f(r)}vmin)`); }
  const css = [
    `/* Snowy Pines: a misty watercolour forest of pines strung with golden lights, soft bokeh, snow falling. Painted once; the only motion is the snow. assets: keep layer 4 */`,
    `${S}{background:${[...bokeh, `linear-gradient(#0000 40%,#e9f3ef99 75%,#0000 100%)`, ...lights, ...mid,
      `linear-gradient(#0000 30%,#eef6f2b3 70%,#0000)`, ...far,
      `radial-gradient(70% 50% at 50% 30%,#fffdf0,#0000 70%)`, `linear-gradient(#e6f0ea,#c9e0d7 45%,#a9cdbf 80%,#d8e9e2)`].join(",")}}`,
    `${S}>i:nth-child(1){background:${[...nearL, ...near, `radial-gradient(80% 9vmin at 30% 100%,#f7fbf9 0 60%,#0000 100%)`, `radial-gradient(70% 7vmin at 85% 100%,#eef6f3 0 60%,#0000 100%)`, `linear-gradient(#0000 calc(100% - 7vmin),#d9ebe4 0,#f4f9f7)`].join(",")}}`,
    ...snowLayers(S, [2, 26, 30], [3, 48, 19], [4, 90, 13]),
  ].join("\n") + "\n";
  fs.writeFileSync(path.join(out, "snowypines.css"), css); console.log("snowypines", css.length);
}
