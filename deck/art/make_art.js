const sharp = require("sharp");
// deterministic RNG
let seed = 7; const rnd = () => (seed = (seed * 16807) % 2147483647) / 2147483647;
function skyline(W, H, opts) {
  const { glowX, glowY, dim } = opts;
  let s = `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}">
  <defs>
   <linearGradient id="bg" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#0B1F33"/><stop offset="1" stop-color="#14324F"/></linearGradient>
   <radialGradient id="glow" cx="${glowX}" cy="${glowY}" r="0.42"><stop offset="0" stop-color="#E07A5F" stop-opacity="${0.55 * dim}"/><stop offset="0.5" stop-color="#C8553D" stop-opacity="${0.18 * dim}"/><stop offset="1" stop-color="#C8553D" stop-opacity="0"/></radialGradient>
   <linearGradient id="fade" x1="0" y1="0" x2="1" y2="0"><stop offset="0" stop-color="#0B1F33" stop-opacity="1"/><stop offset="0.42" stop-color="#0B1F33" stop-opacity="0.0"/></linearGradient>
  </defs>
  <rect width="${W}" height="${H}" fill="url(#bg)"/>
  <rect width="${W}" height="${H}" fill="url(#glow)"/>`;
  // dot grid
  for (let x = 40; x < W; x += 48) for (let y = 40; y < H * 0.62; y += 48)
    s += `<circle cx="${x}" cy="${y}" r="1.6" fill="#FFFFFF" opacity="${0.05 * dim}"/>`;
  // network nodes above skyline
  const nodes = [];
  for (let i = 0; i < 26; i++) nodes.push([W * (0.47 + rnd() * 0.5), H * (0.12 + rnd() * 0.42)]);
  for (let i = 0; i < nodes.length; i++) for (let j = i + 1; j < nodes.length; j++) {
    const d = Math.hypot(nodes[i][0] - nodes[j][0], nodes[i][1] - nodes[j][1]);
    if (d < W * 0.11) s += `<line x1="${nodes[i][0]}" y1="${nodes[i][1]}" x2="${nodes[j][0]}" y2="${nodes[j][1]}" stroke="#5FD3C2" stroke-width="1.4" opacity="${0.35 * dim}"/>`;
  }
  nodes.forEach(([x, y], i) => { const r = i % 5 === 0 ? 7 : 3.5; s += `<circle cx="${x}" cy="${y}" r="${r}" fill="${i % 5 === 0 ? "#F2CC8F" : "#5FD3C2"}" opacity="${0.9 * dim}"/>`; if (i % 5 === 0) s += `<circle cx="${x}" cy="${y}" r="16" fill="none" stroke="#F2CC8F" stroke-width="1.5" opacity="${0.35 * dim}"/>`; });
  // skyline layers
  const layers = [["#1B3A57", 0.70, 0.9], ["#16314B", 0.76, 1.0], ["#0F2740", 0.83, 1.1]];
  layers.forEach(([col, base, sc], li) => {
    let x = W * 0.34 + li * 20;
    while (x < W + 40) {
      const kind = rnd();
      const w = (60 + rnd() * 70) * sc, gy = H * base;
      if (kind < 0.55) { // house with roof
        const h = (70 + rnd() * 50) * sc;
        s += `<rect x="${x}" y="${gy - h}" width="${w}" height="${h + H}" fill="${col}"/>`;
        s += `<polygon points="${x - 8},${gy - h} ${x + w / 2},${gy - h - w * 0.55} ${x + w + 8},${gy - h}" fill="${col}"/>`;
        if (li === 2) { s += `<rect x="${x + w * 0.38}" y="${gy - h * 0.55}" width="${w * 0.24}" height="${h * 0.55}" fill="#0B1F33"/>`; }
        for (let k = 0; k < 2; k++) if (rnd() < 0.6) s += `<rect x="${x + w * (0.12 + k * 0.56)}" y="${gy - h * 0.8}" width="${w * 0.2}" height="${w * 0.18}" fill="#F2CC8F" opacity="${(0.55 + li * 0.15) * dim}"/>`;
      } else { // low-rise
        const h = (130 + rnd() * 120) * sc;
        s += `<rect x="${x}" y="${gy - h}" width="${w}" height="${h + H}" fill="${col}"/>`;
        for (let yy = gy - h + 14; yy < gy - 10; yy += 22) for (let xx = x + 10; xx < x + w - 14; xx += 18)
          if (rnd() < 0.3) s += `<rect x="${xx}" y="${yy}" width="8" height="10" fill="#F2CC8F" opacity="${(0.35 + li * 0.2) * dim}"/>`;
      }
      x += w + 10 + rnd() * 26;
    }
  });
  s += `<rect y="${H * 0.83}" width="${W}" height="${H}" fill="#0B1F33"/>`;
  s += `<rect width="${W}" height="${H}" fill="url(#fade)"/>`;
  return s + "</svg>";
}
function plainDark(W, H) {
  let s = `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}"><defs><linearGradient id="bg" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#0B1F33"/><stop offset="1" stop-color="#14324F"/></linearGradient>
  <radialGradient id="g" cx="0.95" cy="0.05" r="0.6"><stop offset="0" stop-color="#C8553D" stop-opacity="0.28"/><stop offset="1" stop-color="#C8553D" stop-opacity="0"/></radialGradient></defs>
  <rect width="${W}" height="${H}" fill="url(#bg)"/><rect width="${W}" height="${H}" fill="url(#g)"/>`;
  for (let x = 40; x < W; x += 48) for (let y = 40; y < H; y += 48) s += `<circle cx="${x}" cy="${y}" r="1.5" fill="#FFFFFF" opacity="0.045"/>`;
  return s + "</svg>";
}
(async () => {
  await sharp(Buffer.from(skyline(2667, 1500, { glowX: 0.78, glowY: 0.55, dim: 1 }))).png().toFile("title_bg.png");
  seed = 99; await sharp(Buffer.from(skyline(2667, 1500, { glowX: 0.8, glowY: 0.6, dim: 0.75 }))).png().toFile("closing_bg.png");
  await sharp(Buffer.from(plainDark(2667, 1500))).png().toFile("dark_bg.png");
  console.log("ok");
})();
