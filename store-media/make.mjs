// Builds the Chrome Web Store images from the real dashboard, fed sample data.
// Run from the repo root:  node store-media/make.mjs
// Output: store-media/out/*.png

import { createServer } from "node:http";
import { readFile, writeFile, mkdir } from "node:fs/promises";
import { existsSync } from "node:fs";

import { extname, join, resolve } from "node:path";

const ROOT = resolve(import.meta.dirname, "..");
const OUT = join(ROOT, "store-media", "out");
const BUILD = join(ROOT, "store-media", "build");
const CHROME = [
  "C:/Program Files/Google/Chrome/Application/chrome.exe",
  "C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe",
].find(existsSync);

// ------------------------------------------------------------ sample data

const PRODUCTS = [
  "Cordless Stick Vacuum, 6-in-1 Lightweight",
  "Stainless Steel Insulated Water Bottle, 32 oz",
  "Bluetooth Over-Ear Headphones with ANC",
  "Ceramic Nonstick Frying Pan Set, 3 Piece",
  "Smart LED Light Strip, 32.8 ft",
  "Ergonomic Office Chair with Lumbar Support",
  "Electric Gooseneck Kettle, Temperature Control",
  "Portable Power Bank, 20000mAh USB-C",
  "Memory Foam Bed Pillow, Queen, 2 Pack",
  "Kids' Building Blocks Set, 500 Pieces",
  "Air Fryer, 6 Quart Digital",
  "Wireless Security Camera, 2K Outdoor",
  "Yoga Mat, Extra Thick Non-Slip",
  "Mechanical Keyboard, Hot-Swappable",
  "Cast Iron Dutch Oven, 5.5 Qt",
  "Robot Vacuum with Self-Empty Base",
  "Electric Toothbrush, 4 Modes",
  "Standing Desk Converter, 32 inch",
  "Hiking Backpack, 40L Waterproof",
  "Digital Kitchen Scale, Stainless",
  "Noise Machine for Sleep, 30 Sounds",
  "Cordless Drill Driver Kit, 20V",
  "Silicone Baking Mats, Set of 4",
  "Car Phone Mount, Magnetic",
  "Weighted Blanket, 15 lb",
  "Countertop Ice Maker, 26 lb/day",
  "Garden Hose Nozzle, 10 Patterns",
  "Shower Head with Handheld, High Pressure",
  "LED Desk Lamp with Wireless Charger",
  "Resistance Bands Set, 5 Levels",
];

function rng(seed) {
  return () => {
    seed = (seed * 1664525 + 1013904223) >>> 0;
    return seed / 2 ** 32;
  };
}

/** Orders over the last 30 days, scaled so the window adds up to `targetCents`. */
function sampleOrders(seed, count, targetCents, frontLoad) {
  const rand = rng(seed);
  const now = new Date();
  const today = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 12);
  const raw = [];
  for (let i = 0; i < count; i++) {
    // frontLoad > 1 puts more of the value in older days, so the total falls off sooner.
    const ageDays = Math.floor(29 * (1 - Math.pow(rand(), frontLoad)));
    const big = rand() < 0.18;
    raw.push({ ageDays, value: big ? 250 + rand() * 450 : 20 + rand() * 140 });
  }
  const sum = raw.reduce((a, r) => a + r.value, 0);
  return raw
    .map((r, i) => {
      const ts = today.getTime() - r.ageDays * 86400000 + Math.floor(rand() * 8 * 3600000) - 4 * 3600000;
      return {
        ts,
        cents: Math.round((r.value / sum) * targetCents),
        asin: `B0DEMO${String(1000 + i * 37).slice(-4)}`,
        name: PRODUCTS[i % PRODUCTS.length],
      };
    })
    .sort((a, b) => b.ts - a.ts);
}

function stubFor(scene) {
  const orders = sampleOrders(scene.seed, scene.count, scene.targetCents, scene.frontLoad);
  const saved = {
    settings: scene.settings || {},
    ordersData: { orders, pagesRead: Math.ceil(orders.length / 10) + 1, complete: true, lookbackDays: 30, fetchedAt: Date.now() - 25 * 60000 },
    lastCheck: { checkedAt: Date.now() - 25 * 60000, capStatus: scene.capStatus, error: null },
  };
  return `<script>
window.chrome = { storage: { local: {
  get: async () => (${JSON.stringify(saved)}),
  set: async () => {},
} } };
</script>${scene.css ? `<style>${scene.css}</style>` : ""}`;
}

// ------------------------------------------------------------ scenes

const SCENES = [
  { name: "screenshot-1-over-limit", seed: 7, count: 46, targetCents: 724_318, frontLoad: 1.7, capStatus: "CAPPED" },
  {
    name: "screenshot-2-tables", seed: 7, count: 46, targetCents: 724_318, frontLoad: 1.7, capStatus: "CAPPED",
    css: `.kpis, #banners, main > #content > section.card:first-of-type { display: none !important; } .card .scroll { max-height: 600px; }`,
  },
  { name: "screenshot-3-warning-dark", seed: 21, count: 38, targetCents: 618_950, frontLoad: 1.3, capStatus: "OPEN", dark: true },
];

const MIME = { ".html": "text/html", ".js": "text/javascript", ".css": "text/css", ".png": "image/png" };

async function main() {
  if (!CHROME) throw new Error("Chrome or Edge not found");
  await mkdir(OUT, { recursive: true });
  await mkdir(BUILD, { recursive: true });

  const dashboard = await readFile(join(ROOT, "extension", "dashboard.html"), "utf8");
  for (const scene of SCENES) {
    const html = dashboard.replace("<head>", `<head>\n  <base href="/extension/">\n  ${stubFor(scene)}`);
    await writeFile(join(BUILD, `${scene.name}.html`), html);
  }

  const server = createServer(async (req, res) => {
    const path = join(ROOT, decodeURIComponent(new URL(req.url, "http://x").pathname));
    try {
      const body = await readFile(path);
      res.writeHead(200, { "content-type": MIME[extname(path)] || "application/octet-stream" });
      res.end(body);
    } catch {
      res.writeHead(404).end();
    }
  });
  await new Promise((r) => server.listen(0, "127.0.0.1", r));
  const base = `http://127.0.0.1:${server.address().port}`;

  const shots = [
    ...SCENES.map((s) => ({ name: s.name, url: `/store-media/build/${s.name}.html`, w: 1280, h: 800, dark: s.dark })),
    { name: "promo-small-440x280", url: "/store-media/promo-small.html", w: 440, h: 280 },
    { name: "promo-marquee-1400x560", url: "/store-media/promo-marquee.html", w: 1400, h: 560 },
  ];
  for (const shot of shots) {
    const file = join(OUT, `${shot.name}.png`);
    const args = [
      "--headless=new", "--disable-gpu", "--hide-scrollbars", "--no-first-run", "--mute-audio",
      `--user-data-dir=${join(BUILD, "profile")}`,
      `--window-size=${shot.w},${shot.h}`, "--force-device-scale-factor=1",
      "--virtual-time-budget=4000", `--screenshot=${file}`,
      ...(shot.dark ? ["--force-dark-mode", "--blink-settings=preferredColorScheme=0"] : ["--blink-settings=preferredColorScheme=1"]),
      base + shot.url,
    ];
    await new Promise((r) => setImmediate(r));
    const result = await runAsync(CHROME, args);
    console.log(result === 0 ? "wrote" : "FAILED", file);
  }
  server.close();
}

// Chrome must run while the server keeps answering, so spawn without blocking.
import { spawn } from "node:child_process";
function runAsync(cmd, args) {
  return new Promise((r) => spawn(cmd, args, { stdio: "ignore" }).on("exit", r));
}

main().catch((e) => { console.error(e); process.exit(1); });
