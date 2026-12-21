// Copyright (c) 2026 Bayland Blue LLC
// SPDX-License-Identifier: MIT
//
// Made-up Vine orders, so the dashboard can be tried without a Vine account.
// They are kept in memory only and never saved.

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

/**
 * An ordersData object like fetchRecentOrders returns: 46 orders over the last
 * 30 days, about $7,243 in all, so the total starts over a $6,500 limit and
 * falls under it within days.
 */
export function makeSampleData(now = new Date()) {
  const rand = rng(7);
  const today = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 12);
  const count = 46;
  const targetCents = 724_318;
  const raw = [];
  for (let i = 0; i < count; i++) {
    const ageDays = Math.floor(29 * (1 - Math.pow(rand(), 1.7))); // more value in older days
    const big = rand() < 0.18;
    raw.push({ ageDays, value: big ? 250 + rand() * 450 : 20 + rand() * 140 });
  }
  const sum = raw.reduce((a, r) => a + r.value, 0);
  const orders = raw
    .map((r, i) => ({
      ts: today.getTime() - r.ageDays * 86400000 + Math.floor(rand() * 8 * 3600000) - 4 * 3600000,
      cents: Math.round((r.value / sum) * targetCents),
      asin: "",
      name: PRODUCTS[i % PRODUCTS.length],
    }))
    .sort((a, b) => b.ts - a.ts);
  return { orders, pagesRead: 6, complete: true, lookbackDays: 30, fetchedAt: now.getTime(), sample: true };
}
