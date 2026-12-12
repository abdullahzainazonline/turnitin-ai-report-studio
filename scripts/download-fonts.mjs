import fs from "node:fs";
import path from "node:path";

const FONTS_DIR = path.join(process.cwd(), "public", "fonts");
fs.mkdirSync(FONTS_DIR, { recursive: true });

const TARGET_FONTS = [
  {
    name: "LexendDeca-Medium.ttf",
    url: "https://github.com/google/fonts/raw/main/ofl/lexenddeca/static/LexendDeca-Medium.ttf",
  },
];

async function downloadFont({ name, url }) {
  const dest = path.join(FONTS_DIR, name);
  if (fs.existsSync(dest) && fs.statSync(dest).size > 10000) {
    return;
  }
  try {
    const res = await fetch(url, { redirect: "follow" });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const buf = Buffer.from(await res.arrayBuffer());
    if (buf.length < 10000) throw new Error("Downloaded file too small");
    fs.writeFileSync(dest, buf);
    console.log(`[fonts] Downloaded ${name} (${buf.length} bytes)`);
  } catch (err) {
    console.warn(`[fonts] Could not download ${name} (${err.message}); using bundled NotoSans fallback.`);
  }
}

await Promise.all(TARGET_FONTS.map(downloadFont));
