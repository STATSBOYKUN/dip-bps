import fs from "node:fs";
import path from "node:path";
import zlib from "node:zlib";
import esbuild from "esbuild";

const ROOT = process.cwd();
const SRC = path.join(ROOT, "src");
const OUT = path.join(ROOT, "extension");

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i += 1) {
    c ^= buf[i];
    for (let k = 0; k < 8; k += 1) {
      c = (c >>> 1) ^ (c & 1 ? 0xedb88320 : 0);
    }
  }
  return (c ^ 0xffffffff) >>> 0;
}

function pngChunk(type, data) {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length, 0);
  const typeBuf = Buffer.from(type, "ascii");
  const crcBuf = Buffer.alloc(4);
  const combined = Buffer.concat([typeBuf, data]);
  crcBuf.writeUInt32BE(crc32(combined), 0);
  return Buffer.concat([len, combined, crcBuf]);
}

function generateIconPng(size) {
  const raw = Buffer.alloc(size * (1 + size * 4));
  const rCorner = Math.max(2, Math.round(size * 0.18));

  for (let y = 0; y < size; y += 1) {
    const rowStart = y * (1 + size * 4);
    raw[rowStart] = 0; // filter None
    for (let x = 0; x < size; x += 1) {
      const idx = rowStart + 1 + x * 4;
      // Rounded rect mask
      const dx = x < rCorner ? rCorner - x : x >= size - rCorner ? x - (size - rCorner - 1) : 0;
      const dy = y < rCorner ? rCorner - y : y >= size - rCorner ? y - (size - rCorner - 1) : 0;
      const inside = dx * dx + dy * dy <= rCorner * rCorner;
      if (!inside) {
        raw[idx] = 0;
        raw[idx + 1] = 0;
        raw[idx + 2] = 0;
        raw[idx + 3] = 0;
        continue;
      }

      // Gold gradient background (#A67C00 -> #C8960C)
      const t = (x + y) / (2 * size);
      let r = Math.round(166 + (208 - 166) * t);
      let g = Math.round(124 + (160 - 124) * t);
      let b = Math.round(0 + (20 - 0) * t);

      // Three ascending white/cream data bars inside icon
      const nx = x / size;
      const ny = y / size;
      const inBar1 = nx >= 0.22 && nx <= 0.34 && ny >= 0.52 && ny <= 0.78;
      const inBar2 = nx >= 0.43 && nx <= 0.55 && ny >= 0.36 && ny <= 0.78;
      const inBar3 = nx >= 0.64 && nx <= 0.76 && ny >= 0.22 && ny <= 0.78;
      if (inBar1 || inBar2 || inBar3) {
        r = 255;
        g = 251;
        b = 235;
      }

      raw[idx] = r;
      raw[idx + 1] = g;
      raw[idx + 2] = b;
      raw[idx + 3] = 255;
    }
  }

  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(size, 0);
  ihdr.writeUInt32BE(size, 4);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 6; // RGBA
  ihdr[10] = 0;
  ihdr[11] = 0;
  ihdr[12] = 0;

  const compressed = zlib.deflateSync(raw, { level: 9 });
  return Buffer.concat([
    Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
    pngChunk("IHDR", ihdr),
    pngChunk("IDAT", compressed),
    pngChunk("IEND", Buffer.alloc(0))
  ]);
}

async function build() {
  fs.rmSync(OUT, { recursive: true, force: true });
  fs.mkdirSync(path.join(OUT, "icons"), { recursive: true });

  for (const size of [16, 48, 128]) {
    fs.writeFileSync(path.join(OUT, "icons", `icon${size}.png`), generateIconPng(size));
  }

  fs.copyFileSync(path.join(SRC, "manifest.json"), path.join(OUT, "manifest.json"));
  fs.copyFileSync(path.join(SRC, "popup.html"), path.join(OUT, "popup.html"));

  await esbuild.build({
    entryPoints: [path.join(SRC, "page-hook.js")],
    bundle: false,
    minify: true,
    platform: "browser",
    target: ["chrome114"],
    outfile: path.join(OUT, "page-hook.js")
  });

  await esbuild.build({
    entryPoints: [path.join(SRC, "popup.js")],
    bundle: true,
    minify: true,
    format: "iife",
    platform: "browser",
    target: ["chrome114"],
    outfile: path.join(OUT, "popup.js")
  });

  await esbuild.build({
    entryPoints: [path.join(SRC, "background.js")],
    bundle: true,
    minify: true,
    format: "iife",
    platform: "browser",
    target: ["chrome114"],
    outfile: path.join(OUT, "background.js")
  });

  await esbuild.build({
    entryPoints: [path.join(SRC, "content.js")],
    bundle: true,
    minify: true,
    format: "iife",
    platform: "browser",
    target: ["chrome114"],
    loader: { ".css": "text" },
    outfile: path.join(OUT, "content.js")
  });

  const stats = fs.readdirSync(OUT).map((f) => {
    const p = path.join(OUT, f);
    const st = fs.statSync(p);
    return st.isFile() ? `${f}: ${(st.size / 1024).toFixed(1)} KB` : `${f}/`;
  });
  console.log("Build selesai -> extension/:\n" + stats.join("\n"));
}

build().catch((err) => {
  console.error(err);
  process.exit(1);
});
