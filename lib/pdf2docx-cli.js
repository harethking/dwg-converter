// يشتغل كعملية منفصلة حتى ما يتأثر الخادم إذا الملف ثقيل أو تالف
// node pdf2docx-cli.js input.pdf output.docx
const fs = require("fs");
const zlib = require("zlib");
const JSZip = require("jszip");
const { loadPdfjs } = require("./pdfjs-ar");
const pdfToDocx = require("./pdf2docx");

const crcTable = Array.from({ length: 256 }, (_, n) => { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; return c >>> 0; });
function crc32(buf) { let c = 0xffffffff; for (let i = 0; i < buf.length; i++) c = crcTable[(c ^ buf[i]) & 255] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; }
function chunk(type, data) {
  const len = Buffer.alloc(4), crc = Buffer.alloc(4), t = Buffer.from(type, "latin1");
  len.writeUInt32BE(data.length);
  crc.writeUInt32BE(crc32(Buffer.concat([t, data])));
  return Buffer.concat([len, t, data, crc]);
}
// kind من pdf.js: ‏1 = أبيض وأسود (بت لكل بكسل)، ‏2 = RGB، ‏3 = RGBA
function toPng(img) {
  const { width: w, height: h, data, kind } = img;
  if (!data || !w || !h || w * h > 40e6) return null;
  const spec = { 1: [1, 0, (w + 7) >> 3], 2: [8, 2, w * 3], 3: [8, 6, w * 4] }[kind];
  if (!spec) return null;
  const [bits, color, stride] = spec;
  const src = Buffer.from(data.buffer, data.byteOffset, data.byteLength);
  const raw = Buffer.alloc((stride + 1) * h);
  for (let y = 0; y < h; y++) src.copy(raw, y * (stride + 1) + 1, y * stride, (y + 1) * stride);
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(w, 0); ihdr.writeUInt32BE(h, 4); ihdr[8] = bits; ihdr[9] = color;
  return { ext: "png", bytes: Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk("IHDR", ihdr), chunk("IDAT", zlib.deflateSync(raw, { level: 3 })), chunk("IEND", Buffer.alloc(0))]) };
}

(async () => {
  const pdfjs = loadPdfjs();
  const root = require("path").dirname(require.resolve("pdfjs-dist/package.json"));
  const pdf = await pdfjs.getDocument({
    data: new Uint8Array(fs.readFileSync(process.argv[2])),
    isEvalSupported: false, disableFontFace: true, useSystemFonts: false, isOffscreenCanvasSupported: false, verbosity: 0,
    cMapUrl: root + "/cmaps/", cMapPacked: true, standardFontDataUrl: root + "/standard_fonts/", maxImageSize: 40e6
  }).promise;
  const out = await pdfToDocx({ pdfjs, JSZip, pdf, imageOf: async (img) => toPng(img) });
  if (!out.textChars && !out.images) { console.error("EMPTY"); process.exit(3); }
  fs.writeFileSync(process.argv[3], out.bytes);
  process.exit(0);
})().catch((e) => { console.error(e && e.name === "PasswordException" ? "PASSWORD" : String((e && e.message) || e)); process.exit(e && e.name === "PasswordException" ? 4 : 1); });
