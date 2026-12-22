// خادم تحويل ملفات ZIGRAX CAD
//   POST /convert       DWG  -> DXF
//   POST /pdf-to-docx   PDF  -> Word
//   POST /docx-to-pdf   Word -> PDF
//   POST /to-pdf        Word أو PowerPoint أو Excel (القديم والجديد) -> PDF
//   GET  /              فحص سريع وإيقاظ     GET /health  النسخة والمميزات
const express = require("express");
const multer = require("multer");
const { spawn } = require("child_process");
const fs = require("fs");
const fsp = require("fs/promises");
const path = require("path");
const os = require("os");
const crypto = require("crypto");
const zlib = require("zlib");
const { pipeline } = require("stream");

const app = express();
const VERSION = require("./package.json").version;
const PORT = process.env.PORT || 3000;
const API_KEY = process.env.API_KEY || "";
const MAX_MB = Number(process.env.MAX_MB) || 50;
const SOFFICE = process.env.SOFFICE || "soffice";
const DWG2DXF = process.env.DWG2DXF || "dwg2dxf";
const LO_PROFILE = process.env.LO_PROFILE || path.join(os.tmpdir(), "zx-lo-profile");
const WORK = path.join(os.tmpdir(), "zx-work");
fs.rmSync(WORK, { recursive: true, force: true });
fs.mkdirSync(WORK, { recursive: true });

const upload = multer({ dest: WORK, limits: { fileSize: MAX_MB * 1024 * 1024, files: 1, fields: 5 } });

app.disable("x-powered-by");
// السماح للتطبيق (WebView) بالاتصال بالخادم
app.use((req, res, next) => {
  res.setHeader("Access-Control-Allow-Origin", "*");
  res.setHeader("Access-Control-Allow-Headers", "Content-Type, X-Api-Key");
  res.setHeader("Access-Control-Allow-Methods", "GET, POST, OPTIONS");
  res.setHeader("Access-Control-Expose-Headers", "X-Raw-Length");
  if (req.method === "OPTIONS") return res.sendStatus(204);
  next();
});

app.get("/", (req, res) => res.send("DWG converter is running"));
app.get("/health", (req, res) => res.json({ ok: true, version: VERSION, routes: ["/convert", "/pdf-to-docx", "/docx-to-pdf", "/to-pdf"], waiting: queue.length, busy }));

class UserError extends Error {
  constructor(status, message) { super(message); this.status = status; }
}

// ---------- طابور: تحويل واحد بكل مرة حتى تكفي الذاكرة (512 ميغابايت) ----------
const queue = [];
const MAX_WAITING = 12;
let busy = false;
function enqueue(job) {
  if (queue.length >= MAX_WAITING) return Promise.reject(new UserError(503, "الخادم مشغول حالياً، جرّب بعد دقيقة"));
  return new Promise((resolve, reject) => { queue.push({ job, resolve, reject }); pump(); });
}
async function pump() {
  if (busy) return;
  const next = queue.shift();
  if (!next) return;
  busy = true;
  try { next.resolve(await next.job()); } catch (e) { next.reject(e); } finally { busy = false; pump(); }
}

// يشغّل برنامجاً بمهلة، وإذا علق يقتله مع كل عملياته الفرعية
function run(cmd, args, timeoutMs, cwd) {
  return new Promise((resolve) => {
    const env = { PATH: process.env.PATH, HOME: os.tmpdir(), LANG: "C.UTF-8", TMPDIR: cwd };
    const p = spawn(cmd, args, { cwd, env, detached: true, stdio: ["ignore", "ignore", "pipe"] });
    let err = "", timedOut = false;
    const timer = setTimeout(() => { timedOut = true; try { process.kill(-p.pid, "SIGKILL"); } catch (e) {} }, timeoutMs);
    p.stderr.on("data", (d) => { if (err.length < 4000) err += d; });
    p.on("error", (e) => { clearTimeout(timer); resolve({ code: -1, err: e.message, timedOut }); });
    p.on("close", (code) => { clearTimeout(timer); resolve({ code, err, timedOut }); });
  });
}

async function head(file, n) {
  const h = await fsp.open(file, "r");
  try { const b = Buffer.alloc(n); const { bytesRead } = await h.read(b, 0, n, 0); return b.subarray(0, bytesRead); } finally { await h.close(); }
}

// نحدد النوع من محتوى الملف نفسه، مو من اسمه فقط
const isZip = (b) => b.length > 4 && b[0] === 0x50 && b[1] === 0x4b;
const isOle = (b) => b.length > 8 && b.readUInt32BE(0) === 0xd0cf11e0;
const OFFICE = { docx: isZip, pptx: isZip, ppsx: isZip, xlsx: isZip, odt: isZip, odp: isZip, ods: isZip, doc: isOle, ppt: isOle, pps: isOle, xls: isOle, rtf: (b) => b.subarray(0, 5).toString("latin1") === "{\\rtf" };

async function convertDwg(input, dir) {
  const b = await head(input, 6);
  if (!/^AC\d/.test(b.toString("latin1"))) throw new UserError(415, "الملف مو DWG صحيح أو تالف");
  const out = path.join(dir, "out.dxf");
  const r = await run(DWG2DXF, ["-y", "-o", out, input], 240000, dir);
  // LibreDWG قد يرجع رمز خطأ مع تحذيرات بسيطة رغم نجاح التحويل، فنعتمد على وجود الملف
  if (r.timedOut) throw new UserError(504, "الملف كبير وأخذ وقت أطول من المسموح");
  if (!(await sizeOf(out))) { console.error("dwg2dxf:", r.err.slice(0, 500)); throw new UserError(422, "تعذّر تحويل ملف DWG (ممكن يكون تالف أو نسخة غير مدعومة)"); }
  // نرسل البايتات كما هي حتى لا يتلف النص العربي في الملفات القديمة (ANSI_1256)
  return { file: out, type: "application/octet-stream" };
}

async function pdfToDocx(input, dir) {
  const b = await head(input, 1024);
  if (!b.includes("%PDF")) throw new UserError(415, "الملف مو PDF صحيح");
  const out = path.join(dir, "out.docx");
  const r = await run(process.execPath, ["--max-old-space-size=300", path.join(__dirname, "lib", "pdf2docx-cli.js"), input, out], 240000, dir);
  if (r.timedOut) throw new UserError(504, "الملف كبير وأخذ وقت أطول من المسموح");
  if (r.code === 4) throw new UserError(422, "ملف PDF محمي بكلمة سر");
  if (r.code === 3) throw new UserError(422, "ملف PDF ما بيه نص ولا صور تتحول إلى Word");
  if (!(await sizeOf(out))) { console.error("pdf2docx:", r.err.slice(0, 500)); throw new UserError(422, "تعذّر تحويل ملف PDF إلى Word"); }
  return { file: out, type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" };
}

async function officeToPdf(input, dir, ext) {
  const check = OFFICE[ext];
  if (!check) throw new UserError(415, "صيغة غير مدعومة للتحويل إلى PDF");
  const b = await head(input, 16);
  let real = ext;
  if (!check(b)) {
    // ملف قديم محفوظ بامتداد جديد أو العكس
    const swap = { docx: "doc", pptx: "ppt", xlsx: "xls", doc: "docx", ppt: "pptx", xls: "xlsx" }[ext];
    if (swap && OFFICE[swap](b)) real = swap; else throw new UserError(415, "الملف تالف أو محتواه ما يطابق صيغته");
  }
  const src = path.join(dir, "in." + real);
  await fsp.rename(input, src);
  const args = ["-env:UserInstallation=file://" + LO_PROFILE, "--headless", "--norestore", "--nolockcheck", "--nodefault", "--nofirststartwizard", "--convert-to", "pdf", "--outdir", dir, src];
  const out = path.join(dir, "in.pdf");
  let r = await run(SOFFICE, args, 240000, dir);
  if (!r.timedOut && !(await sizeOf(out))) r = await run(SOFFICE, args, 240000, dir);   // أول تشغيل قد يخرج بدون تحويل
  if (r.timedOut) throw new UserError(504, "الملف كبير وأخذ وقت أطول من المسموح");
  if (!(await sizeOf(out))) { console.error("soffice:", r.code, r.err.slice(0, 500)); throw new UserError(422, "تعذّر تحويل الملف إلى PDF (ممكن محمي بكلمة سر أو تالف)"); }
  return { file: out, type: "application/pdf" };
}

async function sizeOf(f) { try { return (await fsp.stat(f)).size; } catch (e) { return 0; } }

function send(req, res, result, size) {
  return new Promise((resolve) => {
    res.type(result.type);
    res.setHeader("X-Raw-Length", String(size));
    res.setHeader("Cache-Control", "no-store");
    const src = fs.createReadStream(result.file);
    // DXF نص كبير: الضغط يصغّره حوالي 5 إلى 10 مرات فيصير التنزيل أسرع
    const gzip = result.file.endsWith(".dxf") && size > 1400 && /\bgzip\b/.test(req.get("Accept-Encoding") || "");
    if (gzip) {
      res.setHeader("Content-Encoding", "gzip");
      res.setHeader("Vary", "Accept-Encoding");
      pipeline(src, zlib.createGzip({ level: 3 }), res, () => resolve());
    } else {
      res.setHeader("Content-Length", String(size));
      pipeline(src, res, () => resolve());
    }
  });
}

function route(url, convert) {
  app.post(url, (req, res) => {
    if (API_KEY && req.get("X-Api-Key") !== API_KEY) return res.status(401).send("unauthorized");
    upload.single("file")(req, res, async (err) => {
      if (err) return res.status(err.code === "LIMIT_FILE_SIZE" ? 413 : 400).send(err.code === "LIMIT_FILE_SIZE" ? "الملف أكبر من " + MAX_MB + " ميغابايت" : "تعذّر رفع الملف");
      if (!req.file) return res.status(400).send("ما وصل ملف");
      const dir = path.join(WORK, crypto.randomUUID());
      let gone = false;
      res.on("close", () => { gone = true; });
      const t0 = Date.now();
      try {
        await fsp.mkdir(dir);
        const input = path.join(dir, "input");
        await fsp.rename(req.file.path, input);
        const ext = (path.extname(req.file.originalname || "").slice(1) || "").toLowerCase();
        // إذا المستخدم ألغى وهو بالطابور ما نتعب الخادم
        const result = await enqueue(() => { if (gone) throw new UserError(499, "أُلغي"); return convert(input, dir, ext); });
        const size = await sizeOf(result.file);
        await send(req, res, result, size);
        console.log(url, ext || "-", Math.round(req.file.size / 1024) + "KB ->", Math.round(size / 1024) + "KB", Date.now() - t0 + "ms");
      } catch (x) {
        if (!(x instanceof UserError)) console.error(url, x);
        if (!res.headersSent && !gone) res.status(x.status || 500).send(x instanceof UserError ? x.message : "صار خطأ بالخادم، جرّب مرة ثانية");
      } finally {
        // الملفات تنحذف مباشرة بعد التحويل
        fsp.rm(dir, { recursive: true, force: true }).catch(() => {});
        fsp.rm(req.file.path, { force: true }).catch(() => {});
      }
    });
  });
}

route("/convert", convertDwg);
route("/pdf-to-docx", pdfToDocx);
route("/docx-to-pdf", (input, dir) => officeToPdf(input, dir, "docx"));
route("/to-pdf", officeToPdf);

app.use((req, res) => res.status(404).send("المسار غير موجود"));

const server = app.listen(PORT, () => console.log("ZIGRAX converter " + VERSION + " listening on port " + PORT));
server.requestTimeout = 0;   // الرفع من شبكة موبايل بطيئة قد يأخذ وقت
for (const s of ["SIGTERM", "SIGINT"]) process.on(s, () => { server.close(() => process.exit(0)); setTimeout(() => process.exit(0), 5000).unref(); });
