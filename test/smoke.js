// فحص سريع لكل مسارات الخادم: node test/smoke.js http://localhost:3000 مجلد_العينات
const fs = require("fs"), path = require("path");
const base = process.argv[2] || "http://localhost:3000", dir = process.argv[3] || __dirname;
const zipHas = (b, s) => b.includes(Buffer.from(s));
const T = [
  ["/convert", "dwg/example_2018.dwg", 200, (b) => b.includes("SECTION") && b.includes("EOF")],
  ["/convert", "dwg/sample_2000.dwg", 200, (b) => b.includes("ENTITIES")],
  ["/pdf-to-docx", "arabic.pdf", 200, (b) => zipHas(b, "word/document.xml")],
  ["/docx-to-pdf", "arabic.docx", 200, (b) => b.subarray(0, 5).toString() === "%PDF-"],
  ["/to-pdf", "arabic.docx", 200, (b) => b.subarray(0, 5).toString() === "%PDF-"],
  ["/to-pdf", "arabic.doc", 200, (b) => b.subarray(0, 5).toString() === "%PDF-"],
  ["/to-pdf", "deck.pptx", 200, (b) => b.subarray(0, 5).toString() === "%PDF-"],
  ["/to-pdf", "deck.ppt", 200, (b) => b.subarray(0, 5).toString() === "%PDF-"],
  ["/to-pdf", "arabic.xlsx", 200, (b) => b.subarray(0, 5).toString() === "%PDF-"],
  ["/convert", "arabic.pdf", 415], ["/pdf-to-docx", "arabic.docx", 415], ["/docx-to-pdf", "plan.dxf", 415], ["/to-pdf", "plan.dxf", 415]
];
(async () => {
  let bad = 0;
  for (const [url, file, want, check] of T) {
    const fd = new FormData();
    fd.append("file", new Blob([fs.readFileSync(path.join(dir, file))]), path.basename(file));
    const t = Date.now(), r = await fetch(base + url, { method: "POST", body: fd }), b = Buffer.from(await r.arrayBuffer());
    const ok = r.status === want && (!check || check(b));
    if (!ok) bad++;
    if (process.argv[4] && r.ok) fs.writeFileSync(path.join(process.argv[4], url.slice(1) + "_" + path.basename(file) + (url === "/convert" ? ".dxf" : url === "/pdf-to-docx" ? ".docx" : ".pdf")), b);
    console.log(ok ? "OK  " : "FAIL", url, file, r.status, r.headers.get("content-encoding") || "", (b.length / 1024).toFixed(0) + "KB", Date.now() - t + "ms", r.ok ? "" : b.toString().slice(0, 100));
  }
  process.exit(bad ? 1 : 0);
})();
