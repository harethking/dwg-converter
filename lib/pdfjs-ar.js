// pdf.js يقلب حروف "لا / لأ / لإ" لما يكون الخط يخزنها كرمز واحد (فتطلع "األسبوعي" بدل "الأسبوعي").
// نصلحها هنا بنسخة بالذاكرة من ملف المكتبة، بدون تعديل المكتبة نفسها.
const fs = require("fs");
const Module = require("module");

const FROM = "const glyphUnicode = glyph.unicode;\n        if (saveLastChar(glyphUnicode)) {";
const TO = "const glyphUnicode = /^[\\u0621-\\u06FF]{2,}$/.test(glyph.unicode) ? Array.from(glyph.unicode).reverse().join(\"\") : glyph.unicode;\n        if (saveLastChar(glyphUnicode)) {";

function loadPdfjs() {
  const file = require.resolve("pdfjs-dist/legacy/build/pdf.worker.js");
  const src = fs.readFileSync(file, "utf8");
  if (!src.includes(FROM)) console.error("pdfjs-ar: لم يتم العثور على موضع التعديل");
  const m = new Module(file, module);
  m.filename = file;
  m.paths = Module._nodeModulePaths(require("path").dirname(file));
  m._compile(src.replace(FROM, TO), file);
  m.loaded = true;
  require.cache[file] = m;
  return require("pdfjs-dist/legacy/build/pdf.js");
}
module.exports = { loadPdfjs };
