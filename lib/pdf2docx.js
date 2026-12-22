/* ZIGRAX: تحويل PDF إلى Word (يدعم العربي والجداول والصور)
 * نفس الملف يشتغل داخل التطبيق (بدون إنترنت) وعلى الخادم.
 * pdfToDocx({ pdfjs, JSZip, pdf, imageOf, pageImage, onProgress }) يرجع بايتات ملف docx
 *   imageOf(img, isMask) : يحوّل صورة من الصفحة إلى { bytes, ext } أو null
 *   pageImage(page)      : (اختياري) صورة كاملة للصفحة الممسوحة ضوئياً { bytes, ext }
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.zxPdfToDocx = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  const RTL = /[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFC]/;
  const LTR = /[A-Za-z\u00C0-\u024F\u0370-\u03FF\u0400-\u04FF]/;
  const MARKS = /^[\u064B-\u0655\u0670]+/;
  const EMU = 12700;            // نقطة واحدة
  const MAX_IMAGES = 200;

  const mul = (m, n) => [
    m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1],
    m[0] * n[2] + m[2] * n[3], m[1] * n[2] + m[3] * n[3],
    m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5]
  ];
  const at = (m, x, y) => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]];
  // XML ما يقبل رموز التحكم
  const esc = (s) => String(s)
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, "")
    .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(^|[^\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "$1")
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  const count = (s, re) => { let n = 0; for (const ch of s) if (re.test(ch)) n++; return n; };
  const median = (a) => { const b = a.slice().sort((x, y) => x - y); return b.length ? b[b.length >> 1] : 0; };

  // ---------- قراءة الصفحة ----------
  function fontInfo(page, name, cache) {
    if (cache[name]) return cache[name];
    let raw = "", bold = false, italic = false;
    try {
      const f = page.commonObjs.has(name) ? page.commonObjs.get(name) : null;
      if (f) { raw = f.name || ""; bold = !!(f.bold || f.black); italic = !!f.italic; }
    } catch (e) {}
    const n = raw.replace(/^[A-Z]{6}\+/, "");
    bold = bold || /bold|black|heavy|semibold|demi/i.test(n);
    italic = italic || /italic|oblique/i.test(n);
    let face = n.replace(/[-,_]?(PS)?(MT)?[-,_ ]*(Bold|Italic|Oblique|Regular|Black|Semibold|SemiBold|Medium|Light|Roman)+.*$/i, "")
      .replace(/(PSMT|MT|PS)$/, "").replace(/([a-z])([A-Z])/g, "$1 $2").trim();
    if (!face || face.length > 40 || /^[A-Z]?\d+$/.test(face) || /^(g_|CIDFont|Type)/i.test(face)) face = "Arial";
    return (cache[name] = { face: face, bold: bold, italic: italic });
  }

  // الخطوط المستقيمة (لكشف الجداول) والصور من أوامر الرسم
  function readGraphics(ol, OPS, V) {
    let ctm = [1, 0, 0, 1, 0, 0];
    const stack = [], hs = [], vs = [], imgs = [];
    let segs = [], rects = [], cx = 0, cy = 0, sx = 0, sy = 0;
    const T = (x, y) => at(mul(V, ctm), x, y);
    const addSeg = (x1, y1, x2, y2) => segs.push([T(x1, y1), T(x2, y2)]);
    const pushSeg = (a, b) => {
      const dx = Math.abs(a[0] - b[0]), dy = Math.abs(a[1] - b[1]);
      if (dy < 1 && dx > 4) hs.push({ y: (a[1] + b[1]) / 2, a: Math.min(a[0], b[0]), b: Math.max(a[0], b[0]) });
      else if (dx < 1 && dy > 4) vs.push({ x: (a[0] + b[0]) / 2, a: Math.min(a[1], b[1]), b: Math.max(a[1], b[1]) });
    };
    const box = (r) => {
      const xs = r.map((p) => p[0]), ys = r.map((p) => p[1]);
      return [Math.min.apply(null, xs), Math.min.apply(null, ys), Math.max.apply(null, xs), Math.max.apply(null, ys)];
    };
    function paint(stroke, fill) {
      if (stroke) {
        segs.forEach((s) => pushSeg(s[0], s[1]));
        rects.forEach((r) => { for (let i = 0; i < 4; i++) pushSeg(r[i], r[(i + 1) % 4]); });
      } else if (fill) {
        // حدود الجداول كثيراً ما تكون مستطيلات رفيعة مملوءة
        rects.forEach((r) => {
          const b = box(r), w = b[2] - b[0], h = b[3] - b[1];
          if (h <= 2.5 && w > 4) hs.push({ y: (b[1] + b[3]) / 2, a: b[0], b: b[2] });
          else if (w <= 2.5 && h > 4) vs.push({ x: (b[0] + b[2]) / 2, a: b[1], b: b[3] });
        });
      }
      segs = []; rects = [];
    }
    const F = ol.fnArray, A = ol.argsArray;
    for (let i = 0; i < F.length; i++) {
      const a = A[i];
      switch (F[i]) {
        case OPS.save: stack.push(ctm); break;
        case OPS.restore: if (stack.length) ctm = stack.pop(); break;
        case OPS.transform: ctm = mul(ctm, a); break;
        case OPS.paintFormXObjectBegin: stack.push(ctm); if (a && a[0]) ctm = mul(ctm, a[0]); break;
        case OPS.paintFormXObjectEnd: if (stack.length) ctm = stack.pop(); break;
        case OPS.constructPath: {
          const ops = a[0], c = a[1];
          let j = 0;
          for (let k = 0; k < ops.length; k++) {
            switch (ops[k]) {
              case OPS.moveTo: cx = sx = c[j]; cy = sy = c[j + 1]; j += 2; break;
              case OPS.lineTo: addSeg(cx, cy, c[j], c[j + 1]); cx = c[j]; cy = c[j + 1]; j += 2; break;
              case OPS.curveTo: cx = c[j + 4]; cy = c[j + 5]; j += 6; break;
              case OPS.curveTo2: case OPS.curveTo3: cx = c[j + 2]; cy = c[j + 3]; j += 4; break;
              case OPS.closePath: addSeg(cx, cy, sx, sy); cx = sx; cy = sy; break;
              case OPS.rectangle: {
                const x = c[j], y = c[j + 1], w = c[j + 2], h = c[j + 3];
                rects.push([T(x, y), T(x + w, y), T(x + w, y + h), T(x, y + h)]);
                j += 4; break;
              }
            }
          }
          break;
        }
        case OPS.stroke: case OPS.closeStroke: paint(true, false); break;
        case OPS.fill: case OPS.eoFill: {
          // مستطيل رفيع مرسوم كمضلع
          if (segs.length >= 3 && segs.length <= 5) rects.push(segs.map((s) => s[0]).concat([segs[segs.length - 1][1]]));
          paint(false, true); break;
        }
        case OPS.fillStroke: case OPS.eoFillStroke: case OPS.closeFillStroke: case OPS.closeEOFillStroke: paint(true, true); break;
        case OPS.endPath: segs = []; rects = []; break;
        case OPS.paintImageXObject: case OPS.paintInlineImageXObject: {
          const b = box([T(0, 0), T(1, 0), T(1, 1), T(0, 1)]);
          imgs.push({ ref: a[0], x0: b[0], y0: b[1], x1: b[2], y1: b[3] });
          break;
        }
      }
    }
    return { hs: hs, vs: vs, imgs: imgs };
  }

  // يجمع المواضع المتقاربة بقيمة وحدة
  function cluster(vals, tol) {
    const out = [];
    vals.slice().sort((a, b) => a - b).forEach((v) => {
      const l = out[out.length - 1];
      if (l && v - l.last <= tol) { l.sum += v; l.n++; l.last = v; } else out.push({ sum: v, n: 1, last: v });
    });
    return out.map((l) => l.sum / l.n);
  }

  // شبكة خطوط أفقية وعمودية متقاطعة = جدول
  function findTables(g) {
    const T = 2.5, hs = g.hs, vs = g.vs;
    if (hs.length < 2 || vs.length < 2 || hs.length > 4000 || vs.length > 4000) return [];
    const par = hs.map((_, i) => i).concat(vs.map((_, i) => hs.length + i));
    const find = (i) => { while (par[i] !== i) { par[i] = par[par[i]]; i = par[i]; } return i; };
    for (let i = 0; i < hs.length; i++) for (let j = 0; j < vs.length; j++) {
      const h = hs[i], v = vs[j];
      if (v.x >= h.a - T && v.x <= h.b + T && h.y >= v.a - T && h.y <= v.b + T) par[find(i)] = find(hs.length + j);
    }
    const groups = {};
    hs.forEach((h, i) => { const k = find(i); (groups[k] = groups[k] || { h: [], v: [] }).h.push(h); });
    vs.forEach((v, i) => { const k = find(hs.length + i); (groups[k] = groups[k] || { h: [], v: [] }).v.push(v); });
    const tables = [];
    Object.keys(groups).forEach((k) => {
      const G = groups[k];
      const xs = cluster(G.v.map((v) => v.x), 3), ys = cluster(G.h.map((h) => h.y), 3);
      if (xs.length < 2 || ys.length < 2 || xs.length > 40 || ys.length > 200) return;
      const nr = ys.length - 1, nc = xs.length - 1;
      if (nr * nc < 2) return;
      // هل يوجد خط فعلي بين خليتين؟ إذا ماكو فهما مدموجتان
      const vLine = (c, r) => { const x = xs[c], m = (ys[r] + ys[r + 1]) / 2; return G.v.some((v) => Math.abs(v.x - x) < 3.5 && v.a <= m && v.b >= m); };
      const hLine = (r, c) => { const y = ys[r], m = (xs[c] + xs[c + 1]) / 2; return G.h.some((h) => Math.abs(h.y - y) < 3.5 && h.a <= m && h.b >= m); };
      tables.push({ xs: xs, ys: ys, nr: nr, nc: nc, vLine: vLine, hLine: hLine, x0: xs[0], x1: xs[nc], y0: ys[0], y1: ys[nr] });
    });
    // جدول داخل جدول: نبقي الخارجي فقط
    return tables.filter((t) => !tables.some((o) => o !== t && o.x0 <= t.x0 + 1 && o.x1 >= t.x1 - 1 && o.y0 <= t.y0 + 1 && o.y1 >= t.y1 - 1 && o.nr * o.nc >= t.nr * t.nc));
  }

  // ---------- النص ----------
  function readWords(tc, page, V, cache) {
    const out = [];
    for (const it of tc.items) {
      let s = it.str || "";
      if (!s.trim()) continue;
      // علامات التعداد من خطوط الرموز
      s = s.replace(/[\uF0A7\uF0B7\uF06C\uF0A8\uF0D8\uF0FC\uF076]/g, (c) => ({ "\uF0A7": "▪", "\uF0D8": "➢", "\uF0FC": "✓", "\uF076": "❖" }[c] || "•")).replace(/[\uE000-\uF8FF]/g, "");
      if (!s.trim()) continue;
      const m = mul(V, it.transform);
      const size = Math.hypot(m[2], m[3]) || it.height || 10;
      const ang = Math.atan2(m[1], m[0]);
      if (Math.abs(ang) > 0.2) continue;   // نص مائل أو عمودي (علامة مائية غالباً)
      if (RTL.test(s)) {
        const k = s.match(MARKS);
        if (k) s = s.slice(k[0].length) + k[0];
      }
      // بعض الخطوط تعطي عرضاً صفرياً لحروف مركبة مع التشكيل: نقدّره حتى ما ينضاف فراغ وسط الكلمة
      const wd = it.width || (RTL.test(s) ? 0.45 * size * s.replace(/[\u064B-\u0655\u0670]/g, "").length : 0);
      out.push({ s: s, x0: m[4], x1: m[4] + wd, y: m[5], size: size, rtl: RTL.test(s), f: fontInfo(page, it.fontName, cache) });
    }
    return out;
  }

  function toLines(words) {
    const lines = [];
    words.slice().sort((a, b) => a.y - b.y || a.x0 - b.x0).forEach((w) => {
      for (let i = lines.length - 1; i >= 0 && i >= lines.length - 4; i--) {
        const l = lines[i];
        if (Math.abs(l.y - w.y) < 0.45 * Math.max(Math.min(l.size, w.size), 0.6 * Math.max(l.size, w.size))) {
          l.w.push(w);
          if (w.size > l.size) { l.size = w.size; l.y = w.y; }
          return;
        }
      }
      lines.push({ y: w.y, size: w.size, w: [w] });
    });
    lines.forEach(measure);
    return lines.sort((a, b) => a.y - b.y);
  }
  function measure(l) {
    l.x0 = Math.min.apply(null, l.w.map((w) => w.x0));
    l.x1 = Math.max.apply(null, l.w.map((w) => w.x1));
    const t = l.w.map((w) => w.s).join("");
    l.rtl = count(t, RTL) * 2 > count(t, LTR);
    if (!RTL.test(t)) l.rtl = false;
  }

  // يرتب كلمات السطر من ترتيب الشاشة إلى ترتيب القراءة، ويقسمه عند الفراغات الكبيرة
  function lineRuns(l) {
    const w = l.w.slice().sort((a, b) => a.x0 - b.x0);
    // نضم الكلمات المتجاورة من نفس الاتجاه، والأرقام والرموز تتبع اليسار لليمين
    const groups = [];
    w.forEach((q) => {
      const g = groups[groups.length - 1];
      if (g && !g.rtl && !q.rtl) g.w.push(q); else groups.push({ rtl: q.rtl, w: [q] });
    });
    if (l.rtl) groups.reverse();
    const seq = [];
    groups.forEach((g) => (g.rtl && !l.rtl ? g.w.slice().reverse() : g.w).forEach((q) => seq.push(q)));
    const runs = [];
    seq.forEach((q, i) => {
      let lead = "";
      if (i) {
        const p = seq[i - 1];
        const gap = Math.max(q.x0 - p.x1, p.x0 - q.x1);
        if (gap > 2.2 * l.size && gap > 18) lead = "\t";
        else if (gap > 0.12 * l.size && !/\s$/.test(p.s) && !/^\s/.test(q.s)) lead = " ";
      }
      runs.push({ s: lead + q.s, rtl: q.rtl, size: q.size, f: q.f, w: q });
    });
    return runs;
  }

  const BULLET = /^\s*([•●○▪■◦‣\-–—*]|\(?[\d\u0660-\u0669]{1,3}[.)\-]|\(?[A-Za-z\u0621-\u064A][.)])\s/;

  // يجمع الأسطر إلى فقرات
  function toParas(lines, x0, x1) {
    const W = Math.max(1, x1 - x0), paras = [];
    // المسافة المعتادة بين الأسطر (الخطوط العربية أوسع من اللاتينية)
    const gaps = lines.slice(1).map((l, i) => (l.y - lines[i].y) / l.size).filter((v) => v > 0.8 && v < 3.2), usual = gaps.length > 2 ? Math.max(1.9, Math.min(2.9, median(gaps) * 1.18)) : 1.9;
    let cur = null;
    lines.forEach((l) => {
      const runs = lineRuns(l), text = runs.map((r) => r.s).join("");
      const left = l.x0 - x0, right = x1 - l.x1;
      const centered = left > 0.08 * W && right > 0.08 * W && Math.abs(left - right) < 0.08 * W;
      const p = cur && cur.last;
      const join = p && l.rtl === cur.rtl && centered === cur.centered && !cur.tabs && text.indexOf("\t") < 0 &&
        Math.abs(l.size - p.size) < 0.12 * l.size && l.y - p.y < usual * l.size && l.y > p.y &&
        !BULLET.test(text) && !/[.:؟!?]\s*$/.test(cur.short ? cur.text : "") && !cur.short &&
        cur.bold === runs[0].f.bold;
      if (join) {
        runs[0].s = " " + runs[0].s.replace(/^\s+/, "");
        cur.runs = cur.runs.concat(runs);
        cur.text += " " + text;
      } else {
        cur = { runs: runs, rtl: l.rtl, centered: centered, tabs: text.indexOf("\t") >= 0, bold: runs[0].f.bold, text: text, y0: l.y - l.size, before: p ? Math.max(0, l.y - p.y - (usual > 1.9 ? usual / 1.18 : 1.25) * l.size) : 0 };
        // المحاذاة: سطر إنكليزي ملاصق لليمين، أو عربي ملاصق لليسار
        if (centered) cur.jc = "center";
        else if (l.rtl && right > 0.35 * W && left < 0.05 * W) cur.jc = "end";
        else if (!l.rtl && left > 0.35 * W && right < 0.05 * W) cur.jc = "end";
        cur.indent = centered || cur.jc ? 0 : Math.max(0, l.rtl ? right : left);
        paras.push(cur);
      }
      cur.last = l;
      cur.y1 = l.y;
      // السطر القصير ينهي الفقرة
      cur.short = (l.rtl ? left : right) > 0.18 * W;
    });
    return paras;
  }

  // صفحة بعمودين: فراغ عمودي مستمر بين كتلتين
  function splitColumns(lines, x0, x1) {
    if (lines.length < 6) return null;
    const W = x1 - x0, words = [].concat.apply([], lines.map((l) => l.w));
    const N = 200, cover = new Uint16Array(N + 1);
    lines.forEach((l) => {
      const hit = new Uint8Array(N + 1);
      l.w.forEach((w) => { for (let i = Math.max(0, Math.floor((w.x0 - x0) / W * N)); i <= Math.min(N, Math.ceil((w.x1 - x0) / W * N)); i++) hit[i] = 1; });
      for (let i = 0; i <= N; i++) cover[i] += hit[i];
    });
    let best = null;
    for (let i = Math.floor(N * 0.3); i < N * 0.7; i++) {
      if (cover[i]) continue;
      let j = i; while (j < N && !cover[j]) j++;
      if (!best || j - i > best[1] - best[0]) best = [i, j];
      i = j;
    }
    if (!best) return null;
    const gap = (best[1] - best[0]) / N * W, size = median(lines.map((l) => l.size));
    if (gap < 1.1 * size) return null;
    const cut = x0 + (best[0] + best[1]) / 2 / N * W;
    const L = toLines(words.filter((w) => w.x1 <= cut)), R = toLines(words.filter((w) => w.x0 >= cut));
    const dense = (ls, w) => ls.length >= 4 && median(ls.map((l) => l.x1 - l.x0)) > 0.55 * w;
    if (!dense(L, cut - x0) || !dense(R, x1 - cut)) return null;
    const rtl = lines.filter((l) => l.rtl).length * 2 > lines.length;
    return rtl ? [R, L] : [L, R];
  }

  // جزء من الصفحة قد يكون بعمودين والباقي سطر كامل (مثل عنوان فوق عمودين)
  function columnRuns(lines, x0, x1) {
    const whole = splitColumns(lines, x0, x1);
    if (whole) return [{ y: lines[0].y, cols: whole }];
    const multi = lines.map((l) => {
      const w = l.w.slice().sort((a, b) => a.x0 - b.x0);
      let end = -1e9;
      return w.some((q) => { const g = q.x0 - end > 1.4 * l.size && end > -1e8 && q.x0 > x0 + 0.3 * (x1 - x0) && end < x0 + 0.7 * (x1 - x0); end = Math.max(end, q.x1); return g; });
    });
    const out = [];
    let buf = [], i = 0;
    const flush = () => { if (buf.length) out.push({ y: buf[0].y, cols: [buf] }); buf = []; };
    while (i < lines.length) {
      if (multi[i]) {
        let j = i;
        while (j < lines.length && (multi[j] || (j + 1 < lines.length && multi[j + 1]))) j++;
        const c = splitColumns(lines.slice(i, j), x0, x1);
        if (c) { flush(); out.push({ y: lines[i].y, cols: c }); i = j; continue; }
        buf = buf.concat(lines.slice(i, j)); i = j;
      } else buf.push(lines[i++]);
    }
    flush();
    return out;
  }

  // ---------- كتابة Word ----------
  function runXml(r) {
    const f = r.f, sz = Math.max(2, Math.round(r.size * 2));
    const pr = "<w:rPr><w:rFonts w:ascii=\"" + esc(f.face) + "\" w:hAnsi=\"" + esc(f.face) + "\" w:cs=\"" + esc(f.face) + "\"/>" +
      (f.bold ? "<w:b/><w:bCs/>" : "") + (f.italic ? "<w:i/><w:iCs/>" : "") +
      "<w:sz w:val=\"" + sz + "\"/><w:szCs w:val=\"" + sz + "\"/>" + (r.rtl ? "<w:rtl/>" : "") + "</w:rPr>";
    return r.s.split("\t").map((t, i) => "<w:r>" + pr + (i ? "<w:tab/>" : "") + (t ? "<w:t xml:space=\"preserve\">" + esc(t) + "</w:t>" : "") + "</w:r>").join("");
  }
  function mergeRuns(runs) {
    const out = [];
    runs.forEach((r) => {
      const p = out[out.length - 1];
      if (p && p.rtl === r.rtl && p.f === r.f && Math.abs(p.size - r.size) < 0.3) p.s += r.s;
      else out.push({ s: r.s, rtl: r.rtl, size: r.size, f: r.f });
    });
    return out;
  }
  function paraXml(p, width, before) {
    let pr = "";
    if (p.rtl) pr += "<w:bidi/>";
    if (p.tabs) {
      // مواقع الأعمدة الحقيقية حتى تبقى القيم مصطفة
      const stops = [];
      p.runs.forEach((r) => { if (r.s[0] === "\t" && r.w) { const d = p.rtl ? p.x1 - r.w.x1 : r.w.x0 - p.x0; if (d > 5) stops.push(Math.round(d * 20)); } });
      const u = Array.from(new Set(stops)).sort((a, b) => a - b);
      if (u.length) pr = "<w:tabs>" + u.map((s) => "<w:tab w:val=\"" + (p.rtl ? "start" : "left") + "\" w:pos=\"" + s + "\"/>").join("") + "</w:tabs>" + pr;
    }
    const sp = Math.min(480, Math.round((before || 0) * 20));
    pr += "<w:spacing w:before=\"" + sp + "\" w:after=\"0\"/>";
    if (p.indent > 6) pr += "<w:ind w:" + (p.rtl ? "right" : "left") + "=\"" + 0 + "\" w:start=\"" + Math.round(p.indent * 20) + "\"/>";
    if (p.jc) pr += "<w:jc w:val=\"" + p.jc + "\"/>";
    return "<w:p><w:pPr>" + pr + "</w:pPr>" + mergeRuns(p.tabs ? p.runs.map((r) => ({ s: r.s, rtl: r.rtl, size: r.size, f: r.f })) : p.runs).map(runXml).join("") + "</w:p>";
  }

  async function pdfToDocx(o) {
    const pdf = o.pdf, OPS = o.pdfjs.OPS, total = pdf.numPages;
    const body = [], media = [], cache = {};
    let textChars = 0;
    const newId = (() => { let n = 0; return () => ++n; })();

    function drawing(rid, wPt, hPt) {
      const id = newId(), cx = Math.max(1, Math.round(wPt * EMU)), cy = Math.max(1, Math.round(hPt * EMU));
      return "<w:r><w:drawing><wp:inline distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\"><wp:extent cx=\"" + cx + "\" cy=\"" + cy + "\"/><wp:docPr id=\"" + id + "\" name=\"صورة " + id + "\"/>" +
        "<a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\">" +
        "<pic:pic xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:nvPicPr><pic:cNvPr id=\"" + id + "\" name=\"img" + id + "\"/><pic:cNvPicPr/></pic:nvPicPr>" +
        "<pic:blipFill><a:blip r:embed=\"" + rid + "\"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>" +
        "<pic:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"" + cx + "\" cy=\"" + cy + "\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>";
    }
    function addMedia(enc) {
      const n = media.length + 1;
      media.push({ name: "image" + n + "." + enc.ext, bytes: enc.bytes });
      return "rImg" + n;
    }
    const waitObj = (page, name) => new Promise((res) => {
      if (typeof name !== "string") { res(name); return; }
      const store = name.startsWith("g_") ? page.commonObjs : page.objs;
      const t = setTimeout(() => res(null), 15000);
      try { store.get(name, (x) => { clearTimeout(t); res(x); }); } catch (e) { clearTimeout(t); res(null); }
    });

    for (let n = 1; n <= total; n++) {
      if (o.onProgress) o.onProgress(n, total);
      const page = await pdf.getPage(n);
      const vp = page.getViewport({ scale: 1 }), V = vp.transform, PW = vp.width, PH = vp.height;
      const ol = await page.getOperatorList();
      const g = readGraphics(ol, OPS, V);
      const words = readWords(await page.getTextContent(), page, V, cache);
      const chars = words.reduce((a, w) => a + w.s.trim().length, 0);
      textChars += chars;
      const blocks = [];

      // حدود النص = هوامش الصفحة
      let x0 = PW, x1 = 0, y0 = PH, y1 = 0;
      words.forEach((w) => { x0 = Math.min(x0, w.x0); x1 = Math.max(x1, w.x1); y0 = Math.min(y0, w.y - w.size); y1 = Math.max(y1, w.y + 0.3 * w.size); });
      const tables = findTables(g).filter((t) => t.x1 - t.x0 > 20 && t.y1 - t.y0 > 8 && t.x0 < PW && t.y0 < PH);
      // إطار حول الصفحة كلها ليس جدولاً
      const realTables = tables.filter((t) => words.some((w) => inBox(w, t)) && !(t.nr * t.nc < 3 && (t.x1 - t.x0) * (t.y1 - t.y0) > 0.6 * PW * PH));
      realTables.forEach((t) => { x0 = Math.min(x0, t.x0); x1 = Math.max(x1, t.x1); y0 = Math.min(y0, t.y0); y1 = Math.max(y1, t.y1); });
      if (x1 <= x0) { x0 = 56; x1 = PW - 56; y0 = 56; y1 = PH - 56; }
      const mL = clamp(x0, 14, PW * 0.3), mR = clamp(PW - x1, 14, PW * 0.3), mT = clamp(y0, 14, PH * 0.3), mB = clamp(PH - y1 - 6, 14, 60);
      const avail = PW - mL - mR;

      if (chars < 5 && o.pageImage) {
        // صفحة ممسوحة ضوئياً: تنحط صورتها كاملة
        const im = await o.pageImage(page);
        if (im) blocks.push({ y: 0, xml: "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\"/><w:jc w:val=\"center\"/></w:pPr>" + drawing(addMedia(im), PW * 0.94, PH * 0.94) + "</w:p>" });
        finishPage(blocks, PW, PH, PW * 0.02, PW * 0.02, PH * 0.02, PH * 0.01, n);
        page.cleanup();
        continue;
      }

      // الجداول
      const used = new Set();
      realTables.forEach((t) => {
        const cells = [];
        const tw = words.filter((w) => !used.has(w) && inBox(w, t));
        if (!tw.length) return;
        tw.forEach((w) => used.add(w));
        const grid = Array.from({ length: t.nr }, () => new Array(t.nc).fill(null));
        for (let r = 0; r < t.nr; r++) for (let c = 0; c < t.nc; c++) {
          if (grid[r][c]) continue;
          let cs = 1, rs = 1;
          while (c + cs < t.nc && !grid[r][c + cs] && !t.vLine(c + cs, r)) cs++;
          while (r + rs < t.nr && !t.hLine(r + rs, c) && noneIn(grid, r + rs, c, cs)) rs++;
          const cell = { r: r, c: c, cs: cs, rs: rs, x0: t.xs[c], x1: t.xs[c + cs], y0: t.ys[r], y1: t.ys[r + rs], w: [] };
          for (let i = 0; i < rs; i++) for (let j = 0; j < cs; j++) grid[r + i][c + j] = cell;
          cells.push(cell);
        }
        tw.forEach((w) => {
          const mx = (w.x0 + w.x1) / 2, my = w.y - 0.3 * w.size;
          const cell = cells.find((q) => mx >= q.x0 && mx <= q.x1 && my >= q.y0 && my <= q.y1) || cells[0];
          cell.w.push(w);
        });
        const all = tw.map((w) => w.s).join(""), rtl = count(all, RTL) * 2 > count(all, LTR) && RTL.test(all);
        const order = Array.from({ length: t.nc }, (_, i) => (rtl ? t.nc - 1 - i : i));
        const tcw = t.xs.slice(1).map((x, i) => Math.round((x - t.xs[i]) * 20));
        let xml = "<w:tbl><w:tblPr>" + (rtl ? "<w:bidiVisual/>" : "") + "<w:tblW w:w=\"" + tcw.reduce((a, b) => a + b, 0) + "\" w:type=\"dxa\"/><w:tblBorders>" +
          ["top", "left", "bottom", "right", "insideH", "insideV"].map((k) => "<w:" + k + " w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"808080\"/>").join("") +
          "</w:tblBorders><w:tblLayout w:type=\"fixed\"/><w:tblCellMar><w:left w:w=\"60\" w:type=\"dxa\"/><w:right w:w=\"60\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr><w:tblGrid>" + order.map((c) => "<w:gridCol w:w=\"" + tcw[c] + "\"/>").join("") + "</w:tblGrid>";
        for (let r = 0; r < t.nr; r++) {
          xml += "<w:tr><w:trPr><w:trHeight w:val=\"" + Math.round((t.ys[r + 1] - t.ys[r]) * 20) + "\"/></w:trPr>";
          let last = null;
          order.forEach((c) => {
            const q = grid[r][c];
            if (q === last) return;
            last = q;
            const w = Math.round((q.x1 - q.x0) * 20);
            let pr = "<w:tcW w:w=\"" + w + "\" w:type=\"dxa\"/>" + (q.cs > 1 ? "<w:gridSpan w:val=\"" + q.cs + "\"/>" : "") +
              (q.rs > 1 ? (q.r === r ? "<w:vMerge w:val=\"restart\"/>" : "<w:vMerge/>") : "") + "<w:vAlign w:val=\"center\"/>";
            let inner = "";
            if (q.r === r && q.w.length) toParas(toLines(q.w), q.x0 + 3, q.x1 - 3).forEach((p) => { p.indent = 0; p.tabs = false; p.runs.forEach((x) => { x.s = x.s.replace(/\t/g, " "); }); inner += paraXml(p, 0, 0); });
            xml += "<w:tc><w:tcPr>" + pr + "</w:tcPr>" + (inner || "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr></w:p>") + "</w:tc>";
          });
          xml += "</w:tr>";
        }
        xml += "</w:tbl>";
        blocks.push({ y: t.y0, xml: xml, table: true });
      });

      // الصور (نتجاهل الزخارف الصغيرة جداً والخلفية الكاملة وراء النص)
      for (const im of g.imgs) {
        const w = im.x1 - im.x0, h = im.y1 - im.y0;
        if (media.length >= MAX_IMAGES || w < 12 || h < 12 || im.x1 < 0 || im.y1 < 0 || im.x0 > PW || im.y0 > PH) continue;
        if (chars >= 5 && w * h > 0.85 * PW * PH) continue;
        const raw = await waitObj(page, im.ref);
        const enc = raw && o.imageOf ? await o.imageOf(raw) : null;
        if (!enc) continue;
        const k = Math.min(1, avail / w), mid = (im.x0 + im.x1) / 2;
        const jc = Math.abs(mid - PW / 2) < 0.08 * PW ? "center" : mid > PW / 2 ? "right" : "left";
        blocks.push({ y: im.y0, xml: "<w:p><w:pPr><w:spacing w:before=\"60\" w:after=\"60\"/><w:jc w:val=\"" + jc + "\"/></w:pPr>" + drawing(addMedia(enc), w * k, h * k) + "</w:p>" });
      }

      // النص الباقي، مقسوم حسب الجداول حتى يبقى الترتيب
      const rest = toLines(words.filter((w) => !used.has(w)));
      const cuts = blocks.filter((b) => b.table).map((b) => b.y).sort((a, b) => a - b);
      const zones = {};
      rest.forEach((l) => { const z = cuts.filter((y) => y < l.y).length; (zones[z] = zones[z] || []).push(l); });
      Object.keys(zones).forEach((z) => {
        columnRuns(zones[z], x0, x1).forEach((part) => { const cols = part.cols; cols.forEach((ls, ci) => {
          const cx0 = cols.length > 1 ? Math.min.apply(null, ls.map((l) => l.x0)) : x0;
          const cx1 = cols.length > 1 ? Math.max.apply(null, ls.map((l) => l.x1)) : x1;
          const base = part.y;
          toParas(ls, cx0, cx1).forEach((p, pi) => {
            p.x0 = cx0; p.x1 = cx1;
            // العمود الثاني يجي بعد الأول كاملاً
            blocks.push({ y: cols.length > 1 ? base + ci * 0.4 + pi * 0.0001 : p.y0, xml: paraXml(p, avail, p.before) });
          });
        }); });
      });
      finishPage(blocks, PW, PH, mL, mR, mT, mB, n);
      page.cleanup();
    }

    function finishPage(blocks, PW, PH, l, r, t, b, n) {
      blocks.sort((p, q) => p.y - q.y);
      let xml = "", prevTable = false;
      blocks.forEach((q) => { if (q.table && prevTable) xml += "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr></w:p>"; xml += q.xml; prevTable = !!q.table; });
      const tw = (v) => Math.max(0, Math.round(v * 20));
      const sect = "<w:sectPr><w:type w:val=\"nextPage\"/><w:pgSz w:w=\"" + tw(PW) + "\" w:h=\"" + tw(PH) + "\"" + (PW > PH ? " w:orient=\"landscape\"" : "") + "/><w:pgMar w:top=\"" + tw(t) + "\" w:right=\"" + tw(r) + "\" w:bottom=\"" + tw(b) + "\" w:left=\"" + tw(l) + "\" w:header=\"0\" w:footer=\"0\" w:gutter=\"0\"/></w:sectPr>";
      // كل صفحة قسم بمقاسها وهوامشها
      body.push(xml + (n === total ? "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"20\" w:lineRule=\"exact\"/></w:pPr></w:p>" + sect
        : "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"20\" w:lineRule=\"exact\"/>" + sect + "</w:pPr></w:p>"));
    }

    const NS = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\"";
    const HEAD = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";
    const zip = new o.JSZip();
    zip.file("[Content_Types].xml", HEAD + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Default Extension=\"png\" ContentType=\"image/png\"/><Default Extension=\"jpg\" ContentType=\"image/jpeg\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/><Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/></Types>");
    zip.file("_rels/.rels", HEAD + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>");
    zip.file("word/_rels/document.xml.rels", HEAD + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rStyles\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>" +
      media.map((m, i) => "<Relationship Id=\"rImg" + (i + 1) + "\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"media/" + m.name + "\"/>").join("") + "</Relationships>");
    zip.file("word/styles.xml", HEAD + "<w:styles " + NS + "><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\" w:cs=\"Arial\"/><w:sz w:val=\"22\"/><w:szCs w:val=\"22\"/><w:lang w:val=\"en-US\" w:bidi=\"ar-IQ\"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after=\"0\"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style></w:styles>");
    zip.file("word/document.xml", HEAD + "<w:document " + NS + "><w:body>" + body.join("") + "</w:body></w:document>");
    media.forEach((m) => zip.file("word/media/" + m.name, m.bytes, { compression: "STORE" }));
    const bytes = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
    return { bytes: bytes, textChars: textChars, images: media.length, pages: total };
  }

  function inBox(w, t) { const mx = (w.x0 + w.x1) / 2, my = w.y - 0.3 * w.size; return mx > t.x0 && mx < t.x1 && my > t.y0 && my < t.y1; }
  function noneIn(grid, r, c, cs) { for (let j = 0; j < cs; j++) if (grid[r][c + j]) return false; return true; }
  function clamp(v, a, b) { return Math.max(a, Math.min(b, v)); }

  return pdfToDocx;
});
