// Turns a filled letter (.docx parts) into an HTML page laid out like Word:
// page size and margins, alignment, indents, line spacing, lists, footer.
// Used for the on-screen preview and for printing to PDF.
(function (root) {
  "use strict";
  const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const LINE = 1.15;  // Word's "single" line height for Times New Roman / Arial, in ems

  const kids = (node, tag) => node ? [...node.childNodes].filter((c) => c.namespaceURI === W && (!tag || c.localName === tag)) : [];
  const kid = (node, tag) => kids(node, tag)[0];
  const val = (node, name = "val") => node ? node.getAttributeNS(W, name) : null;
  const num = (node, name) => { const v = val(node, name); return v == null || v === "" ? null : Number(v); };
  const on = (node) => !!node && !["0", "false", "none"].includes(val(node));
  const parse = (xml) => new DOMParser().parseFromString(xml, "application/xml");
  const esc = (s) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

  // ---- Properties: docDefaults -> style chain -> direct ------------------------

  function readRPr(rPr, o) {
    if (!rPr) return o;
    const f = kid(rPr, "rFonts"); if (f && val(f, "ascii")) o.font = val(f, "ascii");
    const sz = kid(rPr, "sz"); if (sz) o.size = Number(val(sz)) / 2;
    for (const t of ["b", "i", "u"]) { const n = kid(rPr, t); if (n) o[t] = on(n); }
    const va = kid(rPr, "vertAlign"); if (va) o.vert = val(va);
    const c = kid(rPr, "color"); if (c && /^[0-9a-f]{6}$/i.test(val(c))) o.color = "#" + val(c);
    for (const t of ["caps", "smallCaps"]) { const n = kid(rPr, t); if (n) o[t] = on(n); }
    const sh = kid(rPr, "shd"); if (sh) o.shd = fill(sh);
    return o;
  }

  function readPPr(pPr, o) {
    if (!pPr) return o;
    const jc = kid(pPr, "jc"); if (jc) o.jc = val(jc);
    const ind = kid(pPr, "ind");
    if (ind) {
      const l = num(ind, "left") ?? num(ind, "start"); if (l != null) o.left = l;
      const r = num(ind, "right") ?? num(ind, "end"); if (r != null) o.right = r;
      if (num(ind, "hanging") != null) { o.hanging = num(ind, "hanging"); o.firstLine = 0; }
      if (num(ind, "firstLine") != null) { o.firstLine = num(ind, "firstLine"); o.hanging = 0; }
    }
    const sp = kid(pPr, "spacing");
    if (sp) {
      for (const k of ["before", "after", "line"]) if (num(sp, k) != null) o[k] = num(sp, k);
      if (val(sp, "lineRule")) o.lineRule = val(sp, "lineRule");
    }
    const sh = kid(pPr, "shd"); if (sh) o.shd = fill(sh);
    const bd = kid(pPr, "pBdr");
    if (bd) { o.bdr = Object.assign({}, o.bdr); for (const side of ["top", "left", "bottom", "right"]) if (kid(bd, side)) o.bdr[side] = kid(bd, side); }
    const np = kid(pPr, "numPr");
    if (np) { o.numId = val(kid(np, "numId")); o.ilvl = Number(val(kid(np, "ilvl")) || 0); }
    return o;
  }

  function styleSheet(stylesXml) {
    const doc = parse(stylesXml || "<w:styles xmlns:w='" + W + "'/>");
    const dd = kid(doc.documentElement, "docDefaults");
    const baseR = readRPr(kid(kid(dd, "rPrDefault"), "rPr"), { font: "Times New Roman", size: 10 });
    const baseP = readPPr(kid(kid(dd, "pPrDefault"), "pPr"), {});
    const byId = {};
    let defaultPara = null;
    for (const s of kids(doc.documentElement, "style")) {
      if (val(s, "type") !== "paragraph") continue;
      byId[val(s, "styleId")] = s;
      if (val(s, "default") === "1") defaultPara = val(s, "styleId");
    }
    function resolve(id, seen = new Set()) {
      const s = byId[id];
      if (!s || seen.has(id)) return { p: Object.assign({}, baseP), r: Object.assign({}, baseR) };
      seen.add(id);
      const parent = val(kid(s, "basedOn"));
      const out = parent ? resolve(parent, seen) : { p: Object.assign({}, baseP), r: Object.assign({}, baseR) };
      readPPr(kid(s, "pPr"), out.p);
      readRPr(kid(s, "rPr"), out.r);
      return out;
    }
    return (id) => resolve(id || defaultPara);
  }

  // Shading colour ("auto" / none = no background).
  const fill = (shd) => /^[0-9a-f]{6}$/i.test(val(shd, "fill")) ? "#" + val(shd, "fill") : null;
  // A Word border (pBdr / tblBorders / tcBorders side) as CSS, or "none".
  function border(b) {
    if (!b || ["nil", "none"].includes(val(b))) return "none";
    const color = /^[0-9a-f]{6}$/i.test(val(b, "color")) ? "#" + val(b, "color") : "#000";
    const style = { double: "double", dotted: "dotted", dashed: "dashed" }[val(b)] || "solid";
    return `${Math.max((num(b, "sz") || 4) / 8, 0.5)}pt ${style} ${color}`;
  }

  // ---- Lists -------------------------------------------------------------------

  function numbering(numberingXml) {
    if (!numberingXml) return () => "";
    const doc = parse(numberingXml);
    const abstract = {};
    for (const a of kids(doc.documentElement, "abstractNum")) abstract[val(a, "abstractNumId")] = a;
    const nums = {};
    for (const n of kids(doc.documentElement, "num")) nums[val(n, "numId")] = abstract[val(kid(n, "abstractNumId"))];
    const counters = {};
    const fmt = (n, f) => f === "lowerLetter" ? String.fromCharCode(96 + n) : f === "upperLetter" ? String.fromCharCode(64 + n)
      : f === "lowerRoman" ? roman(n).toLowerCase() : f === "upperRoman" ? roman(n) : String(n);
    return function label(numId, ilvl) {
      const a = nums[numId];
      if (!a || numId === "0") return "";
      const lvl = kids(a, "lvl").find((l) => Number(val(l, "ilvl")) === ilvl);
      if (!lvl) return "";
      const c = counters[numId] = counters[numId] || [];
      c[ilvl] = (c[ilvl] || num(kid(lvl, "start"), "val") || 1) + (c[ilvl] == null ? 0 : 1);
      c.length = ilvl + 1;
      const f = val(kid(lvl, "numFmt"));
      const text = val(kid(lvl, "lvlText")) || "";
      if (f === "bullet") return text;
      return text.replace(/%(\d)/g, (_, d) => fmt(c[Number(d) - 1] || 1, val(kid(kids(a, "lvl")[Number(d) - 1], "numFmt"))));
    };
  }

  function roman(n) {
    const map = [[1000, "M"], [900, "CM"], [500, "D"], [400, "CD"], [100, "C"], [90, "XC"], [50, "L"], [40, "XL"], [10, "X"], [9, "IX"], [5, "V"], [4, "IV"], [1, "I"]];
    let s = "";
    for (const [v, r] of map) while (n >= v) { s += r; n -= v; }
    return s;
  }

  // ---- Paragraphs ----------------------------------------------------------------

  const pt = (twips) => (twips || 0) / 20 + "pt";

  function fontCss(r) {
    const css = [`font-family:'${r.font}',${/arial|helvetica|sans/i.test(r.font) ? "sans-serif" : "serif"}`,
      `font-size:${r.vert === "superscript" || r.vert === "subscript" ? r.size * 0.65 : r.size}pt`];
    if (r.b) css.push("font-weight:bold");
    if (r.i) css.push("font-style:italic");
    if (r.u) css.push("text-decoration:underline");
    if (r.vert === "superscript") css.push("vertical-align:super");
    if (r.vert === "subscript") css.push("vertical-align:sub");
    if (r.color) css.push("color:" + r.color);
    if (r.caps) css.push("text-transform:uppercase");
    if (r.smallCaps) css.push("font-variant:small-caps");
    if (r.shd) css.push("background:" + r.shd);
    return css.join(";");
  }

  function runText(r) {
    let s = "";
    for (const c of r.children) {   // all namespaces: pictures may sit in an mc:AlternateContent
      if (c.namespaceURI === W && c.localName === "t") s += esc(c.textContent);
      else if (c.localName === "br") s += "<br>";
      else if (c.localName === "tab") s += '<span style="display:inline-block;width:36pt"></span>';
      else if (c.localName === "drawing") s += drawing(c);
      else if (c.localName === "AlternateContent") {
        const pick = child(c, "Choice") || child(c, "Fallback");
        const d = pick && (child(pick, "drawing") || child(pick, "pict"));
        if (d) s += d.localName === "drawing" ? drawing(d) : vml(d);
      } else if (c.localName === "pict") s += vml(c);
    }
    return s;
  }

  function paragraph(p, styles, label) {
    const pPr = kid(p, "pPr");
    const st = styles(val(kid(pPr, "pStyle")));
    const pp = readPPr(pPr, Object.assign({}, st.p));
    const mark = readRPr(kid(pPr, "rPr"), Object.assign({}, st.r));   // paragraph mark: empty-line height, list label
    let lbl = "";
    if (pp.numId) {
      const text = label(pp.numId, pp.ilvl);
      if (text) {
        const hang = pp.hanging || 360;
        lbl = `<span style="${fontCss(mark)};display:inline-block;min-width:${pt(hang)};text-indent:0">${esc(text)}</span>`;
      }
    }
    let inner = "";
    for (const r of runsOf(p)) {
      const html = runText(r);
      if (html) inner += `<span style="${fontCss(readRPr(kid(r, "rPr"), Object.assign({}, st.r)))}">${html}</span>`;
    }
    const lh = pp.lineRule === "exact" || pp.lineRule === "atLeast" ? pt(pp.line) : String(((pp.line || 240) / 240) * LINE);
    const align = { both: "justify", center: "center", right: "right", end: "right", distribute: "justify" }[pp.jc] || "left";
    const indent = pp.hanging ? -pp.hanging : (pp.firstLine || 0);
    const css = [`${fontCss(Object.assign({}, mark, { b: false, i: false, u: false, vert: null }))}`, `line-height:${lh}`,
      `text-align:${align}`, `padding:${pt(pp.before)} ${pt(pp.right)} ${pt(pp.after)} ${pt(pp.left)}`, `text-indent:${pt(indent)}`];
    if (pp.shd) css.push("background:" + pp.shd);
    if (pp.bdr) for (const [side, b] of Object.entries(pp.bdr)) {
      css.push(`border-${side}:${border(b)}`);
      if (border(b) !== "none" && num(b, "space")) css.push(`padding-${side}:${num(b, "space")}pt`);
    }
    const brk = kid(pPr, "pageBreakBefore") && val(kid(pPr, "pageBreakBefore")) !== "0" ? " data-break" : "";
    return `<div class="p"${brk} style="${css.join(";")}">${lbl}${inner || "<br>"}</div>`;
  }

  // Runs of a paragraph, leaving out those inside drawings and text boxes (drawn by drawing()).
  function runsOf(node, out = []) {
    for (const c of node.children) {
      if (c.namespaceURI === W && c.localName === "r") out.push(c);
      else if (!["drawing", "pict", "AlternateContent", "txbxContent", "pPr"].includes(c.localName)) runsOf(c, out);
    }
    return out;
  }

  // Paragraphs and table rows in order, each one HTML block (pages break between blocks).
  function blocks(container, styles, label) {
    const out = [];
    for (const c of kids(container)) {
      if (c.localName === "p") out.push(paragraph(c, styles, label));
      else if (c.localName === "tbl") out.push(...table(c, styles, label));
      else if (c.localName === "sdt") out.push(...blocks(kid(c, "sdtContent"), styles, label));
    }
    return out;
  }

  // Each row is its own <table> with the same column widths, so a page can break between rows.
  function table(tbl, styles, label) {
    const tblPr = kid(tbl, "tblPr");
    const grid = kids(kid(tbl, "tblGrid"), "gridCol").map((g) => num(g, "w") || 0);
    const tb = kid(tblPr, "tblBorders");
    const side = (node, name) => node && kid(node, name);
    const mar = kid(tblPr, "tblCellMar");
    const pad = (tcPr, s, d) => num(side(kid(tcPr, "tcMar"), s), "w") ?? num(side(mar, s), "w") ?? d;
    const rows = kids(tbl, "tr");
    const cols = "<colgroup>" + grid.map((w) => `<col style="width:${pt(w)}">`).join("") + "</colgroup>";
    return rows.map((tr, ri) => {
      let col = 0;
      const cells = kids(tr, "tc").map((tc) => {
        const tcPr = kid(tc, "tcPr");
        const span = num(kid(tcPr, "gridSpan"), "val") || 1;
        const first = col === 0;
        col += span;
        const last = col >= grid.length;
        const own = kid(tcPr, "tcBorders");
        const b = (s, outer, inner) => border(side(own, s) || side(tb, outer ? s : inner));
        const sh = kid(tcPr, "shd");
        const va = val(kid(tcPr, "vAlign"));
        const css = [ri === 0 ? `border-top:${b("top", true)}` : "border-top:none",
          `border-bottom:${b("bottom", ri === rows.length - 1, "insideH")}`,
          `border-left:${b("left", first, "insideV")}`, `border-right:${b("right", last, "insideV")}`,
          `padding:${pt(pad(tcPr, "top", 0))} ${pt(pad(tcPr, "right", 108))} ${pt(pad(tcPr, "bottom", 0))} ${pt(pad(tcPr, "left", 108))}`,
          `vertical-align:${va === "center" ? "middle" : va === "bottom" ? "bottom" : "top"}`];
        if (sh && fill(sh)) css.push("background:" + fill(sh));
        return `<td${span > 1 ? ` colspan="${span}"` : ""} style="${css.join(";")}">${blocks(tc, styles, label).join("")}</td>`;
      });
      return `<div class="p tr"><table style="border-collapse:collapse;table-layout:fixed;width:${pt(grid.reduce((a, b) => a + b, 0))}">${cols}<tr>${cells.join("")}</tr></table></div>`;
    });
  }

  // ---- Pictures and shapes -----------------------------------------------------------
  // Pictures, shape groups and text boxes as used in the letterheads. Floating ones
  // ("anchors") are collected in ctx.anchors and placed on the page by renderPages.
  // shortcut: rotation, flips, gradients and theme colours are ignored; add them if a letterhead needs them.

  let ctx = { m: { top: 96, bottom: 96, left: 96, right: 96, header: 48 }, rels: {}, files: {}, anchors: [], paraTop: 0 };
  const EMU = 9525;  // per CSS px
  const child = (n, name) => n && [...n.children].find((c) => c.localName === name);
  const deep = (n, name) => n && n.getElementsByTagNameNS("*", name)[0];
  const color = (n) => { const c = child(n, "srgbClr"); return c ? "#" + c.getAttribute("val") : null; };

  function xfrm(spPr) {
    const x = child(spPr, "xfrm");
    const g = (n, a) => { const e = child(x, n); return e ? Number(e.getAttribute(a)) : 0; };
    return x && { x: g("off", "x"), y: g("off", "y"), w: g("ext", "cx"), h: g("ext", "cy"),
      cx: g("chOff", "x"), cy: g("chOff", "y"), cw: g("chExt", "cx"), ch: g("chExt", "cy") };
  }

  function image(id, css) {
    const src = ctx.files[ctx.rels[id]];
    return src ? `<img src="${src}" alt="" style="display:block;width:100%;height:100%;${css || ""}">` : "";
  }

  // node: pic:pic, wps:wsp or a group, drawn into a w x h px box.
  function graphic(node, w, h) {
    const name = node.localName;
    if (name === "pic") { const blip = deep(node, "blip"); return blip ? image(blip.getAttributeNS(R, "embed")) : ""; }
    if (name === "wgp" || name === "grpSp") {
      const t = xfrm(child(node, "grpSpPr")) || { cx: 0, cy: 0, cw: w * EMU, ch: h * EMU };
      const sx = w / (t.cw || t.w || 1), sy = h / (t.ch || t.h || 1);
      let html = "";
      for (const c of node.children) {
        if (!["pic", "wsp", "grpSp"].includes(c.localName)) continue;
        const r = xfrm(child(c, "spPr") || child(c, "grpSpPr"));
        if (!r) continue;
        const cw = r.w * sx, ch = r.h * sy;
        html += `<div style="position:absolute;left:${(r.x - t.cx) * sx}px;top:${(r.y - t.cy) * sy}px;width:${cw}px;height:${ch}px">${graphic(c, cw, ch)}</div>`;
      }
      return `<div style="position:relative;width:${w}px;height:${h}px">${html}</div>`;
    }
    if (name === "wsp") {
      const spPr = child(node, "spPr");
      const g = deep(spPr, "prstGeom");
      const geom = g ? g.getAttribute("prst") : "rect";
      const bg = child(spPr, "solidFill") ? color(child(spPr, "solidFill")) : null;
      const ln = child(spPr, "ln");
      const lnColor = ln && !child(ln, "noFill") && child(ln, "solidFill") ? color(child(ln, "solidFill")) : null;
      const lw = ln ? Math.max(Number(ln.getAttribute("w") || 9525) / EMU, 0.5) : 0;
      const cust = child(spPr, "custGeom");
      if (cust) return pathSvg(cust, bg, lnColor, lw);
      if (geom === "line" || geom.startsWith("straightConnector")) {
        return lnColor ? `<div style="position:absolute;left:0;top:0;width:${Math.max(w, lw)}px;height:${Math.max(h, lw)}px;${h < w ? "border-top" : "border-left"}:${lw}px solid ${lnColor}"></div>` : "";
      }
      const css = ["position:absolute;inset:0;box-sizing:border-box;overflow:hidden"];
      if (bg) css.push("background:" + bg);
      if (lnColor) css.push(`border:${lw}px solid ${lnColor}`);
      if (geom === "ellipse") css.push("border-radius:50%");
      if (geom === "roundRect") css.push("border-radius:12%");
      const tb = deep(node, "txbxContent");
      let text = "";
      if (tb) {
        const bp = child(node, "bodyPr");
        const ins = (a, d) => (bp && bp.getAttribute(a) != null ? Number(bp.getAttribute(a)) : d) / EMU;
        css.push(`padding:${ins("tIns", 45720)}px ${ins("rIns", 91440)}px ${ins("bIns", 45720)}px ${ins("lIns", 91440)}px`);
        text = blocks(tb, ctx.styles, ctx.label).join("");
      }
      return `<div style="${css.join(";")}">${text}</div>`;
    }
    return "";
  }

  // A free-form shape (a:custGeom) as SVG, stretched over its box.
  // shortcut: arcTo segments are drawn as straight lines; none of the letterheads needs more.
  function pathSvg(cust, fillColor, lineColor, lineWidth) {
    let out = "";
    for (const p of child(cust, "pathLst") ? child(cust, "pathLst").children : []) {
      const pts = (n) => [...n.children].filter((c) => c.localName === "pt").map((c) => `${c.getAttribute("x")} ${c.getAttribute("y")}`).join(" ");
      let d = "";
      for (const c of p.children) {
        d += { moveTo: "M", lnTo: "L", cubicBezTo: "C", quadBezTo: "Q", arcTo: "", close: "Z" }[c.localName] || "";
        if (c.localName !== "close" && c.localName !== "arcTo") d += pts(c) + " ";
      }
      const w = p.getAttribute("w") || 1, h = p.getAttribute("h") || 1;
      const fillAttr = p.getAttribute("fill") === "none" ? "none" : fillColor || "none";
      out += `<svg viewBox="0 0 ${w} ${h}" preserveAspectRatio="none" style="position:absolute;inset:0;width:100%;height:100%;overflow:visible">` +
        `<path d="${d}" fill="${fillAttr}" stroke="${lineColor || "none"}" stroke-width="${lineWidth}" vector-effect="non-scaling-stroke"/></svg>`;
    }
    return out;
  }

  // Where a floating object sits, in px from the page's top-left corner.
  function place(n, size, frames) {
    const f = frames[n && n.getAttribute("relativeFrom")] || frames.margin;
    const off = child(n, "posOffset"), al = child(n, "align");
    if (off) return f.start + Number(off.textContent) / EMU;
    const a = al && al.textContent;
    return a === "center" ? f.start + (f.size - size) / 2 : a === "right" || a === "bottom" ? f.start + f.size - size : f.start;
  }

  function frames() {
    const m = ctx.m;
    const h = { page: { start: 0, size: A4.w }, margin: { start: m.left, size: A4.w - m.left - m.right },
      leftMargin: { start: 0, size: m.left }, rightMargin: { start: A4.w - m.right, size: m.right } };
    h.column = h.character = h.margin;
    const v = { page: { start: 0, size: A4.h }, margin: { start: m.top, size: A4.h - m.top - m.bottom },
      topMargin: { start: 0, size: m.top }, bottomMargin: { start: A4.h - m.bottom, size: m.bottom },
      paragraph: { start: ctx.paraTop, size: 0 } };
    v.line = v.paragraph;
    return { h, v };
  }

  function drawing(d) {
    const box = child(d, "inline") || child(d, "anchor");
    const ext = child(box, "extent");
    if (!box || !ext) return "";
    const w = Number(ext.getAttribute("cx")) / EMU, h = Number(ext.getAttribute("cy")) / EMU;
    const data = deep(box, "graphicData");
    const g = data && data.children[0];
    const inner = g ? graphic(g, w, h) : "";
    if (box.localName === "inline") return `<span style="display:inline-block;position:relative;width:${w}px;height:${h}px;vertical-align:bottom;text-indent:0">${inner}</span>`;
    const f = frames();
    const x = place(child(box, "positionH"), w, f.h), y = place(child(box, "positionV"), h, f.v);
    // Placed from its own paragraph: drawn inside that paragraph (which is position:relative).
    if (["paragraph", "line"].includes((child(box, "positionV") || box).getAttribute("relativeFrom"))) {
      return `<span style="position:absolute;left:${x - ctx.m.left}px;top:${y - ctx.paraTop}px;width:${w}px;height:${h}px;text-indent:0">${inner}</span>`;
    }
    ctx.anchors.push({ behind: box.getAttribute("behindDoc") === "1",
      html: `<div style="position:absolute;left:${x}px;top:${y}px;width:${w}px;height:${h}px">${inner}</div>` });
    return "";
  }

  // Old-style (VML) picture: here only the faded logo watermark, centred in the margins.
  function vml(p) {
    const shape = deep(p, "shape"), img = deep(p, "imagedata");
    if (!shape || !img) return "";
    const st = shape.getAttribute("style") || "";
    const size = (k) => { const m_ = new RegExp("(?:^|;)" + k + ":([\\d.]+)pt").exec(st); return m_ ? Number(m_[1]) * 4 / 3 : 0; };
    const w = size("width"), h = size("height");
    const m = ctx.m, x = m.left + (A4.w - m.left - m.right - w) / 2, y = m.top + (A4.h - m.top - m.bottom - h) / 2;
    const washout = img.getAttribute("gain") || img.getAttribute("blacklevel");
    ctx.anchors.push({ behind: true, html: `<div style="position:absolute;left:${x}px;top:${y}px;width:${w}px;height:${h}px">${
      image(img.getAttributeNS(R, "id"), washout ? "opacity:.18" : "")}</div>` });
    return "";
  }

  function body(xml, styles, label, container) {
    const doc = parse(xml);
    const root = container ? doc.getElementsByTagNameNS(W, container)[0] : doc.documentElement;
    ctx.styles = styles;
    ctx.label = label;
    return blocks(root, styles, label);
  }

  // ---- Page --------------------------------------------------------------------------

  function rels(xml) {
    const out = {};
    if (!xml) return out;
    for (const r of parse(xml).documentElement.childNodes) if (r.getAttribute) out[r.getAttribute("Id")] = "word/" + r.getAttribute("Target");
    return out;
  }

  // ---- Pages -----------------------------------------------------------------------

  const px = (twips) => twips / 15;   // 1440 twips = 1 inch = 96 CSS px
  // Printed on A4 (what the office prints on; Safari ignores a page size set in CSS).
  // Margins still come from the letter.
  // 210 x 297 mm is 793 x 1122.5 px. Sheets are kept ~6 mm shorter: at full height Safari spilled
  // each one onto an extra blank page.
  const A4 = { w: 793, h: 1100 };

  // Index of the first paragraph on each page. Pages break between paragraphs only,
  // so a page that prints a little taller than measured (Safari) runs into the bottom
  // margin instead of cutting a line or adding an extra page.
  // shortcut: a paragraph taller than a whole page is not split; none of the letters has one.
  function pageStarts(flow, limit) {
    const origin = flow.getBoundingClientRect().top;
    const starts = [0];
    let top = 0;
    [...flow.children].forEach((p, i) => {
      const box = p.getBoundingClientRect();
      // Empty lines never start a page: trailing ones would make a page with only the footer.
      if (i > starts[starts.length - 1] && (p.hasAttribute("data-break") ||
          box.bottom - origin - top > limit && p.textContent.trim())) {
        starts.push(i);
        top = box.top - origin;
      }
    });
    return starts;
  }

  // files: { "word/document.xml": xml, "word/styles.xml": ..., "word/numbering.xml": ...,
  //          "word/_rels/document.xml.rels": ..., "word/footerN.xml": ... } with values already filled in.
  // decorate(html) may change the text HTML (e.g. highlight filled values) before the pages are measured.
  // paras, if given, replaces the body paragraphs (HTML of the .p divs, e.g. typed over in the preview).
  // Returns the HTML of one .sheet per page.
  function renderPages(files, decorate = (h) => h, paras = null) {
    const styles = styleSheet(files["word/styles.xml"]);
    const label = numbering(files["word/numbering.xml"]);
    const doc = parse(files["word/document.xml"]);
    const sect = doc.getElementsByTagNameNS(W, "sectPr")[0];
    const mar = kid(sect, "pgMar");
    const m = {};
    for (const [k, d] of Object.entries({ top: 1440, bottom: 1440, left: 1440, right: 1440, header: 720, footer: 720 })) m[k] = px(num(mar, k) ?? d);
    const titlePg = on(kid(sect, "titlePg"));
    const link = rels(files["word/_rels/document.xml.rels"]);
    ctx.m = m;
    ctx.files = files;
    // Renders one part with its own pictures (rels); returns its HTML and floating pictures.
    const withRels = (target, paraTop, fn) => {
      ctx.rels = rels(files[target.replace(/^word\//, "word/_rels/") + ".rels"]);
      ctx.paraTop = paraTop;
      ctx.anchors = [];
      return { html: fn(), anchors: ctx.anchors };
    };
    // Page 1 uses the "first" header/footer when the letter has a different first page.
    const part = (tag, first) => {
      const refs = kids(sect, tag);
      const ref = refs.find((r) => val(r, "type") === (first && titlePg ? "first" : "default"));
      const target = ref && link[ref.getAttributeNS(R, "id")];
      if (!target || !files[target]) return null;
      const r = withRels(target, tag === "headerReference" ? m.header : A4.h - m.footer,
        () => decorate(body(files[target], styles, label).join("")));
      return r.anchors.length || /<img/.test(r.html) || r.html.replace(/<[^>]+>|\s/g, "") ? r : null;
    };
    // Pictures pinned to the page come from the template even when the text was typed over.
    const r = withRels("word/document.xml", m.top, () => body(files["word/document.xml"], styles, label, "body").map(decorate));
    paras = paras || r.html;
    const bodyAnchors = r.anchors;
    const width = A4.w - m.left - m.right, limit = A4.h - m.top - m.bottom;

    const probe = document.createElement("div");
    probe.className = "sheet";
    probe.style.cssText = `position:absolute;left:-10000px;top:0;visibility:hidden;zoom:1;width:${width}px`;
    probe.innerHTML = `<div class="flow">${paras.join("")}</div>`;
    document.body.appendChild(probe);
    const starts = pageStarts(probe.firstChild, limit);
    probe.remove();

    return starts.map((start, i) => {
      const header = part("headerReference", i === 0), footer = part("footerReference", i === 0);
      const box = (style, html) => `<div class="hf" style="left:${m.left}px;right:${m.right}px;${style}">${html}</div>`;
      const anchors = [...(header ? header.anchors : []), ...(footer ? footer.anchors : []), ...(i === 0 ? bodyAnchors : [])];
      const layer = (behind) => anchors.filter((a) => a.behind === behind).map((a) => a.html).join("");
      return `<div class="sheet" style="width:${A4.w}px;height:${A4.h}px">` + layer(true) +
        (header ? box(`top:${m.header}px`, header.html) : "") +
        box(`top:${m.top}px`, `<div class="flow">${paras.slice(start, starts[i + 1]).join("")}</div>`) +
        (footer ? box(`bottom:${m.footer}px`, footer.html) : "") + layer(false) +
        "</div>";
    }).join("");
  }

  // Fonts embedded in the .docx (e.g. Lora in the covering letter), so the page matches offline.
  async function loadEmbeddedFonts(zip) {
    const table = zip.file("word/fontTable.xml"), relsFile = zip.file("word/_rels/fontTable.xml.rels");
    if (!table || !relsFile || typeof FontFace === "undefined") return;
    const link = rels(await relsFile.async("string"));
    const variants = { embedRegular: {}, embedBold: { weight: "bold" }, embedItalic: { style: "italic" },
      embedBoldItalic: { weight: "bold", style: "italic" } };
    for (const f of kids(parse(await table.async("string")).documentElement, "font")) {
      for (const [tag, desc] of Object.entries(variants)) {
        const e = kid(f, tag);
        const file = e && zip.file(link[e.getAttributeNS(R, "id")]);
        // Obfuscated fonts (non-zero fontKey, from Word) can't be used as-is; the page falls back to serif.
        if (!file || !/^\{0{8}-/.test(val(e, "fontKey") || "{0")) continue;
        try {
          const face = new FontFace(val(f, "name"), await file.async("arraybuffer"), desc);
          document.fonts.add(await face.load());
        } catch (err) { /* fall back to a system serif */ }
      }
    }
  }

  root.DocRender = { renderPages, loadEmbeddedFonts };
})(window);
