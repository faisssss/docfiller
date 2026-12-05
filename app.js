// Page wiring: country switch, form -> live preview -> print to PDF / Word download.
// Filling rules are in fill.js, Word-like page layout in render.js, the two PDF forms in forms.js.
(function () {
  "use strict";
  const F = window.DocFill;
  const tabs = document.getElementById("tabs");
  const page = document.getElementById("page");
  const status = document.getElementById("status");
  const resetBtn = document.getElementById("resetLetter");
  const wordOne = document.getElementById("wordOne");
  const downloadOne = document.getElementById("downloadOne");
  // Private-use characters mark filled / missing values inside the preview text.
  const OPEN = "", CLOSE = "", MISS_OPEN = "", MISS_CLOSE = "";

  // Each country has its own form, letters, open tab and hand edits.
  const COUNTRIES = {
    za: { form: document.getElementById("form"), compute: F.computeValues, current: 0, edited: {},
      bundle: "Visa Letters" },
    ph: { form: document.getElementById("formPh"), compute: F.computePhValues, current: 0, edited: {},
      bundle: "Philippines Visa Documents", script: "templates-ph.js",
      // The boss's format: these come out as Word only, the other 5 as PDF only.
      word: new Set(["T01_Appointment_Email", "T05_Financial_Support", "T12_Joining_Letter_Email"]) },
  };
  // South Africa letters can be saved either way; a country with a word list splits them.
  const wordOnly = (t) => !!(COUNTRIES[t.country].word && COUNTRIES[t.country].word.has(t.file));
  const pdfOk = (t) => !wordOnly(t);
  const wordOk = (t) => !t.pages && (!COUNTRIES[t.country].word || wordOnly(t));
  const COUNTRY_KEY = "docfiller.country";
  let country = "za";
  let C = COUNTRIES.za;
  let templates = [];   // all loaded: { file, title, country, bytes, files, parts } or a PDF form { pages }
  const list = () => templates.filter((t) => t.country === country);

  // word/document.xml etc. with placeholders, plus what the layout needs (styles, lists, pictures).
  const LAYOUT_RE = /^word\/(styles|numbering)\.xml$|^word\/_rels\/[^/]+\.rels$/;
  const MEDIA_TYPES = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", svg: "image/svg+xml" };

  function base64ToBytes(b64) {
    const bin = atob(b64);
    const out = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
    return out;
  }

  async function loadTemplate(t) {
    if (t.pages) return Object.assign({}, t);   // PDF form: page pictures only
    const bytes = base64ToBytes(t.data);
    const zip = await JSZip.loadAsync(bytes);
    const files = {}, parts = {};
    for (const name of Object.keys(zip.files).sort()) {
      if (F.PART_RE.test(name)) files[name] = parts[name] = await zip.file(name).async("string");
      else if (LAYOUT_RE.test(name)) files[name] = await zip.file(name).async("string");
      else if (/^word\/media\//.test(name)) {
        const type = MEDIA_TYPES[name.split(".").pop().toLowerCase()] || "application/octet-stream";
        files[name] = URL.createObjectURL(new Blob([await zip.file(name).async("uint8array")], { type }));
      }
    }
    await DocRender.loadEmbeddedFonts(zip);
    return { file: t.file, title: t.title, country: t.country, bytes, files, parts };
  }

  // Loads the templates of a country that aren't loaded yet (Philippines comes from its own script).
  async function loadCountry(code) {
    const c = COUNTRIES[code];
    if (c.script && !c.loading) {
      c.loading = new Promise((ok, fail) => {
        const s = document.createElement("script");
        s.src = c.script;
        s.onload = ok;
        s.onerror = () => fail(new Error("could not load " + c.script));
        document.body.appendChild(s);
      });
    }
    if (c.loading) await c.loading;
    const have = new Set(templates.map((t) => t.file));
    const todo = window.LETTER_TEMPLATES.filter((t) => t.country === code && !have.has(t.file));
    templates = templates.concat(await Promise.all(todo.map(loadTemplate)));
  }

  function filledFiles(t, values) {
    const out = Object.assign({}, t.files);
    for (const [name, xml] of Object.entries(t.parts)) out[name] = F.fillXml(xml, values, null);
    return out;
  }

  // ---- Saved "Other" schools and staff details (this browser only) ----------

  const SCHOOLS_KEY = "docfiller.schools";
  const STAFF_KEY = "docfiller.staff";
  const STAFF = ["adminName", "adminPhone", "coordName", "coordPhone"];
  const schoolsBox = document.getElementById("schools");
  const otherLabel = schoolsBox.querySelector('input[value="other"]').parentElement;

  function loadJson(key, fallback) {
    try { const v = JSON.parse(localStorage.getItem(key)); return v == null ? fallback : v; }
    catch (e) { return fallback; }
  }

  function storeJson(key, value) {
    try { localStorage.setItem(key, JSON.stringify(value)); } catch (e) { /* private window: not saved */ }
  }

  const loadSchools = () => { const l = loadJson(SCHOOLS_KEY, []); return Array.isArray(l) ? l : []; };

  function renderSavedSchools(select) {
    schoolsBox.querySelectorAll("[data-saved]").forEach((l) => l.remove());
    loadSchools().forEach((s, i) => {
      const label = document.createElement("label");
      label.dataset.saved = "";
      label.innerHTML = '<input type="radio" name="school"><span></span>';
      label.firstChild.value = "saved:" + i;
      label.firstChild.checked = select === i;
      label.lastChild.textContent = s.school;
      schoolsBox.insertBefore(label, otherLabel);
    });
  }

  // When an "Other" school is used for a download, remember it.
  function rememberOtherSchool() {
    if (country !== "za") return;
    const d = readForm(true);
    if (d.school !== "other") return;
    const s = { school: d.oSchool.trim(), town: d.oTown.trim(), address: d.oAddress.trim() };
    if (!s.school || !s.town || !s.address) return;
    const l = loadSchools().filter((x) => x.school.toLowerCase() !== s.school.toLowerCase());
    l.push(s);
    storeJson(SCHOOLS_KEY, l);
    renderSavedSchools(l.length - 1);
    update();
  }

  function restoreStaff() {
    const saved = loadJson(STAFF_KEY, {});
    for (const k of STAFF) COUNTRIES.ph.form.elements[k].value = saved[k] || "";
  }

  function saveStaff() {
    const out = {};
    for (const k of STAFF) out[k] = COUNTRIES.ph.form.elements[k].value;
    storeJson(STAFF_KEY, out);
  }

  function readForm(raw, form = C.form) {
    const data = {};
    for (const el of form.elements) {
      if (!el.name) continue;
      if (el.type === "radio") { if (el.checked) data[el.name] = el.value; }
      else if (el.type === "checkbox") data[el.name] = el.checked;
      else data[el.name] = el.value;
    }
    const saved = !raw && /^saved:(\d+)$/.exec(data.school || "");
    const s = saved && loadSchools()[saved[1]];
    if (s) Object.assign(data, { school: "other", oSchool: s.school, oTown: s.town, oAddress: s.address });
    return data;
  }

  function valuesFor(t) {
    const c = COUNTRIES[t.country];
    return c.compute(readForm(false, c.form));
  }

  function missingFor(t, values) {
    if (t.pages) return new Set(DocForms.missing(t, values));
    const missing = new Set();
    for (const xml of Object.values(t.parts)) F.fillXml(xml, values, missing);
    return missing;
  }

  // ---- Preview -------------------------------------------------------------

  function markedValues(values) {
    const out = {};
    for (const [k, v] of Object.entries(values)) {
      if (typeof v !== "string") continue;
      if (v === "") out[k] = F.OPTIONAL.has(k) ? "" : MISS_OPEN + (F.LABELS[k] || k) + MISS_CLOSE;
      else out[k] = OPEN + v + CLOSE;
    }
    return out;
  }

  // Pages are laid out at real size and zoomed to fit the preview column.
  function fitPreview() {
    const pages = page.firstElementChild;
    if (!pages) return;
    pages.style.zoom = 1;
    pages.style.zoom = Math.min(1, (page.clientWidth - 24) / pages.offsetWidth);
  }

  function highlight(html) {
    return html.split(OPEN).join("<mark>").split(CLOSE).join("</mark>")
      .split(MISS_OPEN).join('<mark class="miss">').split(MISS_CLOSE).join("</mark>");
  }

  function sheets(t, preview) {
    const values = valuesFor(t);
    if (t.pages) return DocForms.render(t, values, preview);
    return preview ? DocRender.renderPages(filledFiles(t, markedValues(values)), highlight, C.edited[t.file])
      : DocRender.renderPages(filledFiles(t, values), undefined, COUNTRIES[t.country].edited[t.file]);
  }

  function renderPreview() {
    const t = list()[C.current];
    if (!t) return;
    const scroll = page.scrollTop;
    page.innerHTML = '<div class="pages">' + sheets(t, true) + "</div>";
    // Hand edits only reach the PDF, so Word-only documents are edited in Word after download.
    if (pdfOk(t)) page.querySelectorAll(".flow").forEach((f) => {
      try { f.contentEditable = "plaintext-only"; } catch (e) { f.contentEditable = "true"; }  // older Firefox
    });
    page.scrollTop = scroll;
    resetBtn.disabled = !C.edited[t.file];
    wordOne.disabled = !wordOk(t);
    wordOne.title = wordOne.disabled ? "This one is saved as PDF" : "";
    downloadOne.disabled = !pdfOk(t);
    downloadOne.title = downloadOne.disabled ? "This one is saved as Word: use …as Word" : "";
    fitPreview();

    const missing = new Set();
    for (const tt of list()) missingFor(tt, valuesFor(tt)).forEach((m) => missing.add(m));
    status.className = "status" + (missing.size ? " warn" : "");
    status.textContent = (C.edited[t.file] ? "Edited by hand — form changes don't reach this letter until Reset. " : "") +
      (missing.size ? "Still empty: " + [...missing].join(", ") : "All fields filled — ready to download.");
  }

  function renderTabs() {
    tabs.innerHTML = "";
    list().forEach((t, i) => {
      const b = document.createElement("button");
      b.type = "button";
      b.setAttribute("role", "tab");
      b.textContent = `${i + 1}. ${t.title}` + (C.word ? (wordOnly(t) ? " · Word" : " · PDF") : "") + (C.edited[t.file] ? " ✎" : "");
      b.setAttribute("aria-selected", String(i === C.current));
      b.onclick = () => { C.current = i; renderTabs(); renderPreview(); };
      tabs.appendChild(b);
    });
  }

  function renderAmountWords() {
    for (const span of C.form.querySelectorAll(".words")) {
      const raw = C.form.elements[span.dataset.for].value.trim();
      const n = F.parseAmount(raw);
      span.classList.toggle("bad", raw !== "" && Number.isNaN(n));
      span.textContent = raw === "" ? "" : Number.isNaN(n) ? "Numbers only, e.g. 4500000 or 45,00,000"
        : `₹ ${F.formatIndian(n)}/- (${F.amountInWords(n)} Only)`;
    }
  }

  // ---- Downloads -----------------------------------------------------------

  function safeName(s) {
    return (s || "Student").replace(/[\\/:*?"<>|]+/g, " ").trim();
  }

  const studentName = () => safeName(C.compute(readForm()).sName);

  function confirmMissing(items) {
    const missing = new Set();
    for (const t of items) missingFor(t, valuesFor(t)).forEach((m) => missing.add(m));
    return !missing.size || window.confirm("These are still empty and will be left blank:\n\n• " +
      [...missing].join("\n• ") + "\n\nContinue anyway?");
  }

  // The browser's print window turns the pages into a PDF ("Save as PDF");
  // the page title becomes the suggested file name.
  function printLetters(items, name) {
    if (!confirmMissing(items)) return;
    const area = document.getElementById("print");
    area.innerHTML = items.map((t) => sheets(t, false)).join("");
    const title = document.title;
    document.title = name;
    window.addEventListener("afterprint", () => { document.title = title; area.innerHTML = ""; }, { once: true });
    rememberOtherSchool();
    window.print();
  }

  function save(blob, filename) {
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
  }

  // Word files: one letter as .docx, several as a .zip of .docx. PDF forms have no Word version.
  async function downloadWord(items) {
    const word = items.filter(wordOk);
    if (!word.length) return alert("This one is saved as PDF. Use “Save just this letter as PDF”.");
    if (!confirmMissing(word)) return;
    const student = studentName();
    const docs = [];
    for (const t of word) docs.push({ t, data: (await F.fillDocx(JSZip, t.bytes, valuesFor(t))).data });
    if (docs.length === 1) {
      save(new Blob([docs[0].data], { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }),
        `${student} - ${docs[0].t.title}.docx`);
    } else {
      const zip = new JSZip();
      for (const { t, data } of docs) zip.file(`${student} - ${list().indexOf(t) + 1}. ${t.title}.docx`, data);
      save(await zip.generateAsync({ type: "blob" }), `${student} - ${C.bundle}.zip`);
    }
    rememberOtherSchool();
  }

  const fail = (e) => alert("Something went wrong: " + e.message);

  // ---- Setup ---------------------------------------------------------------

  function isoDate(d) {
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
  }

  function update() {
    if (country === "za") {
      const form = C.form;
      form.elements.date.disabled = form.elements.dateBlank.checked;
      const school = readForm(true).school || "";
      document.getElementById("otherSchool").hidden = school !== "other";
      document.getElementById("savedNote").hidden = !school.startsWith("saved:");
      renderAmountWords();
    }
    renderPreview();
  }

  async function setCountry(code) {
    country = code;
    C = COUNTRIES[code];
    storeJson(COUNTRY_KEY, code);
    document.querySelectorAll('input[name="country"]').forEach((r) => { r.checked = r.value === code; });
    for (const [k, c] of Object.entries(COUNTRIES)) c.form.hidden = k !== code;
    document.body.dataset.country = code;
    tabs.innerHTML = "";
    if (!list().length) {
      page.innerHTML = "";
      status.className = "status";
      status.textContent = "Loading the documents…";
      try { await loadCountry(code); }
      catch (e) { status.className = "status warn"; status.textContent = "Could not load the templates: " + e.message; return; }
    }
    if (code !== country) return;   // switched again while loading
    renderTabs();
    update();
  }

  for (const [code, c] of Object.entries(COUNTRIES)) {
    const form = c.form;
    form.addEventListener("input", (e) => { if (STAFF.includes(e.target.name)) saveStaff(); if (code === country) update(); });
    form.addEventListener("change", () => { if (code === country) update(); });
    form.addEventListener("submit", (e) => {
      e.preventDefault();
      printLetters(list().filter(pdfOk), `${studentName()} - ${C.bundle}`);
    });
    form.querySelector("[data-act=word]").addEventListener("click", () => downloadWord(list()).catch(fail));
    form.querySelector("[data-act=clear]").addEventListener("click", () => {
      if (!window.confirm("Clear the form for the next student?")) return;
      form.reset();
      c.edited = {};
      form.elements.date.value = isoDate(new Date());
      if (code === "ph") restoreStaff();
      renderTabs();
      update();
      window.scrollTo(0, 0);
    });
  }
  document.querySelectorAll('input[name="country"]').forEach((r) => r.addEventListener("change", () => setCountry(r.value)));

  downloadOne.addEventListener("click", () => {
    const t = list()[C.current];
    if (t && pdfOk(t)) printLetters([t], `${studentName()} - ${t.title}`);
  });
  wordOne.addEventListener("click", () => { const t = list()[C.current]; if (t) downloadWord([t]).catch(fail); });
  window.addEventListener("resize", fitPreview);
  page.addEventListener("input", () => {
    const t = list()[C.current];
    const first = !C.edited[t.file];
    C.edited[t.file] = [...page.querySelectorAll(".flow > .p")].map((p) => p.outerHTML);
    if (first) { renderTabs(); resetBtn.disabled = false; }
  });
  // Re-split the pages once typing in a letter is done (text may have grown past a page).
  page.addEventListener("focusout", () => { const t = list()[C.current]; if (t && C.edited[t.file]) renderPreview(); });
  resetBtn.addEventListener("click", () => {
    const t = list()[C.current];
    if (!window.confirm("Undo your typed changes to this letter and fill it from the form again?")) return;
    delete C.edited[t.file];
    renderTabs();
    renderPreview();
  });
  document.getElementById("forgetSchool").addEventListener("click", () => {
    const m = /^saved:(\d+)$/.exec(readForm(true).school || "");
    const l = loadSchools();
    if (!m || !l[m[1]] || !window.confirm(`Remove "${l[m[1]].school}" from the saved schools?`)) return;
    l.splice(Number(m[1]), 1);
    storeJson(SCHOOLS_KEY, l);
    renderSavedSchools();
    C.form.elements.school.value = "mach1";
    update();
  });

  const today = isoDate(new Date());
  COUNTRIES.za.form.elements.date.value = today;
  COUNTRIES.ph.form.elements.date.value = today;
  restoreStaff();
  renderSavedSchools();
  setCountry(loadJson(COUNTRY_KEY, "za") === "ph" ? "ph" : "za");
})();
