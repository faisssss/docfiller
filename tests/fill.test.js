// Run with: node --test tests/
const test = require("node:test");
const assert = require("node:assert");
const fs = require("node:fs");
const path = require("node:path");
const JSZip = require("../vendor/jszip.min.js");
const F = require("../fill.js");

const ROOT = path.join(__dirname, "..");
const FILES = ["1_Sponsorship_Letter", "2_Self_Affidavit", "3_Affidavit_of_Support", "4_Financial_Support_Letter",
  "5_Covering_Letter"];

const SON_FATHER = {
  sName: "Arjun Nair", sGender: "son", passport: "z1234567", sMobile: "9000000001", sEmail: "arjun@example.com",
  sponsor: "father", pName: "Ravi Nair", spName: "Lekha Nair", pAge: "52", pProfession: "Engineer",
  incomeType: "salary",
  siblings: "Anand Nair", address: "Thekkethil House, Kakkanad, Ernakulam, Kerala 682030",
  school: "mach1", propCents: "25", propPlace: "Kakkanad", propDistrict: "Ernakulam",
  propValue: "4500000", goldValue: "12,50,000", goldSov: "40", incomeValue: "1800000", date: "2026-10-23",
};

const DAUGHTER_MOTHER = Object.assign({}, SON_FATHER, {
  sName: "Meera Das", sGender: "daughter", sponsor: "mother", pName: "Sudha Das", spName: "Mohan Das",
  incomeType: "business", siblings: "", school: "worcester", dateBlank: true,
  address: "Rose Villa\nPattom\nThiruvananthapuram",
});

async function fillText(file, form) {
  const bytes = fs.readFileSync(path.join(ROOT, "templates", file + ".docx"));
  const { data, missing } = await F.fillDocx(JSZip, bytes, F.computeValues(form));
  const zip = await JSZip.loadAsync(data);
  let text = "";
  for (const name of Object.keys(zip.files).filter((n) => F.PART_RE.test(n)).sort()) {
    const xml = await zip.file(name).async("string");
    text += xml.replace(/<w:br\/>/g, "\n").replace(/<\/w:p>/g, "\n").replace(/<[^>]+>/g, "") + "\n";
  }
  return { text: text.replace(/&amp;/g, "&"), missing };
}

test("amount in words uses Indian numbering", () => {
  assert.strictEqual(F.amountInWords(4500000), "Forty Five Lakh");
  assert.strictEqual(F.amountInWords(1250000), "Twelve Lakh Fifty Thousand");
  assert.strictEqual(F.amountInWords(25075300), "Two Crore Fifty Lakh Seventy Five Thousand Three Hundred");
  assert.strictEqual(F.amountInWords(101), "One Hundred One");
  assert.strictEqual(F.formatIndian(4500000), "45,00,000");
  assert.strictEqual(F.formatIndian(125000000), "12,50,00,000");
  assert.strictEqual(F.formatIndian(950), "950");
  assert.strictEqual(F.parseAmount("45,00,000"), 4500000);
  assert.ok(Number.isNaN(F.parseAmount("forty lakh")));
});

test("address splits at commas or lines", () => {
  assert.deepStrictEqual(F.addressLines("A House, B Road, C"), ["A House", "B Road", "C"]);
  assert.deepStrictEqual(F.addressLines("A House, B Road\nC"), ["A House, B Road", "C"]);
});

for (const file of FILES) {
  test(`${file}: son/father fills every placeholder`, async () => {
    const { text, missing } = await fillText(file, SON_FATHER);
    assert.deepStrictEqual(missing, []);
    assert.ok(!text.includes("{{"), text.match(/\{\{\w+\}\}/g));
    assert.ok(text.includes("Arjun Nair"));
    assert.ok(text.includes("Mach1 Aviation Academy"));
    assert.ok(!/\bher\b|\bshe\b|\bdaughter|Mrs\. Ravi/.test(text), "wrong gender wording");
    assert.ok(text.includes("9000000001") && text.includes("arjun@example.com"), "student contact in footer");
    assert.ok(text.includes("23/10/2026"));
  });

  test(`${file}: daughter/mother, Worcester, no siblings`, async () => {
    const { text, missing } = await fillText(file, DAUGHTER_MOTHER);
    assert.deepStrictEqual(missing, []);
    assert.ok(!text.includes("{{"));
    assert.ok(text.includes("Worcester Flying School"));
    assert.ok(!text.includes("Mach1") && !text.includes("Benoni"));
    const own = text.replace("containing his signature", "");  // fixed text about the passport officer
    assert.ok(!/\bhis\b|\bhe\b|\bson\b/.test(own), "wrong gender wording");
    assert.ok(text.includes("    /    /2026"));
  });
}

test("sponsorship letter wording", async () => {
  const a = (await fillText("1_Sponsorship_Letter", SON_FATHER)).text;
  assert.ok(a.includes("I Mr. Ravi Nair, aged 52 years, father of Mr. Arjun Nair, Permanent resident of Thekkethil House, Kakkanad, Ernakulam, Kerala 682030 solemnly"));
  assert.ok(a.includes("consisting my wife Mrs. Lekha Nair and my son Arjun Nair and his sibling Anand Nair. "));
  assert.ok(a.includes("Indian Rupees 45,00,000/- (Forty Five Lakh Only)."));
  assert.ok(a.includes("Rupees 12,50,000/- (Twelve Lakh Fifty Thousand Only) as its"));
  assert.ok(a.includes("Rupees 18,00,000/- (Eighteen Lakh Only) through my salary annually"));
  assert.ok(a.includes("in Kakkanad, Ernakulam, Kerala."));
  assert.ok(a.includes("I am working as an Engineer. My salary is"));
  assert.ok(a.includes("Ravi Nair (Father)\n\nThekkethil House\nKakkanad\nErnakulam\nKerala 682030"));

  const b = (await fillText("1_Sponsorship_Letter", DAUGHTER_MOTHER)).text;
  assert.ok(b.includes("consisting my husband Mr. Mohan Das and my daughter Meera Das. "));
  assert.ok(b.includes("My revenue from the business is the main source"));
  assert.ok(b.includes("income derived from my business."));
});

test("self affidavit and support letter wording", async () => {
  const s = (await fillText("2_Self_Affidavit", DAUGHTER_MOTHER)).text;
  assert.ok(s.includes("I, Ms. Meera Das D/O Mrs. Sudha Das, Rose Villa, Pattom, Thiruvananthapuram have applied in Worcester Flying School, Worcester Airfield"));
  assert.ok(s.includes("My Passport No. Z1234567"));
  const a = (await fillText("3_Affidavit_of_Support", SON_FATHER)).text;
  assert.ok(a.includes("during his stay at 9, 9th road, Vlakfontein, No-69-IR, Benoni 1501, SOUTH AFRICA."));
  const w = (await fillText("3_Affidavit_of_Support", DAUGHTER_MOTHER)).text;
  assert.ok(w.includes("stay in Vreugde Avenue 6, Worcester West, 850, SOUTH AFRICA,"));
  const f = (await fillText("4_Financial_Support_Letter", SON_FATHER)).text;
  assert.ok(f.includes("Financial support for Mr. Arjun Nair"));
  assert.ok(f.includes("I, Mr. Ravi Nair, father of Mr. Arjun Nair, that I will financially support my son for his studies"));
});

test("covering letter wording", async () => {
  const a = (await fillText("5_Covering_Letter", SON_FATHER)).text;
  assert.ok(a.includes("Date: 23/10/2026"));
  assert.ok(a.includes("From,\nArjun Nair\nThekkethil House\nKakkanad\nErnakulam\nKerala 682030"));
  assert.ok(a.includes("My passport number is Z1234567. I have been accepted into the Commercial Pilot license course at Mach1 Aviation Academy located in Springs Airfield."));
  assert.ok(a.includes("I will be funded by my father for my course"));
  assert.ok(a.includes("flight school Mach1 Aviation Academy at 9, 9th road, Vlakfontein, No-69-IR, Benoni 1501, South Africa."));
  assert.ok(a.includes("Mob: +91 9000000001"));
  const b = (await fillText("5_Covering_Letter", DAUGHTER_MOTHER)).text;
  assert.ok(b.includes("Date:     /    /2026"));
  assert.ok(b.includes("I will be funded by my mother for my course"));
  assert.ok(b.includes("flight school Worcester Flying School at Vreugde Avenue 6, Worcester West, 850, South Africa."));
});

test("other school uses the typed name, town and address", async () => {
  const other = Object.assign({}, SON_FATHER, { school: "other", oSchool: "Skyhawk Aviation",
    oTown: "Grand Central", oAddress: "12 Runway Rd, Midrand 1685" });
  for (const file of FILES) {
    const { text, missing } = await fillText(file, other);
    assert.deepStrictEqual(missing, [], file);
    assert.ok(text.includes("Skyhawk Aviation") && !text.includes("Mach1"), file);
  }
  const s = (await fillText("2_Self_Affidavit", other)).text;
  assert.ok(s.includes("Skyhawk Aviation, Grand Central Airfield"));
  const c = (await fillText("5_Covering_Letter", other)).text;
  assert.ok(c.includes("flight school Skyhawk Aviation at 12 Runway Rd, Midrand 1685, South Africa."));
  const { missing } = await fillText("3_Affidavit_of_Support", Object.assign({}, other, { oTown: "", oAddress: "" }));
  assert.deepStrictEqual(missing.sort(), ["School town", "Student's address in SA"]);
});

test("missing fields are reported", async () => {
  const { missing } = await fillText("2_Self_Affidavit", Object.assign({}, SON_FATHER, { passport: "", sEmail: "" }));
  assert.deepStrictEqual(missing.sort(), ["Email", "Passport no."]);
});

function bundle(file) {
  const js = fs.readFileSync(path.join(ROOT, file), "utf8");
  return JSON.parse(js.slice(js.indexOf(".concat(") + 8, js.lastIndexOf(")")));
}

test("templates.js and templates-ph.js match templates/", () => {
  const za = bundle("templates.js"), ph = bundle("templates-ph.js");
  assert.strictEqual(za.length, 5);
  assert.strictEqual(ph.length, 8);
  for (const t of za) {
    assert.strictEqual(t.data, fs.readFileSync(path.join(ROOT, "templates", t.file + ".docx")).toString("base64"));
  }
  for (const t of ph) {
    if (t.pages) { assert.ok(t.pages.length && t.pages[0].svg.startsWith("<svg"), t.file); continue; }
    assert.strictEqual(t.data, fs.readFileSync(path.join(ROOT, "templates", "ph", t.file + ".docx")).toString("base64"));
  }
});

// ---- Philippines ----------------------------------------------------------

const PH = {
  sFirst: "Arjun", sMiddle: "K", sSurname: "Nair", sSex: "male", sDob: "2005-03-09", sBirthPlace: "Kochi",
  sCivil: "single", sReligion: "Hindu", sHealth: "Good", sMobile: "9000000001", sEmail: "arjun@example.com",
  address: "Thekkethil House, Kakkanad, Ernakulam, Kerala 682030", passport: "z1234567", ppPlace: "Kochi",
  ppIssue: "2022-01-10", ppExpiry: "2032-01-09", fatherName: "Ravi Nair", fatherEmail: "ravi@example.com",
  fatherMobile: "9000000002", motherName: "Lekha Nair", motherEmail: "lekha@example.com", motherMobile: "9000000003",
  sponsor: "father", spAge: "52", spPassport: "p7654321", spPpPlace: "Kochi", spPpDate: "2020-05-04", city: "Kochi",
  regNo: "AER-0042", course: "Commercial Pilot Licence (CPL) – Package A", batchStart: "2027-02-01",
  feeUsd: "45000", otherUsd: "3000", livingUsd: "5000", date: "2026-12-05",
  adminName: "Anu", adminPhone: "9000000010", coordName: "Binu", coordPhone: "9000000011",
};
const PH_FILES = ["T01_Appointment_Email", "T04_Covering_Letter", "T05_Financial_Support", "T08_Appointment_Checklist",
  "T11_Joining_Letter", "T12_Joining_Letter_Email"];

async function fillPh(file, form) {
  const bytes = fs.readFileSync(path.join(ROOT, "templates", "ph", file + ".docx"));
  const { data, missing } = await F.fillDocx(JSZip, bytes, F.computePhValues(form));
  const zip = await JSZip.loadAsync(data);
  let text = "";
  for (const name of Object.keys(zip.files).filter((n) => F.PART_RE.test(n)).sort()) {
    const xml = await zip.file(name).async("string");
    text += xml.replace(/<w:br\/>/g, "\n").replace(/<\/w:p>/g, "\n").replace(/<[^>]+>/g, "") + "\n";
  }
  return { text: text.replace(/&amp;/g, "&"), missing };
}

for (const file of PH_FILES) {
  test(`${file}: fills every placeholder, no yellow labels left`, async () => {
    const { text, missing } = await fillPh(file, PH);
    assert.deepStrictEqual(missing, []);
    assert.ok(!text.includes("{{") && !/\[[A-Z][^\]]*\]/.test(text), text.match(/\{\{\w+\}\}|\[[A-Z][^\]]*\]/g));
    assert.ok(!/yellow field|Template note/.test(text), "admin notes removed");
  });
}

test("philippines wording", async () => {
  const c = (await fillPh("T04_Covering_Letter", PH)).text;
  assert.ok(c.includes("I am Mr Arjun K Nair, a citizen of India, holding Indian Passport Number Z1234567."));
  assert.ok(c.includes("commence on 01-Feb-2027.") && c.includes("Date: 05-Dec-2026"));
  const f = (await fillPh("T05_Financial_Support", Object.assign({}, PH, { sSex: "female", sponsor: "mother" }))).text;
  assert.ok(f.includes("I, Lekha Nair, aged 52 years, mother of Ms Arjun K Nair, residing at Thekkethil House, Kakkanad,"));
  assert.ok(f.includes("issued at Kochi on 04-May-2020.") && f.includes("my daughter during her entire training"));
  assert.ok(f.includes("Course fees: USD 45,000") && f.includes("Living expenses / pocket money: USD 5,000"));
  const j = (await fillPh("T12_Joining_Letter_Email", PH)).text;
  assert.ok(j.includes("CC: lekha@example.com, ceo@aerowis.com") === false && j.includes("CC: ravi@example.com, ceo@aerowis.com"));
  assert.ok(j.includes("by 12-Dec-2026") && j.includes("Dear Arjun,"));
  const l = (await fillPh("T11_Joining_Letter", PH)).text;
  assert.ok(l.includes("Anu · 9000000010") && l.includes("Binu · 9000000011") && l.includes("USD 45,000"));
});

test("pdf forms report what is missing", () => {
  const forms = require("../forms.js");
  const visa = { file: "T02_Visa_Application_Form", pages: [] };
  const v = F.computePhValues(PH);
  assert.strictEqual(v.dob, "09/03/2005");
  assert.strictEqual(v.age, "21");
  assert.deepStrictEqual(forms.missing(visa, v).sort(), ["Length of stay", "National ID no.", "Port of entry"]);
  assert.deepStrictEqual(forms.missing({ file: "T07_Registration_Form" }, v), ["Stay in ROYHLE accommodation"]);
});
