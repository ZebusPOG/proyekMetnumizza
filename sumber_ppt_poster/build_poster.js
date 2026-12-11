const path = require("path");
const fs = require("fs");
const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const fa = require("react-icons/fa");
const { applyTheme } = require(process.env.PPTX_SKILL + "/scripts/apply_theme.js");

const PROJ = process.argv[2], OUT = process.argv[3];
const FIG = path.join(PROJ, "figures");
const R = JSON.parse(fs.readFileSync(path.join(FIG, "ringkasan.json"), "utf8"));
const THEME = {
  name: "Surya SDG7", headFontFace: "Cambria", bodyFontFace: "Calibri",
  colors: { dk1: "1F2A24", lt1: "FFFFFF", dk2: "52665A", lt2: "EEF5F0", accent1: "2D6A4F", accent2: "D99A1E",
    accent3: "74C69D", accent4: "8C6D3F", accent5: "1B4332", accent6: "9AAFA2", hlink: "2D6A4F", folHlink: "6A4CE2" },
};
const HEX = THEME.colors;
const idn = (x, d = 0) => Number(x).toLocaleString("en-US", { minimumFractionDigits: d, maximumFractionDigits: d })
  .replace(/,/g, "X").replace(/\./g, ",").replace(/X/g, ".");
async function icon(Comp) {
  const svg = ReactDOMServer.renderToStaticMarkup(React.createElement(Comp, { color: "#FFFFFF", size: 256 }));
  return "image/png;base64," + (await sharp(Buffer.from(svg)).png().toBuffer()).toString("base64");
}

(async () => {
  const pres = new pptxgen();
  pres.defineLayout({ name: "A3_POTRET", width: 11.69, height: 16.54 });
  pres.layout = "A3_POTRET";
  pres.title = "Poster: Analisis Potensi PLTS Atap dengan Metode Numerik (SDG 7)";
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  const C = pres.SchemeColor;
  const W = 11.69, H = 16.54, M = 0.5, G = 0.3;
  const FW = W - 2 * M;               // lebar isi
  const colW = (FW - G) / 2;

  const ICON = {};
  for (const [k, c] of Object.entries({ panel: fa.FaSolarPanel, db: fa.FaDatabase, flask: fa.FaFlask,
    home: fa.FaHome, leaf: fa.FaLeaf, money: fa.FaMoneyBillWave, city: fa.FaCity })) ICON[k] = await icon(c);

  const s = pres.addSlide();
  s.background = { color: HEX.lt1 };
  const T = (text, o) => s.addText(text, { margin: 0, isTextBox: true, valign: "top", ...o });
  const circ = (k, x, y, d, fill = C.accent1) => {
    s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: fill }, line: { color: fill, width: 0 }, objectName: "ikon-lingkaran" });
    s.addImage({ data: ICON[k], x: x + d * 0.25, y: y + d * 0.25, w: d * 0.5, h: d * 0.5, altText: k });
  };
  const card = (x, y, w, h, fill = C.background2) => s.addShape(pres.shapes.RECTANGLE,
    { x, y, w, h, fill: { color: fill }, line: { color: "C9D9CE", width: 0.75 }, objectName: "kartu" });
  // judul bagian: nomor dalam lingkaran + teks
  const heading = (no, t, x, y, w) => {
    T(String(no), { x, y, w: 0.4, h: 0.42, valign: "middle", fontFace: THEME.headFontFace, fontSize: 19, bold: true, color: C.accent1 });
    T(t, { x: x + 0.4, y, w: w - 0.4, h: 0.42, fontFace: THEME.headFontFace, fontSize: 19, bold: true, color: C.accent5, valign: "middle" });
  };
  async function fig(file, x, y, w, maxH) {
    const f = path.join(FIG, file); const m = await sharp(f).metadata(); const ar = m.width / m.height;
    let iw = w, ih = w / ar; if (ih > maxH) { ih = maxH; iw = ih * ar; }
    s.addImage({ path: f, x: x + (w - iw) / 2, y, w: iw, h: ih, altText: file }); return ih;
  }
  const BORDER = { type: "solid", color: "C9D9CE", pt: 0.75 };
  const th = (t, o = {}) => ({ text: t, options: { bold: true, color: "1B4332", fill: { color: "E3EFE7" }, ...o } });
  const td = (t, o = {}) => ({ text: t, options: { color: HEX.dk1, ...o } });

  // ================= 1. HEADER & IDENTITAS =================
  s.addShape(pres.shapes.LINE, { x: M, y: 2.72, w: FW, h: 0, line: { color: "2D6A4F", width: 1.5 }, objectName: "garis-kepala" });
  T("Analisis Potensi PLTS Atap Rumah Tangga di Jakarta dengan Metode Numerik", { x: M, y: 0.3, w: 8.4, h: 1.55,
    fontFace: THEME.headFontFace, fontSize: 30, bold: true, color: "1B4332" });
  T("Studi Kasus SDG 7: Energi Bersih dan Terjangkau", { x: M, y: 1.76, w: 8.4, h: 0.38, fontSize: 17, color: C.text2 });
  T("Kelompok 5  ·  Kelas B", { x: M, y: 2.18, w: 8.6, h: 0.24, fontSize: 11, bold: true, color: C.text1 });
  T("Justin Jeremy Asta (140810250004)  ·  Danias Timothy Marpaung (140810250058)  ·  Ahmad Izza Robbani (140810250100)",
    { x: M, y: 2.42, w: 8.6, h: 0.24, fontSize: 11, color: C.text1 });
  s.addShape(pres.shapes.RECTANGLE, { x: 9.4, y: 0.35, w: 1.8, h: 1.8, fill: { color: C.accent1 }, line: { color: C.accent1, width: 0 }, objectName: "blok-sdg" });
  T("7", { x: 9.55, y: 0.4, w: 1.5, h: 0.95, fontFace: THEME.headFontFace, fontSize: 54, bold: true, color: C.background1 });
  T("ENERGI BERSIH DAN TERJANGKAU", { x: 9.55, y: 1.4, w: 1.55, h: 0.65, fontFace: THEME.headFontFace, fontSize: 10, bold: true, color: C.background1 });
  T("Praktikum Metode Numerik 2026", { x: 9.0, y: 2.3, w: 2.45, h: 0.28, align: "center", fontSize: 10, color: C.text2 });

  // ================= 2. LATAR BELAKANG & RUMUSAN MASALAH =================
  let y = 2.88;
  heading(1, "Latar Belakang & Rumusan Masalah", M, y, FW);
  T([
    { text: "SDG 7 menargetkan energi yang terjangkau (target 7.1) dan porsi energi terbarukan yang lebih besar (target 7.2). Indonesia menargetkan bauran EBT 23% pada 2025 (PP 79/2014), tetapi listrik Jawa masih didominasi batu bara.", options: { breakLine: true } },
    { text: " ", options: { breakLine: true, fontSize: 4 } },
    { text: "Jakarta menerima radiasi matahari rata-rata " },
    { text: idn(R.GHI_HARIAN_RATA, 1) + " kWh/m² per hari", options: { bold: true } },
    { text: ", sehingga PLTS atap menjadi kontribusi paling mudah bagi rumah tangga. Data radiasi berupa titik pengukuran tanpa rumus, sehingga turunan, akar, dan integralnya harus dihitung secara numerik." },
  ], { x: M, y: y + 0.5, w: colW, h: 1.55, fontSize: 11.5, color: C.text1 });
  const x2 = M + colW + G;
  card(x2, y + 0.5, colW, 1.55);
  const qs = [
    "Bagaimana mengisi data radiasi yang tidak tercatat (logger tiap 2 jam)?",
    "Seberapa cepat daya berubah, dan kapan daya mencapai puncak?",
    "Jam berapa PLTS mampu menanggung seluruh beban rumah?",
    "Berapa energi harian/bulanan dan persen kebutuhan yang terpenuhi?",
    "Berapa kapasitas baterai untuk menyimpan surplus siang?",
  ];
  T([{ text: "Yang dicari secara numerik:", options: { bold: true, breakLine: true } },
     ...qs.map((q, i) => ({ text: q, options: { bullet: { type: "number" }, breakLine: i < qs.length - 1 } }))],
    { x: x2 + 0.15, y: y + 0.58, w: colW - 0.3, h: 1.42, fontSize: 11, color: C.text1, paraSpaceAfter: 1 });

  // ================= 3. DATA & METODE NUMERIK =================
  y = 5.05;
  heading(2, "Data & Metode Numerik", M, y, FW);
  const dataCards = [
    ["", "Data sekunder (open source)", "NASA POWER Hourly API, parameter ALLSKY_SFC_SW_DWN (radiasi, W/m²), Jakarta (−6,21°; 106,85°), 1–31 Agustus 2025, 744 data per jam."],
    ["", "Data dummy & asumsi", "Profil beban rumah 2.200 VA (dummy, " + idn(R.E_BEBAN_HARIAN, 2) + " kWh/hari). PLTS 2 kWp, PR 0,80: P(t) = 2 · G(t)/1000 · 0,8 kW. Efisiensi baterai η = 0,95."],
  ];
  dataCards.forEach(([k, t, d], i) => {
    const x = M + i * (colW + G);
    card(x, y + 0.5, colW, 0.86);
    T([{ text: t, options: { bold: true, breakLine: true, fontSize: 12, color: HEX.dk1 } }, { text: d, options: { fontSize: 10.5, color: HEX.dk2 } }],
      { x: x + 0.15, y: y + 0.55, w: colW - 0.3, h: 0.78, valign: "middle" });
  });
  const metode = [
    ["Interpolasi Lagrange & Newton DD (P6)", "Pₙ(s) = Σ yᵢ·Lᵢ(s)\nPₙ(s) = a₀ + a₁(s−s₀) + a₂(s−s₀)(s−s₁) + …", "7 titik (06–18, tiap 2 jam), orde 6, s = t − 12", "Data diskrit; polinom melewati semua titik data"],
    ["Horner (P4)", "bₖ = cₖ + bₖ₊₁·s → P(s) = b₀\ncₖ' = bₖ + cₖ₊₁'·s → P'(s) = c₁'", "Polinom derajat 6", "Evaluasi P(t) dan P'(t) paling efisien untuk Newton-Raphson"],
    ["Turunan numerik (P7)", "f' ≈ (fᵢ₊₁ − fᵢ₋₁)/2h\nf'' ≈ (fᵢ₊₁ − 2fᵢ + fᵢ₋₁)/h²", "h = 1 jam; beda maju, mundur, pusat", "Laju perubahan daya dari data tanpa rumus fungsi"],
    ["Akar: Tabulasi, Bisection, Regula Falsi, Newton-Raphson, Secant (P2–P3)", "f(t) = P(t) − L = 0\nc = (a+b)/2;   tᵢ₊₁ = tᵢ − f(tᵢ)/f'(tᵢ)", "L = " + idn(R.L_SIANG, 2) + " kW, Δx = 1 jam, ε = 10⁻⁶, maks. 100 iterasi", "Mencari jam P(t) = L; membandingkan kecepatan konvergensi"],
    ["Trapesium komposit (P8)", "E ≈ h/2 · [f₀ + 2Σfᵢ + fₙ]", "n = 1, 2, 3, 4, 6, 12 (06–18); n = 23 per hari", "Energi = luas daerah di bawah kurva daya"],
    ["PDB orde 1: Euler & Runge-Kutta 4 (P9)", "dE/dt = η(P − L) atau (P − L)/η\nEᵢ₊₁ = Eᵢ + h/6·(k₁ + 2k₂ + 2k₃ + k₄)", "h = 1; 0,5; 0,25 jam; acuan RK4 h = 0,01; t = 06→30", "Mensimulasikan isi baterai dari waktu ke waktu"],
  ];
  const colWs = [2.3, 3.35, 2.55, 2.49];
  s.addTable([
    [th("Metode (Pertemuan)"), th("Rumus inti"), th("Parameter"), th("Alasan pemilihan")],
    ...metode.map(r => [td(r[0], { bold: true }), td(r[1]), td(r[2]), td(r[3], { color: HEX.dk2 })]),
  ], { x: M, y: y + 1.5, w: FW, colW: colWs, fontSize: 9.5, fontFace: "Calibri", border: BORDER, fill: { color: "FFFFFF" },
    margin: [0.03, 0.06, 0.03, 0.06], valign: "middle", rowH: [0.26, 0.42, 0.42, 0.42, 0.42, 0.3, 0.42] });
  T("Ketelitian setiap metode diukur dengan galat relatif (P1):  Eₐ = |(nilai acuan − hampiran) / nilai acuan| × 100%",
    { x: M, y: y + 4.28, w: FW, h: 0.24, fontSize: 10, italic: true, color: C.text2 });

  // ================= 4. VISUALISASI HASIL & EVALUASI =================
  y = 9.68;
  heading(3, "Visualisasi Hasil & Evaluasi Komputasi", M, y, FW);
  const fw3 = (FW - 2 * 0.2) / 3;
  const figs = ["05_akar.png", "07_energi_bulanan.png", "09_baterai.png"];
  for (let i = 0; i < 3; i++) await fig(figs[i], M + i * (fw3 + 0.2), y + 0.5, fw3, 1.65);
  const ty = y + 2.25;
  s.addTable([
    [th("Ringkasan hasil"), th("Nilai")],
    [td("Daya puncak (Secant pada P'(t) = 0)"), td(idn(R.P_PUNCAK, 2) + " kW, pukul " + R.JAM_PUNCAK, { bold: true })],
    [td("PLTS menanggung seluruh beban"), td(R.T_MULAI + "–" + R.T_SELESAI + " (±" + idn(R.DURASI_MANDIRI, 1) + " jam)", { bold: true })],
    [td("Energi PLTS rata-rata"), td(idn(R.E_RATA, 2) + " kWh/hari (" + idn(R.E_BULAN, 0) + " kWh/bulan)", { bold: true })],
    [td("Kebutuhan rumah terpenuhi"), td(idn(R.PERSEN_TERCUKUPI, 0) + "%", { bold: true })],
    [td("Kapasitas baterai (puncak E(t))"), td("±" + idn(R.KAPASITAS_BATERAI, 1) + " kWh", { bold: true })],
  ], { x: M, y: ty, w: colW, colW: [2.75, colW - 2.75], fontSize: 10, fontFace: "Calibri", border: BORDER,
    fill: { color: "FFFFFF" }, margin: [0.03, 0.06, 0.03, 0.06], rowH: 0.25, valign: "middle" });
  const it = R.iterasi, tr = R.trapesium, pd = R.pdb;
  s.addTable([
    [th("Evaluasi galat & perbandingan"), th("Hasil")],
    [td("Interpolasi, galat jam 09–15"), td("Linear " + idn(R.GALAT_INTERP_LINEAR, 2) + "%  ·  orde 6 " + idn(R.GALAT_INTERP_ORDE6, 2) + "%")],
    [td("Akar pagi, jumlah iterasi"), td("Bisection " + it.Bisection[0] + " · RF " + it["Regula Falsi"][0] + " · NR " + it["Newton-Raphson"][0] + " · Secant " + it.Secant[0])],
    [td("Trapesium, galat vs n = 12"), td("n=1: " + idn(tr[0]["Galat relatif (%)"], 1) + "% · n=2: " + idn(tr[1]["Galat relatif (%)"], 1) + "% · n=4: " + idn(tr[3]["Galat relatif (%)"], 2) + "%")],
    [td("PDB, galat E maks (h = 1 jam)"), td("Euler " + idn(pd[0]["Galat E maks (%)"], 2) + "%  ·  RK4 " + idn(pd[3]["Galat E maks (%)"], 2) + "%")],
    [td("PDB Euler, efek h"), td("h=1: " + idn(pd[0]["Galat E maks (%)"], 2) + "% → h=0,5: " + idn(pd[1]["Galat E maks (%)"], 2) + "% → h=0,25: " + idn(pd[2]["Galat E maks (%)"], 2) + "%")],
  ], { x: x2, y: ty, w: colW, colW: [2.05, colW - 2.05], fontSize: 10, fontFace: "Calibri", border: BORDER,
    fill: { color: "FFFFFF" }, margin: [0.03, 0.06, 0.03, 0.06], rowH: 0.25, valign: "middle" });

  // ================= 5. INSIGHT & IMPLIKASI SDG =================
  y = 13.7;
  heading(4, "Insight & Implikasi terhadap SDG 7", M, y, FW);
  const by = y + 0.5;
  s.addShape(pres.shapes.RECTANGLE, { x: M, y: by, w: FW, h: 1.0, fill: { color: C.background2 }, line: { color: "C9D9CE", width: 0.75 }, objectName: "pita-dampak" });
  const imp = [
    ["home", idn(R.PERSEN_TERCUKUPI, 0) + "%", "kebutuhan listrik rumah dari surya (7.2)"],
    ["leaf", idn(R.CO2_TAHUN / 1000, 1) + " ton", "CO₂ per rumah per tahun dihindari (7.2)"],
    ["money", "Rp" + idn(R.HEMAT_DENGAN_BATERAI / 1e6, 1) + " jt", "hemat tagihan per tahun dengan baterai (7.1)"],
    ["city", idn(R.CO2_100RB_TON / 1000, 0) + " ribu ton", "CO₂ per tahun jika 100.000 rumah (7.2)"],
  ];
  const iw = FW / 4;
  imp.forEach(([k, b, l], i) => {
    const x = M + i * iw + 0.2;
    if (i > 0) s.addShape(pres.shapes.LINE, { x: M + i * iw, y: by + 0.15, w: 0, h: 0.7, line: { color: "C9D9CE", width: 0.75 }, objectName: "pemisah" });
    T(b, { x, y: by + 0.08, w: iw - 0.35, h: 0.45, fontFace: THEME.headFontFace, fontSize: 18, bold: true, color: C.text1, valign: "bottom" });
    T(l, { x, y: by + 0.56, w: iw - 0.35, h: 0.4, fontSize: 9.5, color: C.text2 });
  });
  const iy = by + 1.12;
  T([{ text: "Insight", options: { bold: true, breakLine: true, color: HEX.dk1, fontSize: 12 } },
     { text: "PLTS atap 2 kWp sudah memenuhi " + idn(R.PERSEN_TERCUKUPI, 0) + "% kebutuhan rumah, tetapi produksinya hanya tersedia siang hari sementara beban puncak terjadi malam. Tanpa baterai, surplus " + idn(R.E_SURPLUS, 1) + " kWh/hari tidak langsung terpakai.", options: { color: HEX.dk2 } }],
    { x: M, y: iy, w: colW, h: 1.0, fontSize: 10.5 });
  T([{ text: "Rekomendasi untuk capaian SDG 7", options: { bold: true, breakLine: true, color: HEX.dk1, fontSize: 12 } },
     { text: "Jalankan peralatan berat pukul " + R.T_MULAI + "–" + R.T_SELESAI + ", tambahkan baterai ±4 kWh, dan dorong insentif PLTS atap agar porsi energi terbarukan (7.2) naik dan listrik lebih terjangkau (7.1).", options: { color: HEX.dk2 } }],
    { x: x2, y: iy, w: colW, h: 1.0, fontSize: 10.5 });

  T("Referensi: NASA POWER Hourly API (power.larc.nasa.gov) · UN SDG 7 (sdgs.un.org/goals/goal7) · PP 79/2014 tentang KEN · Materi Praktikum Metode Numerik Pertemuan 1–9 · Asumsi: emisi 0,87 kg CO₂/kWh, tarif Rp1.444,70/kWh",
    { x: M, y: H - 0.27, w: FW, h: 0.22, fontSize: 8.5, color: C.text2 });

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
})().catch(e => { console.error(e); process.exit(1); });
