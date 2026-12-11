const path = require("path");
const fs = require("fs");
const pptxgen = require("pptxgenjs");
const sharp = require("sharp");
const { applyTheme } = require(process.env.PPTX_SKILL + "/scripts/apply_theme.js");

const PROJ = process.argv[2];
const OUT = process.argv[3];
const FIG = path.join(PROJ, "figures");
const R = JSON.parse(fs.readFileSync(path.join(FIG, "ringkasan.json"), "utf8"));

const THEME = {
  name: "Metnum SDG7",
  headFontFace: "Cambria",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "1F2A24", lt1: "FFFFFF", dk2: "52665A", lt2: "EEF5F0",
    accent1: "2D6A4F", accent2: "D99A1E", accent3: "74C69D", accent4: "8C6D3F",
    accent5: "1B4332", accent6: "9AAFA2", hlink: "2D6A4F", folHlink: "6A4CE2",
  },
};
const HEX = THEME.colors;
const idn = (x, d = 0) =>
  Number(x).toLocaleString("en-US", { minimumFractionDigits: d, maximumFractionDigits: d })
    .replace(/,/g, "X").replace(/\./g, ",").replace(/X/g, ".");

(async () => {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE"; // 13.33 x 7.5
  pres.title = "Analisis Potensi PLTS Atap dengan Metode Numerik (SDG 7)";
  pres.author = "Kelompok 5 Kelas B";
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  const C = pres.SchemeColor;
  const W = 13.333, H = 7.5, M = 0.6, CW = W - 2 * M;
  const FOOT = "Praktikum Metode Numerik 2026  |  SDG 7 Energi Bersih dan Terjangkau";

  pres.defineSlideMaster({
    title: "JUDUL",
    background: { color: HEX.lt1 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: M, y: 1.6, w: 9.2, h: 2.2, fontFace: THEME.headFontFace,
          fontSize: 36, bold: true, color: C.accent5, valign: "top", align: "left", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "body", type: "body", x: M, y: 3.95, w: 9.2, h: 0.5, fontSize: 20,
          color: C.text2, align: "left", margin: 0 }, text: "" } },
    ],
  });
  pres.defineSlideMaster({
    title: "KONTEN",
    background: { color: HEX.lt1 },
    slideNumber: { x: W - M - 0.6, y: H - 0.42, w: 0.6, h: 0.3, fontSize: 10, color: HEX.dk2, align: "right" },
    objects: [
      { text: { text: FOOT, options: { x: M, y: H - 0.42, w: 8, h: 0.3, fontSize: 10, color: C.text2, margin: 0 } } },
      { placeholder: { options: { name: "title", type: "title", x: M, y: 0.4, w: CW, h: 0.75,
          fontFace: THEME.headFontFace, fontSize: 28, bold: true, color: C.accent5, valign: "middle", align: "left", margin: 0 }, text: "" } },
    ],
  });

  // ---------- helpers ----------
  const T = (s, text, o) => s.addText(text, { margin: 0, isTextBox: true, valign: "top", fontSize: 15, color: C.text1, ...o });
  const BORDER = { type: "solid", color: "C9D9CE", pt: 0.75 };
  const th = (t, o = {}) => ({ text: t, options: { bold: true, color: HEX.accent5, fill: { color: "E3EFE7" }, ...o } });
  const td = (t, o = {}) => ({ text: t, options: { color: HEX.dk1, ...o } });
  function table(s, rows, o) {
    s.addTable(rows, { fontSize: 13, fontFace: "Calibri", border: BORDER, fill: { color: "FFFFFF" },
      margin: [0.05, 0.08, 0.05, 0.08], valign: "middle", ...o });
  }
  async function figure(s, file, x, y, w, maxH) {
    const f = path.join(FIG, file);
    const m = await sharp(f).metadata(); const ar = m.width / m.height;
    let iw = w, ih = w / ar;
    if (maxH && ih > maxH) { ih = maxH; iw = ih * ar; }
    s.addImage({ path: f, x, y, w: iw, h: ih, altText: file });
    return { w: iw, h: ih };
  }
  const bullets = (items) => items.map((t, i) => ({ text: t, options: { bullet: true, breakLine: i < items.length - 1 } }));
  const RX = 8.55, RW = W - M - RX;   // kolom kanan di slide gambar + teks

  // =============== 1. JUDUL ===============
  pres.addSection({ title: "Pendahuluan" });
  let s = pres.addSlide({ masterName: "JUDUL", sectionTitle: "Pendahuluan" });
  s.addText("Analisis Potensi PLTS Atap Rumah Tangga di Jakarta dengan Metode Numerik", { placeholder: "title" });
  s.addText("Studi Kasus SDG 7: Energi Bersih dan Terjangkau", { placeholder: "body" });
  T(s, [
    { text: "Kelompok 5  ·  Kelas B", options: { breakLine: true, bold: true, color: HEX.dk1 } },
    { text: "Justin Jeremy Asta (140810250004)", options: { breakLine: true } },
    { text: "Danias Timothy Marpaung (140810250058)", options: { breakLine: true } },
    { text: "Ahmad Izza Robbani (140810250100)" },
  ], { x: M, y: 4.85, w: 9.2, h: 1.4, fontSize: 14, color: C.text2, paraSpaceAfter: 2 });
  T(s, "Proyek Praktikum Metode Numerik 2026", { x: M, y: 6.6, w: 6, h: 0.35, fontSize: 12, color: C.text2 });
  s.addShape(pres.shapes.RECTANGLE, { x: 10.55, y: 1.6, w: 2.2, h: 2.2, fill: { color: C.accent1 }, line: { color: C.accent1, width: 0 }, objectName: "blok-sdg" });
  T(s, "7", { x: 10.75, y: 1.7, w: 1.8, h: 1.1, fontFace: THEME.headFontFace, fontSize: 66, bold: true, color: C.background1 });
  T(s, "ENERGI BERSIH DAN TERJANGKAU", { x: 10.75, y: 2.85, w: 1.85, h: 0.8, fontFace: THEME.headFontFace, fontSize: 12, bold: true, color: C.background1 });
  s.addNotes("Pembukaan: perkenalkan kelompok dan topik. Proyek ini memakai metode numerik dari Pertemuan 1-9 untuk menganalisis potensi PLTS atap rumah tangga di Jakarta, yang berkaitan dengan SDG 7.");

  // =============== 2. LATAR BELAKANG ===============
  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Pendahuluan" });
  s.addText("Latar Belakang", { placeholder: "title" });
  T(s, bullets([
    "SDG 7 menargetkan energi yang terjangkau, andal, dan berkelanjutan untuk semua orang. Target 7.2 meminta porsi energi terbarukan dinaikkan.",
    "Indonesia menargetkan bauran Energi Baru Terbarukan 23% pada 2025 (KEN, PP 79/2014), sementara listrik di Jawa masih didominasi batu bara.",
    "PLTS atap bisa dipasang sendiri oleh rumah tangga. Masalahnya, calon pengguna belum tahu berapa energi yang dihasilkan dan kapan energi itu tersedia.",
    "Data radiasi matahari berupa titik pengukuran per jam tanpa rumus fungsi, sehingga turunan, akar, dan integralnya perlu dihitung secara numerik.",
  ]), { x: M, y: 1.45, w: 7.2, h: 5.0, fontSize: 16, paraSpaceAfter: 12 });
  T(s, "Fakta singkat", { x: RX, y: 1.45, w: RW, h: 0.4, fontSize: 15, bold: true });
  table(s, [
    [td("Target bauran EBT nasional 2025", { color: HEX.dk2 }), td("23%", { bold: true })],
    [td("Radiasi harian rata-rata Jakarta, Agustus 2025", { color: HEX.dk2 }), td(idn(R.GHI_HARIAN_RATA, 1) + " kWh/m²", { bold: true })],
    [td("Target SDG yang disasar", { color: HEX.dk2 }), td("7.1 dan 7.2", { bold: true })],
  ], { x: RX, y: 1.9, w: RW, colW: [2.75, RW - 2.75], rowH: 0.6 });
  T(s, "Sumber: PP 79/2014; NASA POWER (diolah).", { x: RX, y: 3.85, w: RW, h: 0.3, fontSize: 11, color: C.text2 });
  s.addNotes("Jelaskan kaitan dengan SDG 7, terutama target 7.1 (energi terjangkau) dan 7.2 (porsi energi terbarukan). Indonesia punya potensi surya besar, tetapi pemanfaatannya masih kecil. Masalahnya: data radiasi berupa titik diskrit, jadi butuh metode numerik.");

  // =============== 3. RUMUSAN MASALAH ===============
  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Pendahuluan" });
  s.addText("Rumusan Masalah", { placeholder: "title" });
  const rm = [
    ["Bagaimana memperkirakan data radiasi yang tidak tercatat (logger hanya tiap 2 jam)?", "Interpolasi Lagrange & Newton DD", "6"],
    ["Seberapa cepat daya berubah, dan jam berapa daya mencapai puncak?", "Turunan numerik, Horner, Secant", "3, 4, 7"],
    ["Jam berapa PLTS mampu menanggung seluruh beban rumah?", "Tabulasi, Bisection, Regula Falsi, Newton-Raphson, Secant", "2, 3"],
    ["Berapa energi yang dihasilkan per hari dan per bulan?", "Trapesium & trapesium komposit", "8"],
    ["Berapa kapasitas baterai agar surplus siang bisa dipakai malam?", "PDB orde 1: Euler & Runge-Kutta 4", "9"],
  ];
  table(s, [
    [th("No", { align: "center" }), th("Pertanyaan"), th("Metode numerik"), th("Pertemuan", { align: "center" })],
    ...rm.map((r, i) => [td(String(i + 1), { align: "center", bold: true }), td(r[0]), td(r[1], { color: HEX.dk2 }), td(r[2], { align: "center" })]),
  ], { x: M, y: 1.45, w: CW, colW: [0.6, 5.9, 4.13, 1.5], fontSize: 15, rowH: [0.45, 0.72, 0.72, 0.72, 0.72, 0.72] });
  T(s, "Ketelitian setiap metode diukur dengan galat relatif (Pertemuan 1).", { x: M, y: 6.35, w: CW, h: 0.35, fontSize: 13, color: C.text2 });
  s.addNotes("Setiap pertanyaan dijawab dengan metode yang sudah dipelajari. Galat relatif (Pertemuan 1) dipakai di semua bagian untuk mengukur ketelitian.");

  // =============== 4. DATA ===============
  pres.addSection({ title: "Data dan Metode" });
  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Data dan Metode" });
  s.addText("Data dan Asumsi", { placeholder: "title" });
  await figure(s, "01_profil_daya.png", M, 1.45, 7.6, 5.0);
  table(s, [
    [th("Jenis"), th("Keterangan")],
    [td("Data sekunder", { bold: true }), td("NASA POWER Hourly API, parameter ALLSKY_SFC_SW_DWN (W/m²). Jakarta, 1–31 Agustus 2025, 744 data per jam.")],
    [td("Data dummy", { bold: true }), td("Profil beban rumah 2.200 VA, " + idn(R.E_BEBAN_HARIAN, 2) + " kWh/hari.")],
    [td("Asumsi", { bold: true }), td("PLTS 2 kWp, PR = 0,80, sehingga P(t) = 2 × G(t)/1000 × 0,8 kW. Efisiensi baterai η = 0,95.")],
  ], { x: RX, y: 1.45, w: RW, colW: [1.3, RW - 1.3], fontSize: 12.5, rowH: [0.4, 1.25, 0.75, 1.25] });
  s.addNotes("Data radiasi adalah data sekunder dari NASA POWER (gratis dan terbuka). Beban rumah adalah data dummy. Grafik menunjukkan masalah utamanya: PLTS menghasilkan listrik siang hari, sedangkan beban puncak rumah terjadi malam hari.");

  // =============== 5. ALUR ===============
  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Data dan Metode" });
  s.addText("Alur Pengerjaan", { placeholder: "title" });
  const steps = [
    ["Data", "NASA POWER + asumsi sistem"], ["Interpolasi", "Lagrange & Newton DD"], ["Horner", "Evaluasi P(t) dan P'(t)"],
    ["Turunan", "Beda maju, mundur, pusat"], ["Akar", "Bisection, RF, NR, Secant"], ["Integrasi", "Trapesium komposit"],
    ["PDB", "Euler & RK4"], ["Dampak", "Indikator SDG 7"],
  ];
  const bw = 1.33, bg = (CW - steps.length * bw) / (steps.length - 1);
  steps.forEach(([t, d], i) => {
    const x = M + i * (bw + bg);
    s.addShape(pres.shapes.RECTANGLE, { x, y: 2.1, w: bw, h: 1.75, fill: { color: "FFFFFF" },
      line: { color: "C9D9CE", width: 0.75 }, objectName: "langkah-" + (i + 1) });
    T(s, String(i + 1), { x: x + 0.12, y: 2.2, w: bw - 0.24, h: 0.4, fontSize: 13, bold: true, color: C.accent1 });
    T(s, t, { x: x + 0.12, y: 2.6, w: bw - 0.24, h: 0.4, fontSize: 15, bold: true });
    T(s, d, { x: x + 0.12, y: 3.0, w: bw - 0.24, h: 0.8, fontSize: 12, color: C.text2 });
    if (i < steps.length - 1) T(s, "›", { x: x + bw, y: 2.65, w: bg, h: 0.6, fontSize: 22, color: "9CA3AF", align: "center", valign: "middle" });
  });
  T(s, bullets([
    "Hasil setiap tahap dipakai tahap berikutnya: polinom interpolasi dievaluasi dengan Horner, lalu dipakai untuk turunan dan pencarian akar.",
    "Semua metode ditulis sendiri dalam Python dari pseudocode materi praktikum. Library hanya untuk membaca data (pandas), array (numpy), dan grafik (matplotlib).",
  ]), { x: M, y: 4.5, w: CW, h: 1.8, fontSize: 15, paraSpaceAfter: 10 });
  s.addNotes("Hasil setiap tahap menjadi masukan tahap berikutnya: polinom hasil interpolasi dievaluasi dengan Horner, dipakai untuk turunan dan pencarian akar, lalu energi dihitung dengan trapesium dan baterai disimulasikan dengan PDB.");

  // =============== 6. RUMUS & PARAMETER ===============
  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Data dan Metode" });
  s.addText("Rumus Inti dan Parameter", { placeholder: "title" });
  const metode = [
    ["Interpolasi Lagrange & Newton DD (P6)", "Pₙ(s) = Σ yᵢ·Lᵢ(s)\nPₙ(s) = a₀ + a₁(s−s₀) + a₂(s−s₀)(s−s₁) + …", "7 titik (06–18, tiap 2 jam), orde 6, s = t − 12", "Data diskrit; polinom melewati semua titik data"],
    ["Horner (P4)", "bₖ = cₖ + bₖ₊₁·s, P(s) = b₀\ncₖ' = bₖ + cₖ₊₁'·s, P'(s) = c₁'", "Polinom derajat 6", "Menghitung P(t) dan P'(t) sekaligus untuk Newton-Raphson"],
    ["Turunan numerik (P7)", "f' ≈ (fᵢ₊₁ − fᵢ₋₁) / 2h\nf'' ≈ (fᵢ₊₁ − 2fᵢ + fᵢ₋₁) / h²", "h = 1 jam; beda maju, mundur, pusat", "Laju perubahan daya dari data tanpa rumus fungsi"],
    ["Akar: Tabulasi, Bisection, Regula Falsi, NR, Secant (P2–P3)", "f(t) = P(t) − L = 0\nc = (a+b)/2;  tᵢ₊₁ = tᵢ − f(tᵢ)/f'(tᵢ)", "L = " + idn(R.L_SIANG, 2) + " kW, Δx = 1 jam, ε = 10⁻⁶, maks. 100 iterasi", "Mencari jam P(t) = L dan membandingkan kecepatan konvergensi"],
    ["Trapesium komposit (P8)", "E ≈ h/2 · [f₀ + 2Σfᵢ + fₙ]", "n = 1, 2, 3, 4, 6, 12 (06–18); n = 23 per hari", "Energi = luas daerah di bawah kurva daya"],
    ["PDB orde 1: Euler & RK4 (P9)", "dE/dt = η(P − L) atau (P − L)/η\nEᵢ₊₁ = Eᵢ + h/6·(k₁ + 2k₂ + 2k₃ + k₄)", "h = 1; 0,5; 0,25 jam; acuan RK4 h = 0,01", "Mensimulasikan isi baterai dari waktu ke waktu"],
  ];
  table(s, [
    [th("Metode (Pertemuan)"), th("Rumus inti"), th("Parameter"), th("Alasan pemilihan")],
    ...metode.map(r => [td(r[0], { bold: true }), td(r[1]), td(r[2]), td(r[3], { color: HEX.dk2 })]),
  ], { x: M, y: 1.4, w: CW, colW: [2.85, 3.85, 2.95, 2.483], fontSize: 12, rowH: [0.38, 0.66, 0.66, 0.66, 0.66, 0.5, 0.66] });
  T(s, "Galat relatif (P1): Eₐ = |(nilai acuan − hampiran) / nilai acuan| × 100%", { x: M, y: 6.45, w: CW, h: 0.35, fontSize: 13, color: C.text2 });
  s.addNotes("Toleransi akar 10^-6 dengan maksimal 100 iterasi; turunan memakai h = 1 jam; trapesium diuji untuk beberapa jumlah pias n; PDB diuji untuk beberapa ukuran langkah h, dengan acuan RK4 h = 0,01. Variabel waktu digeser menjadi s = t - 12 agar perhitungan polinom lebih stabil.");

  // =============== 7. INTERPOLASI ===============
  pres.addSection({ title: "Hasil" });
  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Hasil" });
  s.addText("Hasil: Interpolasi", { placeholder: "title" });
  await figure(s, "02_interpolasi.png", M, 1.45, 7.6, 5.0);
  T(s, "Data logger tiap 2 jam (7 titik) dipakai untuk memperkirakan daya di jam ganjil, lalu dibandingkan dengan data asli NASA.",
    { x: RX, y: 1.45, w: RW, h: 1.1, fontSize: 14 });
  table(s, [
    [th("Metode"), th("Galat 09–15", { align: "center" }), th("Galat absolut", { align: "center" })],
    [td("Linear"), td(idn(R.GALAT_INTERP_LINEAR, 2) + "%", { align: "center" }), td(idn(R.MAE_LINEAR, 3) + " kW", { align: "center" })],
    [td("Orde 6", { bold: true }), td(idn(R.GALAT_INTERP_ORDE6, 2) + "%", { align: "center", bold: true }), td(idn(R.MAE_ORDE6, 3) + " kW", { align: "center", bold: true })],
  ], { x: RX, y: 2.65, w: RW, colW: [1.2, 1.5, RW - 2.7], rowH: 0.42 });
  T(s, bullets([
    "Lagrange dan Newton DD menghasilkan polinom yang sama.",
    "Galat relatif di 17:00 besar karena daya aslinya hampir nol (pembaginya kecil), jadi jam tersebut tidak dipakai untuk membandingkan.",
  ]), { x: RX, y: 4.2, w: RW, h: 2.2, fontSize: 13, paraSpaceAfter: 8 });
  s.addNotes("Polinom orde 6 lebih teliti dari interpolasi linear karena mengikuti lengkung kurva matahari. Di ujung (07:00 dan 15:00) polinom sedikit meleset karena osilasi polinom derajat tinggi.");

  // =============== 8. TURUNAN ===============
  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Hasil" });
  s.addText("Hasil: Turunan Numerik", { placeholder: "title" });
  await figure(s, "03_turunan.png", M, 1.45, 7.6, 3.95);
  table(s, [
    [th("Beda maju"), th("Beda mundur"), th("Beda pusat")],
    [td("f'(x) ≈ (fᵢ₊₁ − fᵢ) / h"), td("f'(x) ≈ (fᵢ − fᵢ₋₁) / h"), td("f'(x) ≈ (fᵢ₊₁ − fᵢ₋₁) / 2h")],
  ], { x: M, y: 5.6, w: 7.6, colW: [2.53, 2.53, 2.54], rowH: 0.4, fontSize: 12.5 });
  table(s, [
    [th("Hasil"), th("Nilai")],
    [td("Kenaikan tercepat (beda pusat)"), td("+" + idn(R.LAJU_NAIK, 2) + " kW/jam, ±07:00", { bold: true })],
    [td("Penurunan tercepat"), td("−" + idn(Math.abs(R.LAJU_TURUN), 2) + " kW/jam, ±16:00", { bold: true })],
    [td("Jam puncak, akar P'(t) = 0 (Secant)"), td(R.JAM_PUNCAK + " (" + idn(R.P_PUNCAK, 2) + " kW)", { bold: true })],
  ], { x: RX, y: 1.45, w: RW, colW: [2.25, RW - 2.25], rowH: [0.4, 0.6, 0.6, 0.6], fontSize: 13 });
  T(s, "Turunan pusat berganti tanda antara pukul 11 dan 12. Waktu tepatnya dicari dengan Secant pada P'(t), dengan P'(t) dihitung memakai skema Horner. Turunan kedua di sekitar puncak bernilai negatif, sehingga titik itu adalah maksimum.",
    { x: RX, y: 4.0, w: RW, h: 2.4, fontSize: 13 });
  s.addNotes("Turunan dihitung dari data per jam dengan h = 1. Laju perubahan daya penting bagi kestabilan jaringan PLN.");

  // =============== 9. AKAR ===============
  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Hasil" });
  s.addText("Hasil: Akar Persamaan", { placeholder: "title" });
  await figure(s, "05_akar.png", M, 1.45, 7.6, 5.0);
  T(s, [{ text: "f(t) = P(t) − L = 0", options: { bold: true, breakLine: true, fontSize: 17 } },
        { text: "L = rata-rata beban siang (07–17) = " + idn(R.L_SIANG, 2) + " kW", options: { fontSize: 13, color: HEX.dk2 } }],
    { x: RX, y: 1.45, w: RW, h: 0.8 });
  table(s, [
    [th("Hasil"), th("Nilai")],
    [td("Akar pagi"), td("t = " + R.T_MULAI, { bold: true })],
    [td("Akar sore"), td("t = " + R.T_SELESAI, { bold: true })],
    [td("PLTS menanggung seluruh beban"), td("±" + idn(R.DURASI_MANDIRI, 1) + " jam per hari", { bold: true })],
  ], { x: RX, y: 2.4, w: RW, colW: [2.25, RW - 2.25], rowH: 0.45 });
  T(s, bullets([
    "Tabulasi (Δx = 1 jam) menemukan selang [06, 07] dan [15, 16].",
    "Akar dihaluskan sampai ε = 10⁻⁶ dengan Bisection, Regula Falsi, Newton-Raphson, dan Secant. Hasil keempatnya sama.",
  ]), { x: RX, y: 4.45, w: RW, h: 2.0, fontSize: 13, paraSpaceAfter: 8 });
  s.addNotes("Rentang 06:58 sampai 15:37 adalah waktu terbaik menyalakan alat listrik berat karena seluruh bebannya bisa ditanggung PLTS.");

  // =============== 10. KONVERGENSI ===============
  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Hasil" });
  s.addText("Hasil: Perbandingan Metode Pencarian Akar", { placeholder: "title" });
  await figure(s, "04_konvergensi.png", M, 1.45, 7.6, 5.0);
  const it = R.iterasi;
  table(s, [
    [th("Metode"), th("Jenis"), th("Pagi", { align: "center" }), th("Sore", { align: "center" })],
    ...[["Bisection", "Tertutup"], ["Regula Falsi", "Tertutup"], ["Newton-Raphson", "Terbuka"], ["Secant", "Terbuka"]]
      .map(([m, j]) => [td(m), td(j, { color: HEX.dk2 }), td(String(it[m][0]), { align: "center", bold: true }), td(String(it[m][1]), { align: "center", bold: true })]),
  ], { x: RX, y: 1.45, w: RW, colW: [1.6, 1.05, 0.7, RW - 3.35], rowH: 0.42 });
  T(s, "Jumlah iterasi sampai ε = 10⁻⁶.", { x: RX, y: 3.6, w: RW, h: 0.3, fontSize: 11, color: C.text2 });
  T(s, "Bisection paling lambat karena selalu membagi selang di tengah, tetapi pasti konvergen. Newton-Raphson dan Secant memanfaatkan kemiringan kurva sehingga cukup 2–3 iterasi.",
    { x: RX, y: 4.05, w: RW, h: 2.3, fontSize: 13 });
  s.addNotes("Keempat metode memberi akar yang sama sampai 6 angka desimal. Bedanya hanya kecepatan: metode tertutup lebih aman, metode terbuka lebih cepat.");

  // =============== 11. TRAPESIUM ===============
  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Hasil" });
  s.addText("Hasil: Integrasi Trapesium", { placeholder: "title" });
  await figure(s, "06_trapesium.png", M, 1.35, CW, 3.75);
  const tr = R.trapesium;
  table(s, [
    [th("n (pias)"), ...tr.map(r => th(String(r["n (pias)"]), { align: "center" }))],
    [td("Energi 06–18 (kWh)", { bold: true }), ...tr.map(r => td(idn(r["Energi (kWh)"], 3), { align: "center" }))],
    [td("Galat relatif (%)", { bold: true }), ...tr.map((r, i) => td(i === tr.length - 1 ? "acuan" : idn(r["Galat relatif (%)"], 2), { align: "center" }))],
  ], { x: M, y: 5.3, w: CW, colW: [2.53, 1.6, 1.6, 1.6, 1.6, 1.6, 1.6], rowH: 0.36 });
  s.addNotes("Energi adalah luas di bawah kurva daya. Dengan satu trapesium dari jam 6 ke 18, luasnya hampir nol karena kedua ujung bernilai hampir nol, sehingga galatnya 96%. Dengan n = 4 ke atas galatnya sudah di bawah 1%. Acuannya adalah n = 12 (data per jam).");

  // =============== 12. ENERGI BULANAN ===============
  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Hasil" });
  s.addText("Hasil: Energi Harian Selama Agustus 2025", { placeholder: "title" });
  await figure(s, "07_energi_bulanan.png", M, 1.45, 7.6, 5.0);
  table(s, [
    [th("Besaran"), th("Nilai")],
    [td("Rata-rata per hari"), td(idn(R.E_RATA, 2) + " kWh", { bold: true })],
    [td("Terendah / tertinggi"), td(idn(R.E_MIN, 2) + " / " + idn(R.E_MAKS, 2) + " kWh")],
    [td("Total sebulan"), td(idn(R.E_BULAN, 1) + " kWh", { bold: true })],
    [td("Kebutuhan rumah sebulan"), td(idn(R.E_BEBAN_BULAN, 1) + " kWh")],
    [td("Kebutuhan yang terpenuhi"), td(idn(R.PERSEN_TERCUKUPI, 1) + "%", { bold: true })],
  ], { x: RX, y: 1.45, w: RW, colW: [2.25, RW - 2.25], rowH: 0.45 });
  T(s, "Energi tiap hari dihitung dengan trapesium komposit (n = 23, h = 1 jam). Hari berawan seperti 12 Agustus hanya menghasilkan sekitar 3,5 kWh.",
    { x: RX, y: 4.4, w: RW, h: 2.0, fontSize: 13 });
  s.addNotes("Produksi rata-rata 7,35 kWh per hari cukup untuk sekitar 70% kebutuhan rumah 2.200 VA.");

  // =============== 13. SURPLUS & BATERAI ===============
  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Hasil" });
  s.addText("Hasil: Surplus Siang dan Simulasi Baterai (PDB)", { placeholder: "title" });
  const half = (CW - 0.4) / 2;
  await figure(s, "08_surplus_defisit.png", M, 1.35, half, 3.6);
  await figure(s, "09_baterai.png", M + half + 0.4, 1.35, half, 3.6);
  const pdb = R.pdb;
  const e1 = pdb.find(r => r.Metode === "Euler" && r["h (jam)"] === 1), k1 = pdb.find(r => r.Metode === "RK4" && r["h (jam)"] === 1);
  table(s, [
    [th("Surplus siang"), th("Defisit malam"), th("Kapasitas baterai (puncak E)"), th("Galat E maks, h = 1 jam")],
    [td(idn(R.E_SURPLUS, 2) + " kWh", { bold: true }), td(idn(R.E_DEFISIT, 2) + " kWh", { bold: true }),
     td("±" + idn(R.KAPASITAS_BATERAI, 2) + " kWh", { bold: true }), td("Euler " + idn(e1["Galat E maks (%)"], 2) + "%, RK4 " + idn(k1["Galat E maks (%)"], 2) + "%", { bold: true })],
  ], { x: M, y: 5.3, w: CW, colW: [2.8, 2.8, 3.2, CW - 8.8], rowH: 0.42, fontSize: 14 });
  T(s, "Model: dE/dt = η(P − L) saat mengisi dan (P − L)/η saat mengosongkan, η = 0,95, E(06:00) = 0.", { x: M, y: 6.3, w: CW, h: 0.35, fontSize: 12, color: C.text2 });
  s.addNotes("Puncak energi kumulatif sekitar 4 kWh, jadi baterai 4 kWh cukup untuk menyimpan seluruh surplus. Dengan langkah yang sama, RK4 sepuluh kali lebih teliti daripada Euler.");

  // =============== 14. EVALUASI GALAT ===============
  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Hasil" });
  s.addText("Evaluasi Galat dan Perbandingan Akurasi", { placeholder: "title" });
  const eu = [1, 0.5, 0.25].map(h => pdb.find(r => r.Metode === "Euler" && r["h (jam)"] === h));
  const rk = [1, 0.5].map(h => pdb.find(r => r.Metode === "RK4" && r["h (jam)"] === h));
  const hLbl = ["1", "0,5", "0,25"];
  const ev = [
    ["Interpolasi (P6)", "Linear vs polinom orde 6, jam 09–15", "Linear " + idn(R.GALAT_INTERP_LINEAR, 2) + "%;  orde 6 " + idn(R.GALAT_INTERP_ORDE6, 2) + "%", "Polinom orde tinggi mengikuti lengkung kurva"],
    ["Akar persamaan (P2–P3)", "Iterasi sampai ε = 10⁻⁶ (pagi/sore)",
      "Bisection " + it.Bisection.join("/") + ";  RF " + it["Regula Falsi"].join("/") + ";  NR " + it["Newton-Raphson"].join("/") + ";  Secant " + it.Secant.join("/"),
      "Metode terbuka paling cepat; akar keempatnya sama"],
    ["Trapesium (P8)", "Galat terhadap n = 12",
      tr.slice(0, 5).map(r => "n=" + r["n (pias)"] + ": " + idn(r["Galat relatif (%)"], r["Galat relatif (%)"] < 1 ? 2 : 1) + "%").join(";  "),
      "Galat di bawah 1% mulai n = 4"],
    ["PDB Euler (P9)", "Galat E maks terhadap RK4 h = 0,01", eu.map((r, i) => "h=" + hLbl[i] + ": " + idn(r["Galat E maks (%)"], 2) + "%").join(";  "),
      "Galat turun sekitar setengahnya saat h dibagi dua (orde 1)"],
    ["PDB RK4 (P9)", "Galat E maks terhadap RK4 h = 0,01", rk.map((r, i) => "h=" + hLbl[i] + ": " + idn(r["Galat E maks (%)"], 2) + "%").join(";  "),
      "Pada h = 1 jam sekitar 10 kali lebih teliti dari Euler"],
  ];
  table(s, [
    [th("Bagian"), th("Yang dibandingkan"), th("Hasil"), th("Kesimpulan")],
    ...ev.map(r => [td(r[0], { bold: true }), td(r[1], { color: HEX.dk2 }), td(r[2]), td(r[3])]),
  ], { x: M, y: 1.4, w: CW, colW: [2.3, 2.85, 4.33, 2.653], rowH: [0.4, 0.66, 0.66, 0.66, 0.66, 0.66] });
  T(s, "Secara umum, langkah h yang lebih kecil atau pias n yang lebih banyak menurunkan galat. Metode berorde lebih tinggi (polinom orde 6, RK4) dan metode terbuka (NR, Secant) mencapai ketelitian yang sama dengan perhitungan lebih sedikit.",
    { x: M, y: 5.6, w: CW, h: 0.9, fontSize: 14 });
  s.addNotes("Galat interpolasi dihitung terhadap data asli NASA, galat trapesium terhadap n = 12, dan galat PDB terhadap RK4 dengan langkah sangat kecil.");

  // =============== 15. DAMPAK ===============
  pres.addSection({ title: "Dampak dan Kesimpulan" });
  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Dampak dan Kesimpulan" });
  s.addText("Dampak terhadap SDG 7", { placeholder: "title" });
  const imp = [
    [idn(R.PERSEN_TERCUKUPI, 0) + "%", "kebutuhan listrik satu rumah dipenuhi energi surya", "Target 7.2"],
    [idn(R.CO2_TAHUN / 1000, 1) + " ton", "CO₂ per rumah per tahun tidak diemisikan", "Target 7.2"],
    ["Rp" + idn(R.HEMAT_DENGAN_BATERAI / 1e6, 1) + " jt", "hemat tagihan per tahun dengan baterai (Rp" + idn(R.HEMAT_TANPA_BATERAI / 1e6, 1) + " jt tanpa baterai)", "Target 7.1"],
    [idn(R.CO2_100RB_TON / 1000, 0) + " ribu ton", "CO₂ per tahun dihindari jika 100.000 rumah di Jakarta memasang", "Target 7.2"],
  ];
  const cw = CW / 4;
  imp.forEach(([big, lab, tg], i) => {
    const x = M + i * cw;
    if (i > 0) s.addShape(pres.shapes.LINE, { x, y: 1.7, w: 0, h: 3.0, line: { color: "C9D9CE", width: 0.75 }, objectName: "pemisah" });
    const px = i === 0 ? x : x + 0.3;
    T(s, tg, { x: px, y: 1.7, w: cw - 0.5, h: 0.35, fontSize: 12, bold: true, color: C.text2 });
    T(s, big, { x: px, y: 2.1, w: cw - 0.4, h: 0.9, fontFace: THEME.headFontFace, fontSize: 32, bold: true, valign: "bottom" });
    T(s, lab, { x: px, y: 3.15, w: cw - 0.5, h: 1.4, fontSize: 15, color: C.text2 });
  });
  T(s, bullets([
    "Target 7.2: listrik surya menggantikan sebagian listrik batu bara, sehingga porsi energi terbarukan naik dan emisi turun.",
    "Target 7.1: tagihan listrik berkurang, sehingga energi lebih terjangkau bagi rumah tangga.",
  ]), { x: M, y: 5.0, w: CW, h: 1.1, fontSize: 15, paraSpaceAfter: 6 });
  T(s, "Asumsi: faktor emisi jaringan Jawa-Bali 0,87 kg CO₂/kWh, tarif R-1 Rp1.444,70/kWh, produksi Agustus dianggap mewakili satu tahun.",
    { x: M, y: 6.3, w: CW, h: 0.35, fontSize: 11, color: C.text2 });
  s.addNotes("Hasil numerik diterjemahkan menjadi indikator SDG. Skala 100.000 rumah menunjukkan potensi jika didorong lewat kebijakan.");

  // =============== 16. KESIMPULAN ===============
  s = pres.addSlide({ masterName: "KONTEN", sectionTitle: "Dampak dan Kesimpulan" });
  s.addText("Kesimpulan dan Rekomendasi", { placeholder: "title" });
  const ks = [
    "Interpolasi orde 6 memperkirakan data hilang dengan galat " + idn(R.GALAT_INTERP_ORDE6, 1) + "% (linear " + idn(R.GALAT_INTERP_LINEAR, 1) + "%), sehingga logger murah tetap layak dipakai.",
    "Daya puncak " + idn(R.P_PUNCAK, 2) + " kW terjadi pukul " + R.JAM_PUNCAK + ". PLTS menanggung seluruh beban pukul " + R.T_MULAI + "–" + R.T_SELESAI + ".",
    "PLTS 2 kWp menghasilkan rata-rata " + idn(R.E_RATA, 2) + " kWh/hari, memenuhi " + idn(R.PERSEN_TERCUKUPI, 0) + "% kebutuhan rumah.",
    "Baterai sekitar " + idn(R.KAPASITAS_BATERAI, 1) + " kWh cukup untuk menampung surplus siang. RK4 jauh lebih teliti dari Euler.",
  ];
  T(s, "Kesimpulan", { x: M, y: 1.45, w: 6.9, h: 0.4, fontSize: 17, bold: true });
  T(s, ks.map((t, i) => ({ text: t, options: { bullet: { type: "number" }, breakLine: i < ks.length - 1 } })),
    { x: M, y: 1.95, w: 6.9, h: 3.6, fontSize: 15, paraSpaceAfter: 10 });
  T(s, "Rekomendasi", { x: 7.95, y: 1.45, w: 4.78, h: 0.4, fontSize: 17, bold: true });
  T(s, bullets([
    "Jalankan mesin cuci, pompa air, dan setrika pukul " + R.T_MULAI + "–" + R.T_SELESAI + ".",
    "Tambahkan baterai kecil (sekitar 4 kWh) agar surplus siang terpakai malam hari.",
    "Pemerintah dapat memberi insentif PLTS atap untuk mempercepat target EBT.",
  ]), { x: 7.95, y: 1.95, w: 4.78, h: 3.6, fontSize: 15, paraSpaceAfter: 10 });
  T(s, [{ text: "Keterbatasan: ", options: { bold: true } }, { text: "data hanya satu bulan (musim kemarau), profil beban dummy, dan model baterai belum memperhitungkan batas kapasitas serta umur baterai." }],
    { x: M, y: 5.75, w: CW, h: 0.7, fontSize: 12, color: C.text2 });
  s.addNotes("Tutup dengan jawaban untuk kelima rumusan masalah dan rekomendasi praktis.");

  // =============== 17. PENUTUP ===============
  s = pres.addSlide({ masterName: "JUDUL", sectionTitle: "Dampak dan Kesimpulan" });
  s.addText("Terima kasih", { placeholder: "title" });
  s.addText("Pertanyaan & diskusi", { placeholder: "body" });
  T(s, [
    { text: "Referensi", options: { bold: true, color: HEX.dk1, breakLine: true } },
    { text: "NASA Langley Research Center. POWER Project Hourly API. power.larc.nasa.gov", options: { bullet: true, breakLine: true } },
    { text: "United Nations. Goal 7: Affordable and Clean Energy. sdgs.un.org/goals/goal7", options: { bullet: true, breakLine: true } },
    { text: "Peraturan Pemerintah No. 79 Tahun 2014 tentang Kebijakan Energi Nasional", options: { bullet: true, breakLine: true } },
    { text: "Materi Praktikum Metode Numerik 2026, Pertemuan 1–9", options: { bullet: true } },
  ], { x: M, y: 5.0, w: 12, h: 1.9, fontSize: 13, color: C.text2, paraSpaceAfter: 4 });

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
})().catch(e => { console.error(e); process.exit(1); });
