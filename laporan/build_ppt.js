// Membangun PPT presentasi UAS dari model/metrics.json dan figures/.
// Jalankan: node laporan/build_ppt.js  (butuh pptxgenjs)
const path = require("path");
const fs = require("fs");
const pptxgen = require(process.env.PPTXGENJS || "pptxgenjs");

const ROOT = path.resolve(__dirname, "..");
const FIG = (f) => path.join(ROOT, "figures", f);
const M = JSON.parse(fs.readFileSync(path.join(ROOT, "model", "metrics.json"), "utf8"));
const R = Object.fromEntries(M.results.map((r) => [r.Model, r]));
const BASE = R["Random Forest (default)"], TUNED = R["Random Forest (tuned 1-SE)"], BESTCV = R["Random Forest (skor CV tertinggi)"];
const id = (x, d = 3) => x.toFixed(d).replace(".", ",");
const pc = (x, d = 1) => (x * 100).toFixed(d).replace(".", ",") + "%";

const THEME = {
  name: "PCR Obesitas",
  headFontFace: "Cambria",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "1F2933", lt1: "FFFFFF", dk2: "00485E", lt2: "EEF3F5",
    accent1: "00485E", accent2: "E8212E", accent3: "4F8A9B", accent4: "F2A541",
    accent5: "9CB8C2", accent6: "6B7B83", hlink: "0B6E8A", folHlink: "4F8A9B",
  },
};
const HEX = THEME.colors;

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9"; // 10 x 5.625 in
pres.author = "Owen Braintly Taniel";
pres.title = "Klasifikasi Tingkat Obesitas - UAS Machine Learning";
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
const C = pres.SchemeColor;

// ------------------------------------------------------------------ layouts
pres.defineSlideMaster({
  title: "DARK",
  background: { color: C.text2 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 1.55, w: 8.8, h: 1.5, fontSize: 32, bold: true, color: C.background1, align: "left", valign: "bottom", margin: 0 }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.6, y: 3.2, w: 8.8, h: 1.2, fontSize: 16, color: C.accent5, valign: "top", margin: 0 }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: C.background1 },
  margin: [0.5, 0.5, 0.5, 0.5],
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.5, y: 0.3, w: 9, h: 0.7, fontSize: 24, bold: true, color: C.text2, align: "left", valign: "middle", margin: 0 }, text: "" } },
    { text: { text: "UAS Machine Learning  ·  Klasifikasi Tingkat Obesitas", options: { x: 0.5, y: 5.2, w: 6, h: 0.25, fontSize: 9, color: C.accent6, margin: 0 } } },
  ],
  slideNumber: { x: 9.0, y: 5.2, w: 0.5, h: 0.25, fontSize: 9, color: C.accent6, align: "right", margin: 0 },
});

// ------------------------------------------------------------------ helpers
let section = "";
function slide(layout, title, notes) {
  const s = pres.addSlide({ masterName: layout, sectionTitle: section });
  if (title) s.addText(title, { placeholder: "title" });
  if (notes) s.addNotes(notes);
  return s;
}
function sec(t) { section = t; pres.addSection({ title: t }); }
function text(s, t, o) { s.addText(t, Object.assign({ isTextBox: true, fontSize: 15, color: C.text1, valign: "top", margin: 0 }, o)); }
function card(s, x, y, w, h, fill) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: fill || C.background2 }, line: { color: fill || C.background2 } });
}
function badge(s, x, y, label, color) {
  s.addShape(pres.shapes.OVAL, { x, y, w: 0.42, h: 0.42, fill: { color: color || C.accent1 }, line: { color: color || C.accent1 } });
  s.addText(String(label), { isTextBox: true, x, y, w: 0.42, h: 0.42, fontSize: 14, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0 });
}
function stat(s, x, y, w, big, small, color, size) {
  text(s, big, { x, y, w, h: 0.75, fontSize: size || 36, bold: true, color: color || C.accent1, fontFace: "Cambria" });
  text(s, small, { x, y: y + 0.78, w, h: 0.6, fontSize: 13, color: C.accent6 });
}
const axis = () => ({
  catAxisLabelColor: "4B5563", valAxisLabelColor: "4B5563", catAxisLabelFontSize: 11, valAxisLabelFontSize: 10,
  catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt", dataLabelFontFace: "+mn-lt", legendFontFace: "+mn-lt",
  valGridLine: { color: "E5E7EB", size: 0.5 }, catGridLine: { style: "none" }, dataLabelFontSize: 10, dataLabelColor: "1F2933",
});

// ============================================================== 1. JUDUL
sec("Pembuka");
{
  const s = pres.addSlide({ masterName: "DARK", sectionTitle: section });
  card(s, 0.6, 0.5, 4.1, 0.75, C.background1);
  s.addImage({ path: FIG("logo_pcr.png"), x: 0.75, y: 0.62, w: 3.8, h: 0.47, altText: "Logo Politeknik Caltex Riau" });
  s.addText("Klasifikasi Tingkat Obesitas dari Kebiasaan Hidup dengan Random Forest", { placeholder: "title" });
  s.addText([
    { text: "Hyperparameter tuning (GridSearchCV + aturan 1-SE) dan deployment Streamlit", options: { breakLine: true } },
    { text: "Owen Braintly Taniel  ·  NIM 2455301150  ·  Project UAS Machine Learning", options: { color: C.background1, fontSize: 14 } },
  ], { placeholder: "body" });
  s.addNotes("Assalamualaikum / selamat pagi. Saya Owen Braintly Taniel, NIM 2455301150. Pada video ini saya mempresentasikan project UAS Machine Learning: klasifikasi tingkat obesitas dari kebiasaan hidup menggunakan Random Forest, melanjutkan hasil UTS dengan hyperparameter tuning, lalu menerapkannya ke aplikasi Streamlit.");
}

// ============================================================== 2. LATAR BELAKANG
{
  const s = slide("CONTENT", "Obesitas bisa dicegah, kebiasaannya jarang diukur",
    "Menurut WHO, tahun 2022 ada sekitar 890 juta orang dewasa dengan obesitas. Di Indonesia, Riskesdas 2018 mencatat 21,8 persen penduduk dewasa obesitas. Biasanya tingkat obesitas diukur dengan BMI, tetapi BMI tidak menjelaskan kebiasaan apa yang menjadi penyebabnya. Pertanyaan project ini: bisakah tingkat obesitas diperkirakan hanya dari kebiasaan makan dan aktivitas, tanpa menimbang berat badan?");
  card(s, 0.5, 1.3, 2.75, 2.1); stat(s, 0.75, 1.5, 2.3, "890 juta", "orang dewasa obesitas di dunia (WHO, 2022)");
  card(s, 3.5, 1.3, 2.75, 2.1); stat(s, 3.75, 1.5, 2.3, "21,8%", "penduduk dewasa Indonesia obesitas (Riskesdas 2018)");
  card(s, 6.5, 1.3, 3.0, 2.1, C.accent1);
  text(s, "Pertanyaan project", { x: 6.75, y: 1.5, w: 2.5, h: 0.35, fontSize: 13, bold: true, color: C.accent5 });
  text(s, "Bisakah tingkat obesitas diprediksi hanya dari kebiasaan hidup, tanpa berat dan tinggi badan?", { x: 6.75, y: 1.9, w: 2.55, h: 1.4, fontSize: 15, color: C.background1, italic: true });
  text(s, [
    { text: "BMI hanya menggambarkan kondisi saat ini. ", options: { bold: true } },
    { text: "Pola makan, ngemil, aktivitas fisik, dan waktu di depan gawai adalah faktor yang bisa diubah lebih awal, jadi layak dipelajari polanya dengan machine learning." },
  ], { x: 0.5, y: 3.75, w: 9, h: 1.0, fontSize: 15 });
}

// ============================================================== 3. DATASET
sec("Data");
{
  const s = slide("CONTENT", "Dataset: 2.111 responden, 7 tingkat berat badan",
    "Dataset berasal dari UCI Machine Learning Repository, berisi 2.111 responden dari Meksiko, Peru, dan Kolombia. Ada 16 atribut kebiasaan makan, aktivitas, dan data diri, dengan label tujuh tingkat dari berat badan kurang sampai obesitas tipe tiga. Hal penting: 77 persen datanya dibuat sintetis dengan SMOTE, makanya distribusi kelasnya hampir seimbang seperti grafik di kanan.");
  const rows = [["2.111", "baris data (2.087 setelah cleaning)"], ["16", "atribut kebiasaan makan, aktivitas, data diri"], ["7", "kelas target, dari BB kurang s.d. Obesitas III"], ["77%", "data dibuat sintetis dengan SMOTE"]];
  rows.forEach(([b, t], i) => {
    text(s, b, { x: 0.5, y: 1.25 + i * 0.95, w: 1.35, h: 0.6, fontSize: 28, bold: true, fontFace: "Cambria", color: i === 3 ? C.accent2 : C.accent1, valign: "middle" });
    text(s, t, { x: 1.9, y: 1.25 + i * 0.95, w: 2.3, h: 0.6, fontSize: 13, color: C.text1, valign: "middle" });
  });
  s.addChart(pres.charts.BAR, [{ name: "Jumlah", labels: ["BB Kurang", "Normal", "Overweight I", "Overweight II", "Obesitas I", "Obesitas II", "Obesitas III"], values: [267, 282, 276, 290, 351, 297, 324] }],
    Object.assign(axis(), { x: 4.5, y: 1.15, w: 5.0, h: 3.85, barDir: "bar", chartColors: [HEX.accent3], showValue: true, dataLabelPosition: "outEnd", showLegend: false,
      showTitle: true, title: "Distribusi kelas setelah cleaning", titleFontSize: 13, titleColor: "1F2933", titleFontFace: "+mn-lt", catAxisOrientation: "maxMin", valAxisHidden: true, barGapWidthPct: 40 }));
}

// ============================================================== 4. TANTANGAN DATA
{
  const s = slide("CONTENT", "Empat masalah data yang harus ditangani dulu",
    "Sebelum modelling, ada empat temuan. Pertama, jejak data sintetis: jawaban kuesioner yang seharusnya bulat banyak yang desimal. Kedua, 24 baris duplikat. Ketiga, kategori langka seperti konsumsi alkohol 'Always' yang hanya satu baris. Keempat dan paling penting, label dibuat dari BMI, korelasinya 0,988. Kalau berat dan tinggi badan dipakai, model hanya menghitung ulang rumus BMI. Ini disebut target leakage.");
  const items = [
    ["Jejak data sintetis", "Jawaban kuesioner berdesimal (CH2O 61%, FAF 57%) → dibulatkan ke bilangan bulat"],
    ["24 baris duplikat", "Duplikat eksak dihapus → tersisa 2.087 baris"],
    ["Kategori langka", "calc = 'Always' hanya 1 baris → digabung ke 'Frequently'"],
    ["Target leakage dari BMI", "Korelasi BMI vs label 0,988 → berat, tinggi, BMI tidak dipakai"],
  ];
  items.forEach(([h, d], i) => {
    const x = 0.5 + (i % 2) * 4.6, y = 1.25 + Math.floor(i / 2) * 1.85;
    card(s, x, y, 4.4, 1.6, i === 3 ? "FCE8E9" : C.background2);
    badge(s, x + 0.25, y + 0.25, i + 1, i === 3 ? C.accent2 : C.accent1);
    text(s, h, { x: x + 0.85, y: y + 0.25, w: 3.4, h: 0.42, fontSize: 17, bold: true, color: C.text2, valign: "middle" });
    text(s, d, { x: x + 0.85, y: y + 0.75, w: 3.35, h: 0.75, fontSize: 14 });
  });
}

// ============================================================== 5. PERSIAPAN DATA
{
  const s = slide("CONTENT", "Persiapan data: lima langkah menuju 19 fitur",
    "Alurnya lima langkah. Cleaning: pembulatan, hapus duplikat, gabung kategori langka. Encoding: biner jadi 0/1, ordinal jadi 0 sampai 3, transportasi di-one-hot. Data dibagi 80:20 secara stratified. Lalu feature engineering: diet_score yang merangkum pola makan tidak sehat, activity_score, age_group, dan penggabungan transportasi yang jarang. Hasil akhirnya skenario A dengan 19 fitur tanpa berat, tinggi, dan BMI. Semua langkah ini dikumpulkan di satu modul supaya aplikasi memproses input persis sama.");
  const steps = [["Cleaning", "bulatkan, hapus duplikat, gabung kategori langka"], ["Encoding", "biner 0/1, ordinal 0–3, one-hot mtrans"], ["Split 80:20", "stratified, 1.669 latih / 418 uji"], ["Feature eng.", "diet_score, activity_score, age_group"], ["Skenario A", "19 fitur, tanpa berat/tinggi/BMI"]];
  steps.forEach(([h, d], i) => {
    const x = 0.5 + i * 1.85;
    card(s, x, 1.45, 1.65, 2.3, i === 4 ? C.accent1 : C.background2);
    badge(s, x + 0.62, 1.65, i + 1, i === 4 ? C.accent2 : C.accent1);
    text(s, h, { x: x + 0.1, y: 2.2, w: 1.45, h: 0.4, fontSize: 15, bold: true, align: "center", color: i === 4 ? C.background1 : C.text2 });
    text(s, d, { x: x + 0.12, y: 2.65, w: 1.41, h: 1.0, fontSize: 12, align: "center", color: i === 4 ? C.background1 : C.text1 });
  });
  text(s, [{ text: "diet_score", options: { bold: true } }, { text: " = favc + caec/3 + (3 − fcvc)/2  merangkum makanan tinggi kalori, ngemil, dan kurang sayur. Semua langkah disimpan di " }, { text: "obesity_features.py", options: { bold: true } }, { text: " dan dipakai juga oleh aplikasi." }],
    { x: 0.5, y: 4.05, w: 9, h: 0.9, fontSize: 14 });
}

// ============================================================== 6. SKENARIO A vs B
{
  const s = slide("CONTENT", "Dengan BMI akurasi 99%, tapi itu kebocoran",
    "Untuk membuktikan leakage, saya bandingkan dua skenario. Skenario B yang memakai BMI mencapai akurasi 99,3 persen. Kedengarannya bagus, tapi itu karena label memang dihitung dari BMI. Skenario A tanpa berat, tinggi, dan BMI mendapat 77,8 persen. Inilah kemampuan model yang sebenarnya, dan skenario A yang dipakai untuk tuning dan aplikasi.");
  card(s, 0.5, 1.3, 4.3, 3.0, C.background2);
  text(s, "Skenario A (dipakai)", { x: 0.8, y: 1.5, w: 3.8, h: 0.4, fontSize: 17, bold: true, color: C.text2 });
  text(s, "77,8%", { x: 0.8, y: 2.0, w: 3.8, h: 0.9, fontSize: 54, bold: true, fontFace: "Cambria", color: C.accent1 });
  text(s, "akurasi uji Random Forest dengan 19 fitur kebiasaan hidup, tanpa berat, tinggi, dan BMI", { x: 0.8, y: 3.0, w: 3.8, h: 1.0, fontSize: 14 });
  card(s, 5.2, 1.3, 4.3, 3.0, "FCE8E9");
  text(s, "Skenario B (pembanding)", { x: 5.5, y: 1.5, w: 3.8, h: 0.4, fontSize: 17, bold: true, color: C.accent2 });
  text(s, "99,3%", { x: 5.5, y: 2.0, w: 3.8, h: 0.9, fontSize: 54, bold: true, fontFace: "Cambria", color: C.accent2 });
  text(s, "akurasi naik karena BMI ikut dipakai, padahal label dibuat dari BMI (target leakage)", { x: 5.5, y: 3.0, w: 3.8, h: 1.0, fontSize: 14 });
}

// ============================================================== 7. BASELINE UTS
sec("Modelling");
{
  const s = slide("CONTENT", "Hasil UTS: Random Forest terbaik, tapi overfitting",
    "Di UTS saya membandingkan tiga algoritma. Logistic Regression paling lemah, sekitar 58 persen, bahkan di data latih hanya 59 persen, jadi underfitting. Random Forest terbaik dengan akurasi uji 77,8 persen. Masalahnya, akurasi latihnya 98,4 persen. Selisih sekitar 21 poin ini menandakan overfitting: model menghafal data latih. Ini yang ingin saya perbaiki di UAS.");
  const lab = ["Logistic Reg.", "Decision Tree", "Random Forest"];
  const rs = [R["Logistic Regression"], R["Decision Tree"], BASE];
  s.addChart(pres.charts.BAR, [
    { name: "Akurasi latih", labels: lab, values: rs.map((r) => r["Train Acc"]) },
    { name: "Akurasi uji", labels: lab, values: rs.map((r) => r["Test Acc"]) },
  ], Object.assign(axis(), { x: 0.5, y: 1.15, w: 5.6, h: 3.85, barDir: "col", chartColors: [HEX.accent5, HEX.accent1], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0%",
    valAxisMinVal: 0, valAxisMaxVal: 1.1, valAxisLabelFormatCode: "0%", valAxisHidden: true, showLegend: true, legendPos: "t", legendFontSize: 11, barGapWidthPct: 60 }));
  card(s, 6.4, 1.3, 3.1, 3.55, C.background2);
  text(s, "Gap latih – uji", { x: 6.65, y: 1.5, w: 2.6, h: 0.35, fontSize: 14, bold: true, color: C.accent6 });
  text(s, "≈ 21 poin", { x: 6.65, y: 1.9, w: 2.6, h: 0.75, fontSize: 36, bold: true, fontFace: "Cambria", color: C.accent2 });
  text(s, "Random Forest: 98,4% di data latih, 77,8% di data uji. Model menghafal data latih (overfitting).", { x: 6.65, y: 2.75, w: 2.65, h: 1.9, fontSize: 14 });
}

// ============================================================== 8. TUNING SETUP
{
  const s = slide("CONTENT", "Tuning: 96 kombinasi × 5-fold cross-validation",
    "Penyebab overfitting: secara default setiap pohon tumbuh tanpa batas dan daunnya boleh berisi satu data, jadi bisa menghafal. Maka saya tuning empat hyperparameter: jumlah pohon, kedalaman maksimum, minimal data per daun, dan jumlah fitur per split. Totalnya 96 kombinasi. Setiap kombinasi dinilai dengan 5-fold stratified cross-validation, hanya di data latih, jadi data uji tetap bersih untuk penilaian akhir. Metriknya F1 macro.");
  const rows = [
    [{ text: "Hyperparameter", options: { bold: true, color: HEX.lt1, fill: { color: HEX.dk2 } } }, { text: "Nilai yang dicoba", options: { bold: true, color: HEX.lt1, fill: { color: HEX.dk2 } } }, { text: "Efek", options: { bold: true, color: HEX.lt1, fill: { color: HEX.dk2 } } }],
    ["n_estimators", "200, 400", "jumlah pohon"],
    ["max_depth", "6, 8, 10, 12, 15, None", "kedalaman pohon"],
    ["min_samples_leaf", "1, 2, 4, 8", "data minimum per daun"],
    ["max_features", "sqrt, 0,5", "fitur per percabangan"],
  ];
  s.addTable(rows, { x: 0.5, y: 1.3, w: 5.4, colW: [1.7, 2.1, 1.6], fontSize: 13, color: HEX.dk1, border: { type: "solid", pt: 0.5, color: "D1D9DE" }, rowH: 0.45, fontFace: "Calibri" });
  text(s, "2 × 6 × 4 × 2 = 96 kombinasi × 5 fold = 480 kali training", { x: 0.5, y: 4.05, w: 5.4, h: 0.4, fontSize: 14, bold: true, color: C.text2 });
  card(s, 6.2, 1.3, 3.3, 3.55, C.background2);
  text(s, "5-fold stratified CV", { x: 6.45, y: 1.5, w: 2.9, h: 0.35, fontSize: 16, bold: true, color: C.text2 });
  // ilustrasi 5 fold
  for (let k = 0; k < 5; k++) for (let j = 0; j < 5; j++) {
    s.addShape(pres.shapes.RECTANGLE, { x: 6.45 + j * 0.56, y: 1.98 + k * 0.3, w: 0.5, h: 0.22, fill: { color: j === k ? HEX.accent2 : HEX.accent5 }, line: { color: "FFFFFF" } });
  }
  text(s, [{ text: "■ ", options: { color: C.accent2 } }, { text: "validasi   " }, { text: "■ ", options: { color: C.accent5 } }, { text: "latih" }], { x: 6.45, y: 3.55, w: 2.9, h: 0.3, fontSize: 12 });
  text(s, "Data uji tidak disentuh selama tuning.", { x: 6.45, y: 3.95, w: 2.9, h: 0.7, fontSize: 13, italic: true });
}

// ============================================================== 9. HEATMAP
{
  const s = slide("CONTENT", "Skor CV tertinggi justru tetap overfitting",
    "Heatmap kiri adalah F1 validasi, kanan adalah gap antara latih dan validasi. Terlihat trade-off: pohon yang dalam dengan daun kecil, di pojok kanan atas, skornya tertinggi tetapi gap-nya juga terbesar. Kombinasi dengan skor CV tertinggi adalah pohon tanpa batas, 0,790, dengan gap 0,197. Jadi kalau hanya mengejar skor tertinggi, overfitting tidak berkurang. Padahal selisih skor sepuluh kombinasi teratas cuma sekitar 0,01, lebih kecil dari simpangan baku CV yang sekitar 0,03.");
  s.addImage({ path: FIG("03_grid_heatmap.png"), x: 0.5, y: 1.15, w: 9.0, h: 2.98, altText: "Heatmap F1 validasi dan gap hasil GridSearch" });
  text(s, [{ text: "Skor CV tertinggi: ", options: { bold: true } }, { text: `max_depth=None, min_samples_leaf=1 → F1 ${id(M.best_cv[0])} ± ${id(M.best_cv[1])}, gap ${id(M.best_cv[2])}. ` },
    { text: "Selisih 10 kombinasi teratas hanya ≈0,01, lebih kecil dari simpangan baku CV (≈0,03).", options: { bold: true, color: C.accent2 } }],
    { x: 0.5, y: 4.3, w: 9, h: 0.75, fontSize: 14 });
}

// ============================================================== 10. ATURAN 1-SE
{
  const s = slide("CONTENT", "Aturan 1-SE: pilih yang setara tapi paling sederhana",
    "Karena kombinasi teratas setara secara statistik, saya pakai aturan one-standard-error. Batasnya skor terbaik dikurangi simpangan bakunya, yaitu 0,758. Ada 32 kombinasi yang lolos batas ini, artinya sama baiknya. Dari 32 itu saya pilih yang gap-nya paling kecil: max_depth 10 dan min_samples_leaf 2. Gap validasinya turun dari 0,197 ke 0,132, sedangkan F1-nya hanya turun 0,022, masih di dalam simpangan baku.");
  const steps = [
    ["Hitung batas", `skor terbaik − std = ${id(M.best_cv[0], 4)} − ${id(M.best_cv[1], 4)} = ${id(M.threshold_1se, 4)}`],
    ["Kumpulkan kandidat", `${M.n_candidates} kombinasi dengan skor CV ≥ batas dianggap sama baiknya`],
    ["Pilih gap terkecil", "kandidat yang paling sedikit menghafal data latih"],
  ];
  steps.forEach(([h, d], i) => {
    const y = 1.3 + i * 1.2;
    badge(s, 0.5, y, i + 1);
    text(s, h, { x: 1.1, y: y - 0.02, w: 3.7, h: 0.4, fontSize: 16, bold: true, color: C.text2 });
    text(s, d, { x: 1.1, y: y + 0.4, w: 3.7, h: 0.65, fontSize: 13 });
  });
  card(s, 5.2, 1.3, 4.3, 3.55, C.accent1);
  text(s, "Model terpilih", { x: 5.5, y: 1.5, w: 3.8, h: 0.35, fontSize: 14, bold: true, color: C.accent5 });
  text(s, "max_depth = 10\nmin_samples_leaf = 2\nmax_features = sqrt\nn_estimators = 200", { x: 5.5, y: 1.9, w: 3.8, h: 1.35, fontSize: 16, bold: true, color: C.background1, fontFace: "Cambria" });
  text(s, `Gap validasi ${id(M.best_cv[2])} → ${id(M.chosen_cv[2])}\nF1 validasi ${id(M.best_cv[0])} → ${id(M.chosen_cv[0])} (masih dalam 1 std)`, { x: 5.5, y: 3.45, w: 3.8, h: 1.2, fontSize: 14, color: C.background1 });
}

// ============================================================== 11. SEBELUM vs SESUDAH
sec("Hasil");
{
  const s = slide("CONTENT", "Setelah tuning, overfitting berkurang sepertiga",
    "Ini hasil pada data uji. Gap latih ke uji turun dari 0,207 menjadi 0,137, berkurang sekitar sepertiga. Akurasi latih turun dari 98,4 ke 89,8 persen, artinya model tidak lagi menghafal. Biayanya akurasi uji turun 1,7 poin, dari 77,8 ke 76,1 persen. Penurunan ini masih di dalam ketidakpastian cross-validation, dan data uji hanya 418 baris, jadi tujuh prediksi saja sudah setara 1,7 poin. Menariknya, model dengan skor CV tertinggi malah mendapat 75,8 persen di data uji.");
  stat(s, 0.5, 1.2, 3.2, `${id(BASE.Gap)} → ${id(TUNED.Gap)}`, "gap akurasi latih – uji (berkurang ≈ sepertiga)", C.accent1, 26);
  stat(s, 0.5, 2.55, 3.2, `${pc(BASE["Test Acc"])} → ${pc(TUNED["Test Acc"])}`, "akurasi uji, turun 1,7 poin (masih dalam ±0,03 CV)", C.accent6, 26);
  text(s, `Model skor CV tertinggi hanya ${pc(BESTCV["Test Acc"])} di data uji dengan gap ${id(BESTCV.Gap)}.`, { x: 0.5, y: 3.95, w: 3.1, h: 0.9, fontSize: 13, italic: true });
  const lab = ["RF default (UTS)", "RF skor CV tertinggi", "RF tuned 1-SE"];
  const rs = [BASE, BESTCV, TUNED];
  s.addChart(pres.charts.BAR, [
    { name: "Akurasi latih", labels: lab, values: rs.map((r) => r["Train Acc"]) },
    { name: "Akurasi uji", labels: lab, values: rs.map((r) => r["Test Acc"]) },
  ], Object.assign(axis(), { x: 3.95, y: 1.15, w: 5.55, h: 3.85, barDir: "col", chartColors: [HEX.accent5, HEX.accent1], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0%",
    valAxisMinVal: 0.5, valAxisMaxVal: 1.05, valAxisHidden: true, showLegend: true, legendPos: "t", legendFontSize: 11, barGapWidthPct: 60 }));
}

// ============================================================== 12. PER KELAS
{
  const s = slide("CONTENT", "Kelas ekstrem mudah, kelas tengah sering tertukar",
    "Per kelas, Obesitas tipe tiga paling mudah dikenali dengan F1 0,96, disusul berat badan kurang dan obesitas tipe dua. Yang paling sulit adalah Normal dan Overweight tingkat dua, sekitar 0,56 sampai 0,59. Responden di kelas tengah punya kebiasaan yang mirip, dan tanpa berat badan model sulit membedakannya. Dari sisi jenis kesalahan, setelah tuning kesalahan yang melompat lebih dari satu tingkat sedikit berkurang.");
  const cls = ["Insufficient_Weight", "Normal_Weight", "Overweight_Level_I", "Overweight_Level_II", "Obesity_Type_I", "Obesity_Type_II", "Obesity_Type_III"];
  const lab = ["BB Kurang", "Normal", "OW I", "OW II", "Obesitas I", "Obesitas II", "Obesitas III"];
  s.addChart(pres.charts.BAR, [
    { name: "RF default (UTS)", labels: lab, values: cls.map((c) => M.report_base[c]["f1-score"]) },
    { name: "RF tuned 1-SE", labels: lab, values: cls.map((c) => M.report_tuned[c]["f1-score"]) },
  ], Object.assign(axis(), { x: 0.5, y: 1.15, w: 6.2, h: 3.85, barDir: "col", chartColors: [HEX.accent5, HEX.accent1], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.00", dataLabelFontSize: 8,
    valAxisMinVal: 0.4, valAxisMaxVal: 1.05, valAxisHidden: true, showLegend: true, legendPos: "t", legendFontSize: 11, catAxisLabelFontSize: 10, barGapWidthPct: 50,
    showTitle: true, title: "F1-score per kelas (data uji)", titleFontSize: 13, titleColor: "1F2933", titleFontFace: "+mn-lt" }));
  const eb = M.errors_base, et = M.errors_tuned;
  card(s, 7.0, 1.3, 2.5, 3.55, C.background2);
  text(s, "Jenis kesalahan", { x: 7.2, y: 1.45, w: 2.1, h: 0.35, fontSize: 14, bold: true, color: C.text2 });
  text(s, [
    { text: "Ke kelas tetangga", options: { breakLine: true, color: C.accent6, fontSize: 12 } },
    { text: `${eb.bersebelahan} → ${et.bersebelahan}`, options: { breakLine: true, fontSize: 22, bold: true, color: C.accent1 } },
    { text: "Lompat > 1 tingkat", options: { breakLine: true, color: C.accent6, fontSize: 12 } },
    { text: `${eb["lompat > 1 tingkat"]} → ${et["lompat > 1 tingkat"]}`, options: { breakLine: true, fontSize: 22, bold: true, color: C.accent1 } },
    { text: "Total salah", options: { breakLine: true, color: C.accent6, fontSize: 12 } },
    { text: `${eb.salah} → ${et.salah} dari 418`, options: { fontSize: 18, bold: true, color: C.text1 } },
  ], { x: 7.2, y: 1.9, w: 2.1, h: 2.8, fontSize: 12, paraSpaceAfter: 2 });
}

// ============================================================== 13. FEATURE IMPORTANCE
{
  const s = slide("CONTENT", "Fitur paling berpengaruh: usia, gender, pola makan",
    "Dari feature importance, usia paling berpengaruh, lalu gender, riwayat keluarga, diet_score, dan konsumsi alkohol. Fitur buatan diet_score masuk lima besar, jadi feature engineering berguna. Catatan untuk gender: di data ini obesitas tipe dua hampir semuanya laki-laki dan tipe tiga hampir semuanya perempuan, kemungkinan artefak data sintetis. Jadi pengaruh gender perlu dibaca hati-hati.");
  const imp = Object.entries(M.importance).slice(0, 10);
  s.addChart(pres.charts.BAR, [{ name: "Importance", labels: imp.map((x) => x[0]), values: imp.map((x) => x[1]) }],
    Object.assign(axis(), { x: 0.5, y: 1.15, w: 5.6, h: 3.85, barDir: "bar", chartColors: [HEX.accent1], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.000", showLegend: false,
      catAxisOrientation: "maxMin", valAxisHidden: true, barGapWidthPct: 35, showTitle: true, title: "10 fitur teratas (Random Forest tuned)", titleFontSize: 13, titleColor: "1F2933", titleFontFace: "+mn-lt" }));
  card(s, 6.4, 1.3, 3.1, 1.6, C.background2);
  text(s, "diet_score masuk 5 besar", { x: 6.6, y: 1.45, w: 2.7, h: 0.35, fontSize: 15, bold: true, color: C.text2 });
  text(s, "Fitur buatan dari pola makan ikut menentukan prediksi.", { x: 6.6, y: 1.85, w: 2.7, h: 0.9, fontSize: 13 });
  card(s, 6.4, 3.15, 3.1, 1.7, "FCE8E9");
  text(s, "Hati-hati dengan gender", { x: 6.6, y: 3.3, w: 2.7, h: 0.35, fontSize: 15, bold: true, color: C.accent2 });
  text(s, "Obesitas II: 295 laki-laki vs 2 perempuan. Kemungkinan artefak SMOTE.", { x: 6.6, y: 3.7, w: 2.7, h: 1.0, fontSize: 13 });
}

// ============================================================== 13b. UJI SENSITIVITAS
{
  const SN = M.sensitivity;
  const cls = ["Insufficient_Weight", "Normal_Weight", "Overweight_Level_I", "Overweight_Level_II", "Obesity_Type_I", "Obesity_Type_II", "Obesity_Type_III"];
  const lab = ["BB Kurang", "Normal", "OW I", "OW II", "Obesitas I", "Obesitas II", "Obesitas III"];
  const s = slide("CONTENT", "Uji sensitivitas: model meniru pola dataset",
    "Saat aplikasi dicoba, hasilnya sering Normal, dan jawaban sering ngemil malah menghasilkan Normal. Saya uji lebih lanjut. Untuk 20 ribu isian acak, model memprediksi Normal sekitar 50 persen dan hampir tidak pernah Obesitas tiga. Penyebabnya di data: kelas obesitas hampir seluruhnya sintetis. Obesitas tiga yang 324 baris itu berasal dari hanya 3 responden asli. Lalu pola ngemil di data terbalik: hampir semua responden obesitas menjawab kadang-kadang, sedangkan yang sering ngemil kebanyakan di kelas normal dan BB kurang. Jadi model mempelajari pola dataset, bukan sebab-akibat, dan tuning tidak bisa memperbaikinya karena masalahnya di data.");
  s.addChart(pres.charts.BAR, [
    { name: "Proporsi di data latih", labels: lab, values: cls.map((c) => SN.sebaran_acak[c]["proporsi di data latih"]) },
    { name: "Prediksi 20.000 isian acak", labels: lab, values: cls.map((c) => SN.sebaran_acak[c]["prediksi isian acak"]) },
  ], Object.assign(axis(), { x: 0.5, y: 1.15, w: 5.2, h: 3.85, barDir: "bar", chartColors: [HEX.accent5, HEX.accent1], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0%", dataLabelFontSize: 9,
    catAxisOrientation: "maxMin", valAxisHidden: true, valAxisMaxVal: 0.6, showLegend: true, legendPos: "t", legendFontSize: 11, barGapWidthPct: 40 }));
  const fr = cls.reduce((a, c) => a + SN.caec[c].Frequently, 0), frLow = SN.caec.Insufficient_Weight.Frequently + SN.caec.Normal_Weight.Frequently;
  card(s, 6.0, 1.3, 3.5, 1.65, "FCE8E9");
  text(s, "Pola ngemil terbalik", { x: 6.2, y: 1.42, w: 3.1, h: 0.35, fontSize: 15, bold: true, color: C.accent2 });
  text(s, `${Math.round(frLow / fr * 100)}% responden yang "sering ngemil" ada di kelas BB Kurang/Normal. Isian bawaan: Kadang → ${SN.ganti_caec.Sometimes[0] === "Obesity_Type_I" ? "Obesitas I" : SN.ganti_caec.Sometimes[0]}, Sering → Normal.`,
    { x: 6.2, y: 1.8, w: 3.1, h: 1.1, fontSize: 13 });
  card(s, 6.0, 3.15, 3.5, 1.7, C.background2);
  text(s, "Obesitas III dari 3 orang", { x: 6.2, y: 3.27, w: 3.1, h: 0.35, fontSize: 15, bold: true, color: C.text2 });
  text(s, `${SN.asal.Obesity_Type_III.sintetis + SN.asal.Obesity_Type_III["bulat (asli)"]} baris hanya punya ${SN.asal.Obesity_Type_III["kombinasi jawaban unik"]} kombinasi jawaban. Kelas Normal: 100% responden asli.`,
    { x: 6.2, y: 3.65, w: 3.1, h: 1.1, fontSize: 13 });
}

// ============================================================== 14. DEPLOYMENT
sec("Deployment");
{
  const s = slide("CONTENT", "Deployment: aplikasi Streamlit online",
    "Model final saya terapkan ke aplikasi Streamlit. Alurnya: pengguna mengisi 14 pertanyaan kuesioner, jawaban diproses oleh fungsi yang sama dengan data latih menjadi 19 fitur, lalu model menghitung probabilitas tujuh kelas. Tinggi dan berat hanya opsional untuk menampilkan BMI sebagai pembanding, tidak masuk ke model. Aplikasi sudah online di projectmlobesitas.streamlit.app, dan kodenya di GitHub. Setelah ini saya tunjukkan demonya.");
  const flow = [["Kuesioner", "14 pertanyaan kebiasaan"], ["obesity_features.py", "encoding + feature eng."], ["Random Forest", "predict_proba 7 kelas"], ["Hasil", "kelas + grafik probabilitas"]];
  flow.forEach(([h, d], i) => {
    const y = 1.2 + i * 0.88;
    card(s, 0.5, y, 3.3, 0.72, i === 2 ? C.accent1 : C.background2);
    text(s, h, { x: 0.7, y: y + 0.07, w: 3.0, h: 0.32, fontSize: 14, bold: true, color: i === 2 ? C.background1 : C.text2 });
    text(s, d, { x: 0.7, y: y + 0.38, w: 3.0, h: 0.3, fontSize: 12, color: i === 2 ? C.background1 : C.text1 });
  });
  s.addImage({ path: FIG("app_02_hasil.png"), x: 4.1, y: 1.2, w: 5.4, h: 3.67, altText: "Screenshot hasil prediksi aplikasi Streamlit", rounding: false });
  text(s, [{ text: "Online: ", options: { bold: true } }, { text: "projectmlobesitas.streamlit.app", options: { hyperlink: { url: "https://projectmlobesitas.streamlit.app/" }, color: C.accent1 } }],
    { x: 0.5, y: 4.75, w: 3.5, h: 0.3, fontSize: 12 });
}

// ============================================================== 15. DEMO
{
  const s = slide("CONTENT", "Tiga halaman: Prediksi, Performa Model, Tentang",
    "Ini tiga halaman aplikasinya. Halaman prediksi berisi form kuesioner dalam bahasa Indonesia. Halaman performa model menampilkan metrik, tabel perbandingan, dan grafik evaluasi. Halaman tentang menjelaskan dataset, metode, dan keterbatasan, termasuk bahwa hasilnya bukan diagnosis medis. (Di bagian ini sebaiknya tampilkan demo langsung aplikasinya di browser.)");
  [["app_01_form.png", "Prediksi: form kuesioner"], ["app_03_performa.png", "Performa Model"], ["app_04_tentang.png", "Tentang"]].forEach(([f, cap], i) => {
    const x = 0.5 + i * 3.07;
    const h = f === "app_03_performa.png" ? 2.6 : 1.94;
    s.addImage({ path: FIG(f), x, y: 1.3, w: 2.86, h: f === "app_03_performa.png" ? 2.66 : f === "app_04_tentang.png" ? 1.63 : 1.94, altText: cap });
    text(s, cap, { x, y: 4.15, w: 2.86, h: 0.35, fontSize: 13, bold: true, color: C.text2, align: "center" });
  });
  text(s, "Bukan diagnosis medis: aplikasi menampilkan peringatan dan akurasi model di setiap hasil prediksi.", { x: 0.5, y: 4.6, w: 9, h: 0.4, fontSize: 13, italic: true, color: C.accent6 });
}

// ============================================================== 16. KESIMPULAN
sec("Penutup");
{
  const s = slide("CONTENT", "Kesimpulan",
    "Kesimpulannya ada empat. Satu, hanya dari kebiasaan hidup, Random Forest bisa memprediksi tujuh tingkat obesitas dengan akurasi sekitar 76 persen, jauh di atas tebakan acak 14 persen. Dua, mengejar skor CV tertinggi tidak mengurangi overfitting; dengan aturan one-standard-error, gap turun dari 0,207 ke 0,137. Tiga, usia, riwayat keluarga, dan pola makan paling berpengaruh. Empat, model sudah online di Streamlit. Keterbatasannya: data 77 persen sintetis dari Amerika Latin, dan uji sensitivitas menunjukkan model meniru pola dataset, jadi perlu diuji dengan data asli, misalnya data Indonesia.");
  const pts = [
    [`≈${pc(TUNED["Test Acc"], 0)} akurasi`, "dari kebiasaan hidup saja, tanpa berat/tinggi (tebakan acak ≈14%)"],
    [`Gap ${id(BASE.Gap)} → ${id(TUNED.Gap)}`, "overfitting turun lewat GridSearchCV + aturan 1-SE"],
    ["Usia & pola makan", "usia, riwayat keluarga, diet_score paling berpengaruh"],
    ["Sudah online", "projectmlobesitas.streamlit.app"],
  ];
  pts.forEach(([h, d], i) => {
    const x = 0.5 + (i % 2) * 4.6, y = 1.25 + Math.floor(i / 2) * 1.55;
    card(s, x, y, 4.4, 1.35);
    badge(s, x + 0.25, y + 0.25, i + 1);
    text(s, h, { x: x + 0.85, y: y + 0.2, w: 3.4, h: 0.45, fontSize: 18, bold: true, color: C.text2, fontFace: "Cambria" });
    text(s, d, { x: x + 0.85, y: y + 0.68, w: 3.4, h: 0.6, fontSize: 13 });
  });
  text(s, [{ text: "Keterbatasan: ", options: { bold: true, color: C.accent2 } }, { text: "77% data sintetis; model meniru pola dataset (isian acak → Normal ≈50%). Perlu diuji pada data asli, misalnya responden Indonesia." }],
    { x: 0.5, y: 4.4, w: 9, h: 0.6, fontSize: 13 });
}

// ============================================================== 17. TERIMA KASIH
{
  const s = pres.addSlide({ masterName: "DARK", sectionTitle: section });
  s.addText("Terima kasih", { placeholder: "title" });
  s.addText([
    { text: "Aplikasi: projectmlobesitas.streamlit.app", options: { breakLine: true, hyperlink: { url: "https://projectmlobesitas.streamlit.app/" }, color: C.background1 } },
    { text: "Kode: github.com/RZchive/Project_ML_Obesitas", options: { breakLine: true, hyperlink: { url: "https://github.com/RZchive/Project_ML_Obesitas" }, color: C.background1 } },
    { text: "Owen Braintly Taniel  ·  2455301150" },
  ], { placeholder: "body" });
  s.addNotes("Sekian presentasi dari saya. Aplikasi dapat dicoba di projectmlobesitas.streamlit.app dan seluruh kode ada di GitHub. Terima kasih.");
}

(async () => {
  const out = path.join(ROOT, "laporan", "Presentasi_UAS_ML_Obesitas_Owen.pptx");
  await pres.writeFile({ fileName: out });
  const { applyTheme } = require(process.env.APPLY_THEME);
  await applyTheme(out, THEME);
  console.log("saved", out);
})();
