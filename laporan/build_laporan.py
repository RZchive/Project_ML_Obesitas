"""Membangun Laporan UAS (Word) dari hasil notebook.

Jalankan dari folder proyek:  python laporan/build_laporan.py
Angka diambil dari model/metrics.json, gambar dari folder figures/.
"""
import json
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent
FIG = ROOT / "figures"
M = json.loads((ROOT / "model" / "metrics.json").read_text())
R = {r["Model"]: r for r in M["results"]}
BASE, TUNED, BESTCV = R["Random Forest (default)"], R["Random Forest (tuned 1-SE)"], R["Random Forest (skor CV tertinggi)"]
FONT = "Times New Roman"


def n(x, d=3):
    """Format angka gaya Indonesia (koma desimal)."""
    return f"{x:.{d}f}".replace(".", ",")


def pct(x, d=1):
    return f"{x*100:.{d}f}".replace(".", ",") + "%"


doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21), Cm(29.7)
sec.left_margin, sec.right_margin, sec.top_margin, sec.bottom_margin = Cm(3), Cm(2.5), Cm(2.5), Cm(2.5)

st = doc.styles["Normal"]
st.font.name, st.font.size = FONT, Pt(12)
st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
st.paragraph_format.line_spacing = 1.5
st.paragraph_format.space_after = Pt(6)
for lvl, size in [(1, 14), (2, 12), (3, 12)]:
    h = doc.styles[f"Heading {lvl}"]
    h.font.name, h.font.size, h.font.bold = FONT, Pt(size), True
    h.font.italic = False
    h.font.color.rgb = RGBColor(0, 0, 0)
    rpr = h.element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts"); rpr.append(rf)
    for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if rf.get(qn(a)) is not None:
            del rf.attrib[qn(a)]
    for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rf.set(qn(a), FONT)
    pf = h.paragraph_format
    pf.space_before, pf.space_after, pf.keep_with_next = Pt(12 if lvl > 1 else 0), Pt(6 if lvl > 1 else 18), True
    pf.line_spacing = 1.5
    if lvl == 1:
        pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf.page_break_before = True
cap = doc.styles["Caption"]
cap.font.name, cap.font.size, cap.font.bold, cap.font.italic = FONT, Pt(11), False, False
cap.font.color.rgb = RGBColor(0, 0, 0)

fig_no = {"n": 0, "bab": 0}
tab_no = {"n": 0}


# ------------------------------------------------------------------ helpers
def para(text="", bold=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY, indent=True, size=None, italic=False, after=None):
    p = doc.add_paragraph()
    p.alignment = align
    if indent and align == WD_ALIGN_PARAGRAPH.JUSTIFY:
        p.paragraph_format.first_line_indent = Cm(1.25)
    if after is not None:
        p.paragraph_format.space_after = Pt(after)
    add_runs(p, text, bold, italic, size)
    return p


def add_runs(p, text, bold=False, italic=False, size=None):
    """Teks dengan **tebal** dan *miring* sederhana."""
    import re
    for part in re.split(r"(\*\*.+?\*\*|\*.+?\*|`.+?`)", text):
        if not part:
            continue
        b, i, code = bold, italic, False
        if part.startswith("**"):
            part, b = part[2:-2], True
        elif part.startswith("*"):
            part, i = part[1:-1], True
        elif part.startswith("`"):
            part, code = part[1:-1], True
        r = p.add_run(part)
        r.bold, r.italic = b, i
        if code:
            r.font.name = "Consolas"; r.font.size = Pt(10.5)
        elif size:
            r.font.size = Pt(size)


def bullets(items, numbered=False):
    for it in items:
        p = doc.add_paragraph(style="List Number" if numbered else "List Bullet")
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_after = Pt(3)
        add_runs(p, it)


_num_restart = {"id": None}


def numbered(items):
    """Daftar bernomor 1,2,3 yang mulai ulang di setiap pemanggilan."""
    for k, it in enumerate(items, 1):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.left_indent = Cm(0.75)
        p.paragraph_format.first_line_indent = Cm(-0.75)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.tab_stops.add_tab_stop(Cm(0.75))
        add_runs(p, f"{k}.\t" + it)


def bab(no, title):
    fig_no["bab"], fig_no["n"], tab_no["n"] = no, 0, 0
    doc.add_heading(f"BAB {['', 'I', 'II', 'III', 'IV', 'V', 'VI'][no]}\n{title}", level=1)


def h2(t):
    doc.add_heading(t, level=2)


def h3(t):
    doc.add_heading(t, level=3)


def shade(cell, color):
    tcPr = cell._tc.get_or_add_tcPr()
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear"); sh.set(qn("w:color"), "auto"); sh.set(qn("w:fill"), color)
    tcPr.append(sh)


def table(caption, header, rows, widths, font=10.5, bold_last=False):
    tab_no["n"] += 1
    c = doc.add_paragraph(style="Caption")
    c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    c.paragraph_format.keep_with_next = True
    c.add_run(f"Tabel {fig_no['bab']}.{tab_no['n']} {caption}")
    t = doc.add_table(rows=1, cols=len(header))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for k, h in enumerate(header):
        cell = t.rows[0].cells[k]
        cell.text = ""
        add_runs(cell.paragraphs[0], h, bold=True, size=font)
        shade(cell, "D9E2F3")
    for ri, row in enumerate(rows):
        cells = t.add_row().cells
        for k, v in enumerate(row):
            cells[k].text = ""
            add_runs(cells[k].paragraphs[0], str(v), bold=(bold_last and ri == len(rows) - 1), size=font)
    for row in t.rows:
        # header berulang & baris tidak terpecah
        for k, cell in enumerate(row.cells):
            cell.width = Cm(widths[k])
            for p in cell.paragraphs:
                p.paragraph_format.line_spacing = 1.0
                p.paragraph_format.space_after = Pt(2)
                p.paragraph_format.first_line_indent = None
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    t.autofit = False
    for row in t.rows[:-1]:  # jaga tabel tetap utuh bersama judulnya
        for cell in row.cells:
            for p_ in cell.paragraphs:
                p_.paragraph_format.keep_with_next = True
    for row in t.rows:
        trp = row._tr.get_or_add_trPr()
        cs = OxmlElement("w:cantSplit"); cs.set(qn("w:val"), "true"); trp.append(cs)
    trPr = t.rows[0]._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader"); th.set(qn("w:val"), "true"); trPr.append(th)
    doc.add_paragraph().paragraph_format.space_after = Pt(0)
    return t


def figure(path, caption, width=15):
    fig_no["n"] += 1
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(path), width=Cm(width))
    c = doc.add_paragraph(style="Caption")
    c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    c.add_run(f"Gambar {fig_no['bab']}.{fig_no['n']} {caption}")
    return f"Gambar {fig_no['bab']}.{fig_no['n']}"


def page_break():
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


def field(p, instr):
    r = p.add_run()
    b = OxmlElement("w:fldChar"); b.set(qn("w:fldCharType"), "begin"); r._r.append(b)
    r2 = p.add_run()
    it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = instr; r2._r.append(it)
    r3 = p.add_run()
    s = OxmlElement("w:fldChar"); s.set(qn("w:fldCharType"), "separate"); r3._r.append(s)
    p.add_run("(klik kanan → Update Field untuk memperbarui)")
    r5 = p.add_run()
    e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), "end"); r5._r.append(e)


# ======================================================================= COVER
def center(text, size, bold=True, after=0, before=0):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after, p.paragraph_format.space_before = Pt(after), Pt(before)
    p.paragraph_format.line_spacing = 1.15
    r = p.add_run(text); r.bold = bold; r.font.size = Pt(size)
    return p


center("Laporan Project UAS", 20, before=24)
center("Machine Learning", 20, after=12)
center("“Klasifikasi Tingkat Obesitas Berdasarkan Kebiasaan Makan dan Kondisi Fisik "
       "Menggunakan Random Forest dengan Hyperparameter Tuning serta Deployment Berbasis Streamlit”",
       14, after=60)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.add_run().add_picture(str(FIG / "logo_pcr.png"), width=Cm(14))
center("Nama: Owen Braintly Taniel", 14, before=60)
center("NIM: 2455301150", 14, after=60)
tbl = doc.add_table(rows=2, cols=2)
tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
for i, (a, b) in enumerate([("Dosen Pengampu", ": Assad Hidayat S.Kom., M.Kom"),
                            ("AIL/PLP", ": Rezky Kurniawan S.Tr.Kom")]):
    for j, txt in enumerate((a, b)):
        c = tbl.rows[i].cells[j]; c.width = Cm([5, 9][j]); c.text = ""
        r = c.paragraphs[0].add_run(txt); r.bold = True; r.font.size = Pt(13)
center("Tahun Ajaran 2026/2027", 14, before=60)

# ======================================================================= DAFTAR ISI
page_break()
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("DAFTAR ISI"); r.bold = True; r.font.size = Pt(14)
field(doc.add_paragraph(), 'TOC \\o "1-3" \\h \\z \\u')

# nomor halaman di footer mulai dari Bab I
new = doc.add_section(WD_SECTION.NEW_PAGE)
new.footer.is_linked_to_previous = False
fp = new.footer.paragraphs[0]; fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
field(fp, "PAGE")
for r_ in fp.runs:
    if r_.text.startswith("(klik"):
        r_.text = "1"
pg = OxmlElement("w:pgNumType"); pg.set(qn("w:start"), "1"); new._sectPr.append(pg)

# ======================================================================= BAB I
bab(1, "PENDAHULUAN")
h2("1.1 Latar Belakang")
para("Obesitas adalah penumpukan lemak tubuh yang berlebihan sehingga dapat mengganggu kesehatan. "
     "Kondisi ini meningkatkan risiko penyakit tidak menular seperti diabetes tipe 2, penyakit jantung, "
     "hipertensi, dan beberapa jenis kanker. Organisasi Kesehatan Dunia (WHO) mencatat bahwa pada tahun 2022 "
     "sekitar 2,5 miliar orang dewasa mengalami kelebihan berat badan, dan 890 juta di antaranya mengalami "
     "obesitas. Di Indonesia, Riset Kesehatan Dasar (Riskesdas) 2018 mencatat prevalensi obesitas pada "
     "penduduk dewasa sebesar 21,8%, naik dibandingkan survei-survei sebelumnya.")
para("Tingkat berat badan seseorang umumnya ditentukan dengan Indeks Massa Tubuh (BMI), yaitu berat badan "
     "(kg) dibagi kuadrat tinggi badan (m). Namun BMI hanya menggambarkan kondisi saat ini, tidak menjelaskan "
     "kebiasaan apa yang menyebabkannya. Padahal faktor yang dapat diubah, seperti pola makan, konsumsi sayur, "
     "kebiasaan ngemil, aktivitas fisik, dan waktu di depan gawai, adalah hal yang bisa diintervensi lebih awal. "
     "Karena itu, menarik untuk diuji apakah tingkat obesitas dapat diperkirakan hanya dari kebiasaan hidup, "
     "tanpa mengukur berat dan tinggi badan.")
para("Dataset *Estimation of Obesity Levels Based on Eating Habits and Physical Condition* dari UCI Machine "
     "Learning Repository memuat 2.111 data responden dari Meksiko, Peru, dan Kolombia dengan 16 atribut "
     "kebiasaan makan, kondisi fisik, dan data diri, serta label tujuh tingkat berat badan. Dataset ini memiliki "
     "dua karakteristik penting. Pertama, sekitar 77% datanya dibuat secara sintetis dengan metode SMOTE dan "
     "hanya 23% yang dikumpulkan langsung lewat survei web. Kedua, label kelas ditentukan dari BMI, sehingga "
     "jika berat dan tinggi badan dipakai sebagai fitur, model hanya menghitung ulang rumus BMI (*target leakage*).")
para("Pada tahap UTS, tiga algoritma (Logistic Regression, Decision Tree, dan Random Forest) telah dibandingkan "
     f"tanpa memakai berat, tinggi, dan BMI. Random Forest menjadi model terbaik dengan akurasi {pct(BASE['Test Acc'])} "
     f"dan F1 macro {n(BASE['F1'])}, tetapi mengalami *overfitting*: akurasi pada data latih {pct(BASE['Train Acc'])}, "
     f"jauh di atas akurasi data uji, dengan selisih sekitar {n(BASE['Gap']*100, 1)} poin. Laporan UTS menyarankan "
     "pembatasan kompleksitas pohon dan *cross-validation* sebagai pengembangan berikutnya.")
para("Laporan UAS ini melanjutkan pekerjaan tersebut dengan dua hal. Pertama, melakukan *hyperparameter tuning* "
     "Random Forest menggunakan GridSearchCV dengan 5-fold *stratified cross-validation*, lalu memilih model "
     "final dengan aturan *one-standard-error* agar *overfitting* berkurang tanpa mengorbankan akurasi secara "
     "berarti. Kedua, menerapkan model final ke dalam aplikasi web berbasis Streamlit sehingga model dapat "
     "dipakai langsung oleh pengguna dengan mengisi kuesioner.")

h2("1.2 Rumusan Masalah")
numbered([
    "Bagaimana karakteristik dan kualitas dataset tingkat obesitas, termasuk jejak data sintetis, duplikasi, "
    "kategori langka, dan potensi *target leakage* dari BMI?",
    "Bagaimana menyiapkan data dan membangun model klasifikasi tujuh tingkat obesitas hanya dari kebiasaan "
    "hidup, tanpa memakai berat, tinggi, dan BMI?",
    "Seberapa besar *overfitting* Random Forest hasil UTS dapat dikurangi melalui *hyperparameter tuning* "
    "dengan GridSearchCV dan 5-fold *cross-validation*, dan bagaimana dampaknya terhadap akurasi?",
    "Fitur kebiasaan hidup apa yang paling berpengaruh terhadap prediksi tingkat obesitas?",
    "Bagaimana menerapkan model final ke dalam aplikasi web Streamlit yang dapat dipakai pengguna?",
])
h2("1.3 Tujuan Proyek")
numbered([
    "Memeriksa dan menyiapkan dataset: cleaning, encoding, pembagian data, dan *feature engineering*.",
    "Membangun dan membandingkan model klasifikasi (Logistic Regression, Decision Tree, Random Forest) pada "
    "skenario tanpa berat, tinggi, dan BMI.",
    "Mengurangi *overfitting* Random Forest dengan GridSearchCV + 5-fold *stratified cross-validation* dan aturan "
    "*one-standard-error*, lalu membandingkan hasil sebelum dan sesudah tuning.",
    "Mengevaluasi model dengan akurasi, *precision*, *recall*, F1-score macro, *confusion matrix*, dan selisih "
    "akurasi latih–uji, serta menganalisis *feature importance*.",
    "Membuat aplikasi web Streamlit untuk memprediksi tingkat obesitas dari isian kuesioner.",
])
h2("1.4 Manfaat Proyek")
numbered([
    "Memberikan gambaran kebiasaan hidup yang paling berkaitan dengan tingkat obesitas, sebagai bahan edukasi "
    "pencegahan.",
    "Menyediakan aplikasi sederhana yang dapat dipakai untuk memperkirakan risiko tingkat obesitas tanpa alat ukur.",
    "Menunjukkan alur kerja *machine learning* yang lengkap dan dapat diulang, mulai dari data mentah, tuning, "
    "evaluasi, sampai *deployment*.",
])
h2("1.5 Batasan Proyek")
numbered([
    "Data yang dipakai adalah data sekunder dari UCI Machine Learning Repository dengan responden dari Meksiko, "
    "Peru, dan Kolombia; sekitar 77% datanya sintetis (SMOTE), sehingga hasil belum tentu berlaku untuk populasi "
    "lain, termasuk Indonesia.",
    "Model utama (skenario A) tidak memakai berat, tinggi, dan BMI karena label ditentukan dari BMI. Skenario "
    "dengan BMI (skenario B) hanya dipakai sebagai pembanding untuk mengukur besarnya kebocoran.",
    "Algoritma yang di-tuning hanya Random Forest. Logistic Regression dan Decision Tree dipakai sebagai pembanding.",
    "Aplikasi Streamlit adalah prototipe untuk keperluan akademik dan tidak menggantikan diagnosis medis.",
])

# ======================================================================= BAB II
bab(2, "DESKRIPSI DAN SUMBER DATA")
h2("2.1 Identitas Dataset")
table("Identitas dataset", ["Keterangan", "Isi"], [
    ["Nama dataset", "Estimation of Obesity Levels Based on Eating Habits and Physical Condition"],
    ["File", "ObesityDataSet_raw_and_data_sinthetic.csv"],
    ["Sumber", "UCI Machine Learning Repository (DOI: 10.24432/C5H31Z)"],
    ["Penyusun", "Fabio Mendoza Palechor dan Alexis de la Hoz Manotas (2019)"],
    ["Asal responden", "Meksiko, Peru, dan Kolombia; usia 14–61 tahun"],
    ["Ukuran", "2.111 baris, 17 kolom (16 atribut + 1 label)"],
    ["Komposisi", "23% dikumpulkan lewat survei web, 77% dibuat sintetis dengan SMOTE (Weka)"],
    ["Jenis tugas", "Klasifikasi multikelas (7 kelas)"],
], [4.5, 11])
h2("2.2 Deskripsi Atribut")
para("Setiap baris mewakili satu responden. Atribut-atribut dalam dataset dijelaskan pada tabel berikut. "
     "Nama kolom pada tabel adalah nama setelah dirapikan pada tahap cleaning.")
table("Deskripsi atribut dataset", ["No", "Kolom", "Arti", "Tipe / nilai"], [
    ["1", "gender", "Jenis kelamin", "Biner (Female/Male)"],
    ["2", "age", "Usia (tahun)", "Numerik, 14–61"],
    ["3", "height", "Tinggi badan (m)", "Numerik, 1,45–1,98"],
    ["4", "weight", "Berat badan (kg)", "Numerik, 39–173"],
    ["5", "family_history", "Riwayat keluarga kelebihan berat badan", "Biner (yes/no)"],
    ["6", "favc", "Sering makan makanan tinggi kalori", "Biner (yes/no)"],
    ["7", "fcvc", "Frekuensi makan sayur", "Ordinal 1–3"],
    ["8", "ncp", "Jumlah makan utama per hari", "Ordinal 1–4"],
    ["9", "caec", "Ngemil di antara waktu makan", "Ordinal: no, Sometimes, Frequently, Always"],
    ["10", "smoke", "Merokok", "Biner (yes/no)"],
    ["11", "ch2o", "Konsumsi air per hari", "Ordinal 1–3"],
    ["12", "scc", "Memantau asupan kalori", "Biner (yes/no)"],
    ["13", "faf", "Frekuensi aktivitas fisik", "Ordinal 0–3"],
    ["14", "tue", "Waktu memakai perangkat teknologi", "Ordinal 0–2"],
    ["15", "calc", "Konsumsi alkohol", "Ordinal: no, Sometimes, Frequently, Always"],
    ["16", "mtrans", "Transportasi yang biasa dipakai", "Nominal, 5 kategori"],
    ["17", "obesity_level", "Tingkat berat badan (label)", "7 kelas"],
], [1, 3.3, 6.2, 5])
h2("2.3 Distribusi Kelas Target")
para("Label terdiri dari tujuh kelas yang berurutan dari berat badan kurang sampai obesitas tipe III. "
     "Karena sebagian besar data dibuat dengan SMOTE, distribusi kelasnya relatif seimbang (12,8%–16,8% per kelas "
     "setelah cleaning). Distribusi ini **bukan** gambaran prevalensi obesitas di populasi nyata.")
dist = [("Insufficient_Weight", "Berat badan kurang", "< 18,5", 267), ("Normal_Weight", "Normal", "18,5–24,9", 282),
        ("Overweight_Level_I", "Kelebihan berat I", "25,0–29,9", 276), ("Overweight_Level_II", "Kelebihan berat II", "25,0–29,9", 290),
        ("Obesity_Type_I", "Obesitas I", "30,0–34,9", 351), ("Obesity_Type_II", "Obesitas II", "35,0–39,9", 297),
        ("Obesity_Type_III", "Obesitas III", "≥ 40", 324)]
table("Kelas target setelah cleaning (2.087 baris)", ["Kelas", "Arti", "BMI", "Jumlah", "Persen"],
      [[a, b, c, d, pct(d / 2087)] for a, b, c, d in dist] + [["Total", "", "", "2.087", "100%"]],
      [4.6, 3.9, 2.6, 2.1, 2.1], bold_last=True)
figure(FIG / "01_distribusi_kelas.png", "Distribusi kelas target setelah cleaning", 14)
h2("2.4 Temuan Pemeriksaan Awal")
para("Pemeriksaan awal (notebook Data Preparation) menghasilkan temuan berikut, yang menjadi dasar langkah "
     "persiapan data di Bab III.")
numbered([
    "**Tidak ada nilai kosong** pada 17 kolom, sehingga imputasi tidak diperlukan.",
    "**Ada 24 baris duplikat eksak**, kemungkinan akibat proses pembuatan data sintetis.",
    "**Jejak data sintetis.** Fitur kuesioner yang seharusnya bilangan bulat banyak yang bernilai desimal, "
    "misalnya CH2O (61,1% non-bulat), FAF (57,2%), TUE (54,6%), FCVC (39,1%), NCP (30,3%), dan usia (65,1%).",
    "**Kategori langka.** `calc='Always'` hanya 1 baris; `mtrans` kategori Bike (7) dan Motorbike (11) sangat jarang; "
    "`smoke='yes'` hanya 44 baris.",
    "**Outlier usia.** Dengan metode IQR, 160 baris (7,7%) usia berada di atas 35 tahun. Nilainya masih valid "
    "(rentang 14–61 tahun), hanya jarang.",
    "**Pola gender yang timpang.** Obesity_Type_II hampir seluruhnya laki-laki (295 vs 2) dan Obesity_Type_III "
    "hampir seluruhnya perempuan (323 vs 1). Pola ini kemungkinan besar artefak SMOTE.",
    "**Target leakage dari BMI.** Korelasi Spearman antara BMI dan tingkat kelas mencapai 0,988, dan rentang BMI "
    "tiap kelas hampir tidak tumpang tindih. Berat dan tinggi badan praktis menentukan label.",
])

# ======================================================================= BAB III
bab(3, "PERSIAPAN DATA")
para("Seluruh langkah persiapan data dikerjakan pada notebook *Data_Preparation_Obesity.ipynb* dan dikumpulkan "
     "ulang ke modul `obesity_features.py`. Modul ini dipakai oleh notebook UAS **dan** oleh aplikasi Streamlit, "
     "sehingga input pengguna di aplikasi diproses dengan cara yang persis sama dengan data latih.")
h2("3.1 Data Cleaning")
table("Langkah data cleaning", ["Langkah", "Tindakan", "Alasan"], [
    ["Nama kolom", "`family_history_with_overweight` → `family_history`, `NObeyesdad` → `obesity_level`, semua huruf kecil", "Lebih mudah dibaca dan diproses"],
    ["Pembulatan", "FCVC, NCP, CH2O, FAF, TUE dan usia dibulatkan ke bilangan bulat terdekat", "Jawaban kuesioner aslinya bilangan bulat; desimal adalah efek SMOTE"],
    ["Duplikat", "24 duplikat eksak pada data mentah dihapus → 2.087 baris", "Mencegah data yang sama muncul di data latih dan uji"],
    ["Kategori langka", "`calc='Always'` (1 baris) digabung ke `Frequently`", "Tidak mungkin dipelajari dan tidak bisa dibagi secara stratified"],
    ["Outlier", "Tidak dihapus", "Nilainya valid; berat/usia ekstrem justru ciri kelas obesitas berat"],
    ["Validasi rentang", "Semua fitur dicek berada pada rentang dokumentasi", "Seluruh pemeriksaan lolos"],
], [2.8, 7, 5.7])
h2("3.2 Transformasi Data")
table("Strategi encoding", ["Fitur", "Jenis", "Encoding"], [
    ["gender, family_history, favc, smoke, scc", "Biner", "0/1"],
    ["caec, calc", "Ordinal", "no=0, Sometimes=1, Frequently=2, Always=3"],
    ["mtrans", "Nominal", "One-hot encoding"],
    ["obesity_level (target)", "Ordinal", "0 (Insufficient_Weight) sampai 6 (Obesity_Type_III)"],
], [6, 2.5, 7])
para("Data kemudian dibagi menjadi **80% data latih (1.669 baris)** dan **20% data uji (418 baris)** secara "
     "*stratified* dengan `random_state=42`, sehingga proporsi tiap kelas sama pada kedua bagian. Pembagian dilakukan "
     "sebelum standardisasi agar statistik data uji tidak bocor ke data latih. Standardisasi (z-score) hanya dipakai "
     "untuk Logistic Regression; model berbasis pohon tidak membutuhkannya.")
h2("3.3 Feature Engineering")
table("Fitur baru", ["Fitur", "Rumus", "Alasan"], [
    ["diet_score", "favc + caec/3 + (3 − fcvc)/2", "Meringkas pola makan tidak sehat (tinggi kalori, ngemil, kurang sayur)"],
    ["activity_score", "faf − tue", "Aktivitas fisik dikurangi waktu gawai (gaya hidup pasif)"],
    ["age_group", "0: ≤18, 1: 19–25, 2: >25 tahun", "Mayoritas responden berusia muda"],
    ["mtrans_other", "Bike + Motorbike + Walking", "Menggabungkan kategori transportasi yang jarang"],
    ["bmi", "weight / height²", "Hanya untuk skenario B (pembanding)"],
], [3.2, 5.3, 7])
para("Karena label ditentukan dari BMI, disiapkan dua skenario fitur:")
bullets([
    "**Skenario A (utama), 19 fitur:** tanpa `height`, `weight`, dan `bmi`. Model harus menebak dari kebiasaan "
    "hidup. Skenario inilah yang dipakai untuk tuning dan aplikasi.",
    "**Skenario B (pembanding), 22 fitur:** semua fitur termasuk `bmi`, hanya untuk menunjukkan seberapa besar "
    "*leakage* menaikkan skor.",
])
para("Mutual information pada data latih menunjukkan `diet_score` (0,349) dan `age` (0,348) sebagai fitur yang "
     "paling informatif, disusul `gender`, `fcvc`, dan `family_history`. Tidak ada fitur yang dibuang otomatis; "
     "keputusan diserahkan ke tahap modelling.")

# ======================================================================= BAB IV
bab(4, "MODELLING DAN EVALUASI")
h2("4.1 Algoritma dan Metrik Evaluasi")
para("Tiga algoritma dibandingkan, dari yang paling sederhana sampai yang paling kompleks:")
table("Algoritma yang dibandingkan", ["Algoritma", "Alasan pemilihan", "Data"], [
    ["Logistic Regression", "Baseline linear yang sederhana dan mudah dijelaskan", "Distandardisasi"],
    ["Decision Tree", "Mudah diinterpretasi, menangkap hubungan non-linear", "Tanpa scaling"],
    ["Random Forest", "Gabungan banyak pohon (*bagging*), biasanya lebih stabil dan akurat", "Tanpa scaling"],
], [4, 8.5, 3])
para("Random Forest (Breiman, 2001) membangun banyak pohon keputusan. Setiap pohon dilatih pada sampel "
     "*bootstrap* dari data latih dan hanya mempertimbangkan sebagian fitur secara acak di setiap percabangan. "
     "Prediksi akhir ditentukan dengan suara terbanyak dari seluruh pohon. Keacakan ini membuat antar-pohon "
     "berbeda satu sama lain, sehingga kesalahan masing-masing pohon saling menutupi.")
para("Metrik yang dipakai: **akurasi** (kelas relatif seimbang), **precision, recall, dan F1-score macro** (setiap "
     "kelas berbobot sama), **confusion matrix** untuk melihat kelas yang tertukar, **5-fold cross-validation** "
     "untuk mengukur kestabilan, serta **selisih akurasi latih–uji (gap)** untuk mendeteksi *overfitting*. "
     "F1 macro menjadi dasar pemilihan model.")

h2("4.2 Hasil Baseline (UTS)")
para("Ketiga model dilatih ulang dengan pengaturan yang sama seperti UTS. Hasilnya identik dengan laporan UTS, "
     "karena data, langkah persiapan, dan `random_state` yang dipakai sama. Kolom CV F1 adalah tambahan pada UAS.")
rb = [R["Logistic Regression"], R["Decision Tree"], BASE]
table("Hasil baseline pada data uji (skenario A)", ["Model", "Train Acc", "Test Acc", "Precision", "Recall", "F1 macro", "CV F1 (5-fold)", "Gap"],
      [[r["Model"].replace(" (default)", ""), n(r["Train Acc"]), n(r["Test Acc"]), n(r["Precision"]), n(r["Recall"]), n(r["F1"]),
        f"{n(r['CV F1 mean'])} ± {n(r['CV F1 std'])}", n(r["Gap"])] for r in rb],
      [3.6, 1.6, 1.6, 1.7, 1.6, 1.7, 2.6, 1.3], font=9.5)
para(f"Random Forest adalah model terbaik (akurasi {pct(BASE['Test Acc'])}, F1 macro {n(BASE['F1'])}). Logistic "
     "Regression *underfitting*: akurasinya rendah bahkan pada data latih (≈59%), sehingga hubungan antara "
     "kebiasaan hidup dan tingkat obesitas tidak bisa ditangkap dengan model linear. Sebaliknya, Decision Tree "
     f"dan Random Forest mencapai {pct(BASE['Train Acc'])} pada data latih: gap Random Forest ≈ {n(BASE['Gap'])} "
     f"dan Decision Tree ≈ {n(R['Decision Tree']['Gap'])}. Inilah *overfitting* yang ditangani pada UAS.")
para("Akurasi latih tidak pernah mencapai 100% (berhenti di ≈98,4%). Setelah pembulatan, ada beberapa responden "
     "dengan jawaban kuesioner identik tetapi label berbeda. Hal ini wajar karena berat dan tinggi badan, yang "
     "sebenarnya membedakan mereka, tidak dipakai.")

h2("4.3 Hyperparameter Tuning dengan GridSearchCV")
h3("4.3.1 Penyebab overfitting")
para("Dengan pengaturan bawaan scikit-learn, setiap pohon Random Forest tumbuh **tanpa batas kedalaman** "
     "(`max_depth=None`) dan setiap daun boleh hanya berisi **satu data** (`min_samples_leaf=1`). Pohon seperti ini "
     "dapat terus bercabang sampai setiap data latih terpisah, sehingga ikut menghafal *noise*, termasuk pola "
     "kebetulan dari data sintetis. Hasilnya, akurasi latih hampir sempurna, tetapi pola yang dihafal tidak "
     "berlaku pada data baru.")
h3("4.3.2 Konsep GridSearchCV dan cross-validation")
para("**Hyperparameter** adalah pengaturan model yang ditentukan sebelum pelatihan, misalnya kedalaman pohon. "
     "Nilai terbaiknya tidak dipelajari dari data secara langsung, sehingga perlu dicari dengan mencoba berbagai "
     "kombinasi. **GridSearchCV** mencoba **semua** kombinasi nilai dari daftar (*grid*) yang ditentukan, lalu "
     "menilai setiap kombinasi dengan *cross-validation*.")
para("**5-fold stratified cross-validation** membagi data latih menjadi lima bagian (*fold*) dengan proporsi kelas "
     "yang sama. Model dilatih pada empat fold dan divalidasi pada satu fold sisanya. Proses ini diulang lima kali "
     "sampai setiap fold pernah menjadi data validasi, lalu skornya dirata-ratakan. Dengan cara ini:")
bullets([
    "pemilihan hyperparameter **tidak menyentuh data uji**, sehingga data uji tetap menjadi penilaian akhir yang jujur;",
    "setiap kombinasi dinilai dari lima skor, sehingga diperoleh rata-rata dan **simpangan baku** yang menunjukkan "
    "seberapa besar skor bisa berubah hanya karena pembagian data.",
])
h3("4.3.3 Ruang pencarian (grid)")
table("Hyperparameter yang di-tuning", ["Hyperparameter", "Arti", "Nilai dicoba", "Pengaruh"], [
    ["n_estimators", "Jumlah pohon", "200, 400", "Lebih banyak pohon membuat hasil lebih stabil"],
    ["max_depth", "Kedalaman maksimum pohon", "6, 8, 10, 12, 15, None", "Makin kecil, pohon makin sederhana"],
    ["min_samples_leaf", "Data minimum di tiap daun", "1, 2, 4, 8", "Makin besar, aturan makin umum"],
    ["max_features", "Jumlah fitur yang dipertimbangkan di setiap split", "sqrt (≈4), 0,5 (≈10)", "Makin kecil, pohon makin beragam"],
], [3.2, 4.4, 3.4, 4.5])
para(f"Total ada 2 × 6 × 4 × 2 = **{M['n_combinations']} kombinasi**. Dengan 5 fold, model dilatih **"
     f"{M['n_combinations']*5} kali**. Metrik yang dioptimalkan adalah F1 macro.")
h3("4.3.4 Hasil GridSearch")
bcv, ccv = M["best_cv"], M["chosen_cv"]
bp = M["best_cv_params"]
para(f"Kombinasi dengan skor CV tertinggi adalah `max_depth={bp['max_depth']}`, `min_samples_leaf={bp['min_samples_leaf']}`, "
     f"`max_features={bp['max_features']}`, `n_estimators={bp['n_estimators']}`, dengan F1 validasi "
     f"**{n(bcv[0], 4)} ± {n(bcv[1], 4)}**. Kombinasi ini tetap memakai pohon tanpa batas kedalaman, dan gap "
     f"F1 latih–validasinya ≈ {n(bcv[2])}. Jadi, **jika hanya memilih skor CV tertinggi, overfitting tidak berkurang**. "
     "Selain itu, selisih skor di antara sepuluh kombinasi teratas hanya ≈0,01, jauh lebih kecil daripada "
     "simpangan baku antar fold (≈0,03). Secara statistik, kombinasi-kombinasi itu setara.")
g = figure(FIG / "03_grid_heatmap.png", "Heatmap hasil GridSearch (n_estimators=400): F1 validasi (kiri) dan gap latih–validasi (kanan)", 16)
para(f"{g} memperlihatkan *trade-off* antara akurasi dan *overfitting*. Pohon yang dalam dengan daun kecil "
     "(kanan atas) memberi F1 validasi tertinggi, tetapi gap-nya juga terbesar. Pohon yang dangkal "
     "(`max_depth=6`) atau daun besar (`min_samples_leaf=8`) memiliki gap kecil, tetapi model mulai *underfitting* "
     "(F1 validasi turun ke ≈0,66–0,71). Model yang baik ada di antara kedua ujung tersebut.")

h2("4.4 Pemilihan Model Final dengan Aturan One-Standard-Error")
para("Karena kombinasi teratas setara secara statistik, model final dipilih dengan **aturan one-standard-error "
     "(1-SE)** dari Hastie, Tibshirani, dan Friedman (2009). Prinsipnya: jika beberapa model sama baiknya, pilih "
     "yang paling sederhana, karena model sederhana lebih mungkin bekerja baik pada data baru. Langkahnya:")
numbered([
    f"Hitung batas = skor CV terbaik − simpangan bakunya = {n(bcv[0], 4)} − {n(bcv[1], 4)} = **{n(M['threshold_1se'], 4)}**.",
    f"Semua kombinasi dengan skor CV ≥ batas dianggap sama baiknya dengan yang terbaik. Ada **{M['n_candidates']} kandidat**.",
    "Dari kandidat tersebut, dipilih yang **gap latih–validasinya paling kecil**, yaitu yang paling sedikit menghafal data latih.",
])
cp = M["best_params"]
table("Perbandingan kombinasi skor CV tertinggi dan kombinasi terpilih (1-SE)",
      ["Kombinasi", "n_estimators", "max_depth", "min_samples_leaf", "max_features", "F1 validasi (CV)", "Gap latih–validasi"], [
    ["Skor CV tertinggi", bp["n_estimators"], str(bp["max_depth"]), bp["min_samples_leaf"], str(bp["max_features"]).replace(".", ","),
     f"{n(bcv[0], 4)} ± {n(bcv[1], 4)}", n(bcv[2], 4)],
    ["Terpilih (1-SE)", cp["n_estimators"], str(cp["max_depth"]), cp["min_samples_leaf"], str(cp["max_features"]),
     f"{n(ccv[0], 4)} ± {n(ccv[1], 4)}", n(ccv[2], 4)],
], [3, 2, 1.8, 2.3, 2, 2.6, 2], font=9.5)
para(f"Model terpilih membatasi kedalaman pohon sampai 10 tingkat dan mewajibkan minimal 2 data di setiap daun. "
     f"Gap latih–validasi turun dari {n(bcv[2])} menjadi {n(ccv[2])} (berkurang sekitar sepertiga), sedangkan F1 "
     f"validasi hanya turun {n(bcv[0]-ccv[0])}, masih di dalam simpangan baku CV.")

h2("4.5 Evaluasi Sebelum dan Sesudah Tuning")
h3("4.5.1 Ringkasan metrik pada data uji")
rows5 = [BASE, BESTCV, TUNED]
names = ["RF default (UTS)", "RF skor CV tertinggi", "RF tuned 1-SE (UAS)"]
table("Random Forest sebelum dan sesudah tuning (data uji 418 baris)",
      ["Model", "Train Acc", "Test Acc", "Precision", "Recall", "F1 macro", "Gap"],
      [[nm, n(r["Train Acc"]), n(r["Test Acc"]), n(r["Precision"]), n(r["Recall"]), n(r["F1"]), n(r["Gap"])] for nm, r in zip(names, rows5)],
      [4.2, 1.9, 1.9, 1.9, 1.9, 1.9, 1.8], font=10, bold_last=True)
g = figure(FIG / "02_perbandingan_model.png", "Akurasi latih, akurasi uji, dan F1 macro semua model", 16)
para("Analisis hasil:", indent=False)
bullets([
    f"**Overfitting berkurang.** Gap latih–uji Random Forest turun dari {n(BASE['Gap'])} menjadi {n(TUNED['Gap'])}. "
    f"Akurasi latih turun dari {pct(BASE['Train Acc'])} menjadi {pct(TUNED['Train Acc'])}, artinya model tidak lagi "
    "menghafal hampir seluruh data latih.",
    f"**Biaya akurasinya kecil.** Akurasi uji turun dari {pct(BASE['Test Acc'])} menjadi {pct(TUNED['Test Acc'])} dan "
    f"F1 macro dari {n(BASE['F1'])} menjadi {n(TUNED['F1'])}. Penurunan ≈0,02 ini masih di dalam simpangan baku CV "
    "(≈0,03). Data uji juga kecil: selisih tujuh prediksi benar saja sudah mengubah akurasi ≈1,7 poin.",
    f"**Skor CV tertinggi tidak menjamin hasil uji terbaik.** Model dengan skor CV tertinggi justru mendapat akurasi "
    f"uji {pct(BESTCV['Test Acc'])} dengan gap terbesar ({n(BESTCV['Gap'])}). Ini memperkuat alasan memakai aturan 1-SE.",
    "Model final dipilih karena **lebih seimbang**: generalisasinya lebih baik dengan akurasi yang setara secara "
    "statistik. Alasannya bukan karena skor ujinya paling tinggi.",
])
h3("4.5.2 Performa per kelas")
rb_, rt_ = M["report_base"], M["report_tuned"]
cls = ["Insufficient_Weight", "Normal_Weight", "Overweight_Level_I", "Overweight_Level_II", "Obesity_Type_I", "Obesity_Type_II", "Obesity_Type_III"]
table("Precision, recall, dan F1 per kelas", ["Kelas", "Jumlah uji", "Precision (default → tuned)", "Recall (default → tuned)", "F1 (default → tuned)"],
      [[c, int(rt_[c]["support"]), f"{n(rb_[c]['precision'])} → {n(rt_[c]['precision'])}", f"{n(rb_[c]['recall'])} → {n(rt_[c]['recall'])}",
        f"{n(rb_[c]['f1-score'])} → {n(rt_[c]['f1-score'])}"] for c in cls], [4.2, 1.9, 3.2, 3.1, 3.1], font=10)
figure(FIG / "05_f1_per_kelas.png", "F1-score per kelas sebelum dan sesudah tuning", 15)
para("Pola per kelas tetap sama seperti pada UTS. Kelas ekstrem paling mudah dikenali: Obesity_Type_III "
     f"(F1 {n(rt_['Obesity_Type_III']['f1-score'])}), Insufficient_Weight ({n(rt_['Insufficient_Weight']['f1-score'])}), "
     f"dan Obesity_Type_II ({n(rt_['Obesity_Type_II']['f1-score'])}). Kelas tengah paling sulit, terutama "
     f"Overweight_Level_II ({n(rt_['Overweight_Level_II']['f1-score'])}) dan Normal_Weight ({n(rt_['Normal_Weight']['f1-score'])}). "
     "Responden di kelas tengah memiliki kebiasaan hidup yang mirip, dan tanpa berat serta tinggi badan model sulit "
     "membedakannya. Overweight_Level_I justru sedikit membaik setelah tuning.")
h3("4.5.3 Confusion matrix dan jenis kesalahan")
figure(FIG / "04_confusion_matrix.png", "Confusion matrix Random Forest default (kiri) dan tuned 1-SE (kanan)", 16)
eb, et = M["errors_base"], M["errors_tuned"]
table("Jenis kesalahan prediksi pada data uji", ["Model", "Total salah", "Ke kelas bersebelahan", "Lompat > 1 tingkat"], [
    ["RF default (UTS)", eb["salah"], eb["bersebelahan"], eb["lompat > 1 tingkat"]],
    ["RF tuned 1-SE", et["salah"], et["bersebelahan"], et["lompat > 1 tingkat"]],
], [4.5, 3, 4, 4])
para(f"Model tuned membuat {et['salah']} kesalahan dari 418 data uji, {et['salah']-eb['salah']} lebih banyak daripada "
     f"model default. Namun komposisinya bergeser: kesalahan ke kelas bersebelahan naik dari {eb['bersebelahan']} ke "
     f"{et['bersebelahan']}, sedangkan kesalahan yang melompat lebih dari satu tingkat turun dari "
     f"{eb['lompat > 1 tingkat']} ke {et['lompat > 1 tingkat']}. Artinya, kesalahan model tuned cenderung lebih "
     "\"dekat\": jika salah, model lebih sering menebak kelas tetangganya daripada kelas yang jauh.")
h3("4.5.4 Fitur yang paling berpengaruh")
figure(FIG / "06_feature_importance.png", "Feature importance Random Forest tuned 1-SE", 12.5)
imp = list(M["importance"].items())
para(f"Fitur paling berpengaruh adalah `age` ({n(imp[0][1])}), disusul `gender` ({n(imp[1][1])}), "
     f"`family_history` ({n(imp[2][1])}), `diet_score` ({n(imp[3][1])}), dan `calc` ({n(imp[4][1])}). Fitur buatan "
     "`diet_score` masuk lima besar, jadi *feature engineering* berkontribusi. Riwayat keluarga dan pola makan "
     "sejalan dengan faktor risiko obesitas yang umum dikenal. Sebaliknya, `smoke` dan `mtrans_other` hampir tidak "
     "berpengaruh karena datanya sangat sedikit. Kontribusi `gender` perlu dibaca hati-hati karena pola gender pada "
     "kelas Obesity_Type_II/III kemungkinan artefak data sintetis.")
h2("4.6 Pengaruh BMI dan Gender (Skenario Pembanding)")
para("Eksperimen pembanding dari tahap UTS tetap relevan untuk membaca hasil di atas:")
table("Akurasi uji pada skenario pembanding (Random Forest default, hasil UTS)", ["Skenario", "Fitur", "Test Acc", "F1 macro"], [
    ["A (utama)", "19 fitur, tanpa height/weight/bmi", "0,778", "0,771"],
    ["A tanpa gender", "18 fitur", "0,732", "0,725"],
    ["B (dengan BMI)", "22 fitur, termasuk bmi", "0,993", "0,993"],
], [3.5, 6.5, 2.5, 2.5])
para("Skenario B mencapai ≈99% hanya karena label dibuat dari BMI (*target leakage*), sehingga tidak boleh dianggap "
     "sebagai kemampuan model. Tanpa `gender`, akurasi turun ≈4,5 poin. Penurunan ini konsisten dengan dugaan bahwa "
     "model ikut memanfaatkan pola gender yang timpang. Karena itu skenario A dengan gender tetap dipakai, dengan "
     "catatan keterbatasan tersebut.")

h2("4.7 Uji Sensitivitas: Apa yang Sebenarnya Dipelajari Model?")
SN = M["sensitivity"]
CLASS_ORDER = ["Insufficient_Weight", "Normal_Weight", "Overweight_Level_I", "Overweight_Level_II",
               "Obesity_Type_I", "Obesity_Type_II", "Obesity_Type_III"]
LABEL_ID = dict(zip(CLASS_ORDER, ["BB Kurang", "Normal", "Overweight I", "Overweight II", "Obesitas I", "Obesitas II", "Obesitas III"]))
SAYUR = SN["ganti_ob3"]["makan sayur 'Kadang'"][0]
SHORT = ["BB Kurang", "Normal", "Overweight I", "Overweight II", "Obesitas I", "Obesitas II", "Obesitas III"]
para("Akurasi ≈76% diukur pada data uji yang berasal dari dataset yang sama dengan data latih. Saat aplikasi "
     "dicoba dengan berbagai isian, prediksi ternyata sering jatuh ke kelas Normal atau BB Kurang, dan jawaban "
     "\"sering ngemil\" justru menghasilkan Normal, sedangkan \"kadang-kadang ngemil\" menghasilkan Obesitas I. "
     "Untuk mencari penyebabnya, dilakukan empat uji tambahan pada notebook UAS (bagian 5.4).")
h3("4.7.1 Asal data per kelas")
para("Baris yang semua jawaban kuesioner dan usianya berupa bilangan bulat kemungkinan besar berasal dari responden "
     "asli, sedangkan baris berdesimal adalah hasil SMOTE (lihat subbab 2.4).")
table("Asal data dan keragaman jawaban per kelas", ["Kelas", "Bulat (asli)", "Sintetis", "Kombinasi jawaban unik"],
      [[SHORT[i], str(SN["asal"][c]["bulat (asli)"]), str(SN["asal"][c]["sintetis"]), str(SN["asal"][c]["kombinasi jawaban unik"])]
       for i, c in enumerate(CLASS_ORDER)], [4.5, 3.5, 3.5, 4.5])
para("Kelas Normal seluruhnya berisi responden asli dengan 271 kombinasi jawaban berbeda. Sebaliknya, kelas "
     "**Obesitas III (324 baris) dikembangkan dari hanya 3 responden asli** dan hanya memiliki 17 kombinasi jawaban. "
     "Seluruh baris Obesitas III adalah perempuan berusia 18–26 tahun yang selalu makan sayur, makan tiga kali sehari, "
     "kadang ngemil, dan memakai transportasi umum.")
h3("4.7.2 Pola jawaban yang terbalik dengan logika kesehatan")
table("Jawaban \"ngemil di antara waktu makan\" (caec) per kelas", ["Kelas", "Tidak", "Kadang", "Sering", "Selalu"],
      [[SHORT[i]] + [str(SN["caec"][c][k]) for k in ["no", "Sometimes", "Frequently", "Always"]]
       for i, c in enumerate(CLASS_ORDER)], [4.5, 2.6, 2.6, 2.6, 2.6])
fr = sum(SN["caec"][c]["Frequently"] for c in CLASS_ORDER); fr_low = SN["caec"]["Insufficient_Weight"]["Frequently"] + SN["caec"]["Normal_Weight"]["Frequently"]
ob = CLASS_ORDER[4:]; ob_tot = sum(sum(SN["caec"][c].values()) for c in ob); ob_some = sum(SN["caec"][c]["Sometimes"] for c in ob)
para(f"Dari {fr} responden yang menjawab \"Sering\" ngemil, {fr_low} ({fr_low/fr:.0%}) berada di kelas BB Kurang atau "
     f"Normal. Sebaliknya, {ob_some} dari {ob_tot} responden kelas obesitas ({ob_some/ob_tot:.0%}) menjawab \"Kadang\". "
     "Model meniru pola ini apa adanya. Pada isian bawaan aplikasi, mengganti jawaban ngemil saja sudah mengubah hasil:")
gc = SN["ganti_caec"]
table("Prediksi isian bawaan aplikasi bila hanya jawaban ngemil diganti", ["Jawaban ngemil", "Prediksi", "Probabilitas"],
      [[lab, LABEL_ID[gc[k][0]], f"{gc[k][1]:.0%}"] for k, lab in
       [("no", "Tidak"), ("Sometimes", "Kadang (bawaan)"), ("Frequently", "Sering"), ("Always", "Selalu")]], [5, 6.5, 4])
para("Pola serupa terjadi pada fitur lain. Dari profil persis Obesitas III (prediksi Obesitas III, "
     f"{SN['ganti_ob3']['profil persis Obesitas III'][1]:.0%}), mengganti transportasi menjadi mobil menggeser prediksi "
     f"ke {LABEL_ID[SN['ganti_ob3']['naik mobil'][0]]}, dan mengganti frekuensi makan sayur menjadi \"kadang\" menggeser "
     f"prediksi ke {LABEL_ID[SAYUR]}.")
h3("4.7.3 Sebaran prediksi untuk isian acak")
figure(FIG / "07_uji_sensitivitas.png", "Pola jawaban ngemil per kelas (kiri) dan sebaran prediksi 20.000 isian acak dibandingkan proporsi data latih (kanan)", 16)
sa = SN["sebaran_acak"]
para(f"Untuk 20.000 isian acak, model memprediksi **Normal sebanyak {sa['Normal_Weight']['prediksi isian acak']:.0%}**, "
     f"padahal proporsinya di data latih hanya {sa['Normal_Weight']['proporsi di data latih']:.0%}. Obesitas III hampir "
     f"tidak pernah muncul ({sa['Obesity_Type_III']['prediksi isian acak']:.1%}), karena kelas obesitas hanya dikenali bila "
     "jawaban sangat mirip profil sintetisnya. Isian yang beragam lebih mirip responden asli, yang kebanyakan "
     "berada di kelas Normal.")
h3("4.7.4 Makna temuan")
para("Akurasi ≈76% hanya berlaku untuk data yang mirip dataset ini, bukan untuk masyarakat umum. Data uji ikut "
     "berisi salinan sintetis dari responden yang sama, sehingga skornya tampak baik walaupun model gagal pada "
     "isian yang berbeda dari pola tersebut. Model mempelajari **pola dataset, bukan hubungan sebab-akibat** "
     "antara kebiasaan dan berat badan. *Hyperparameter tuning* tidak dapat memperbaiki hal ini karena sumber "
     "masalahnya ada pada data. Temuan ini dicantumkan sebagai keterbatasan di aplikasi (penjelasan di bawah hasil "
     "prediksi dan di halaman Tentang).")

# ======================================================================= BAB V
bab(5, "DEPLOYMENT DENGAN STREAMLIT")
h2("5.1 Gambaran Aplikasi")
para("Model final diterapkan ke dalam aplikasi web menggunakan **Streamlit**, *framework* Python untuk membuat "
     "aplikasi data tanpa perlu menulis HTML atau JavaScript. Pengguna mengisi kuesioner kebiasaan makan dan "
     "aktivitas, lalu aplikasi menampilkan prediksi tingkat obesitas beserta probabilitas setiap kelas.")
h2("5.2 Alur Kerja Aplikasi")
numbered([
    "Pengguna mengisi 14 pertanyaan kuesioner (data diri, pola makan, aktivitas). Jawaban ditampilkan dalam bahasa "
    "Indonesia (misalnya \"Kadang\", \"1-2 hari\"), lalu diubah ke kode aslinya di belakang layar.",
    "Jawaban diproses oleh fungsi `to_features_A()` dari `obesity_features.py`: encoding dan *feature engineering* "
    "yang **sama persis** dengan data latih, sehingga menghasilkan 19 fitur skenario A.",
    "Model `rf_obesity_tuned.joblib` dimuat sekali (di-*cache*), lalu menghitung `predict_proba` untuk ketujuh kelas.",
    "Kelas dengan probabilitas tertinggi ditampilkan sebagai hasil, disertai grafik probabilitas semua kelas.",
    "Tinggi dan berat badan **opsional** dan hanya dipakai untuk menghitung BMI sebagai pembanding (rumus WHO). "
    "Keduanya tidak masuk ke model, sesuai keputusan skenario A.",
])
h2("5.3 Struktur Proyek")
table("Struktur file proyek", ["File / folder", "Isi"], [
    ["Data_Preparation_Obesity.ipynb", "Notebook persiapan data (tahap UTS)"],
    ["Modelling_Evaluation_Obesity.ipynb", "Notebook modelling dan evaluasi (tahap UTS)"],
    ["UAS_Tuning_Deployment_Obesity.ipynb", "Notebook UAS: tuning, evaluasi, penyimpanan model, pembuatan app.py"],
    ["obesity_features.py", "Fungsi cleaning, encoding, dan feature engineering (dipakai notebook dan aplikasi)"],
    ["app.py", "Aplikasi Streamlit (3 halaman: Prediksi, Performa Model, Tentang)"],
    ["model/rf_obesity_tuned.joblib", "Model Random Forest final + daftar fitur + nama kelas"],
    ["model/metrics.json", "Metrik evaluasi yang ditampilkan di aplikasi"],
    ["data/", "Dataset CSV asli dari UCI"],
    ["figures/", "Grafik evaluasi dan screenshot aplikasi"],
    ["requirements.txt", "Daftar library untuk menjalankan aplikasi"],
], [6.5, 9])
h2("5.4 Cara Menjalankan")
para("Aplikasi dijalankan secara lokal dengan perintah berikut di folder proyek:", indent=False)
for cmd in ["pip install -r requirements.txt", "streamlit run app.py"]:
    p = doc.add_paragraph(); p.paragraph_format.left_indent = Cm(1); p.paragraph_format.space_after = Pt(2)
    r = p.add_run(cmd); r.font.name = "Consolas"; r.font.size = Pt(10.5)
para("Setelah itu aplikasi terbuka di peramban pada alamat `http://localhost:8501`.")
h2("5.5 Deployment Online")
para("Agar dapat diakses tanpa instalasi, aplikasi di-*deploy* ke **Streamlit Community Cloud**. Kode sumber disimpan "
     "di GitHub, lalu Streamlit Community Cloud membaca repositori tersebut, memasang library dari `requirements.txt`, "
     "dan menjalankan `app.py`. Setiap ada perubahan yang di-*push* ke GitHub, aplikasi otomatis diperbarui. Versi "
     "scikit-learn dikunci (1.10.0) agar model yang disimpan dimuat dengan versi yang sama seperti saat pelatihan.")
table("Tautan proyek", ["Keterangan", "Tautan"], [
    ["Aplikasi (online)", "https://projectmlobesitas.streamlit.app/"],
    ["Kode sumber (GitHub)", "https://github.com/RZchive/Project_ML_Obesitas"],
], [4.5, 11])
h2("5.6 Tampilan Aplikasi")
figure(FIG / "app_01_form.png", "Halaman Prediksi: form kuesioner", 15.5)
para("Form dibagi menjadi tiga kolom: data diri, pola makan, dan aktivitas. Pertanyaan berskala memakai *slider* "
     "dengan label yang mudah dipahami, dan pertanyaan kategori memakai pilihan atau *dropdown*. Rentang usia "
     "dibatasi 14–61 tahun sesuai rentang data latih.")
figure(FIG / "app_02_hasil.png", "Hasil prediksi dan probabilitas tiap kelas", 15.5)
para("Pada uji coba dengan isian bawaan (perempuan, 21 tahun, ada riwayat keluarga, sering makan tinggi kalori, "
     "kadang ngemil, olahraga 1–2 hari per minggu), model memprediksi **Obesitas Tipe I** dengan probabilitas 56%, "
     "disusul Overweight Level II (17%) dan Overweight Level I (16%). Grafik probabilitas membantu pengguna melihat bahwa prediksi tidak mutlak. "
     "BMI dari tinggi dan berat yang diisi ditampilkan terpisah sebagai pembanding, dan peringatan di bagian bawah "
     "menegaskan bahwa hasil ini bukan diagnosis medis.")
figure(FIG / "app_03_performa.png", "Halaman Performa Model", 15.5)
para("Halaman Performa Model menampilkan metrik utama model final, tabel perbandingan semua model, hyperparameter "
     "terpilih, dan grafik evaluasi, sehingga pengguna dapat menilai seberapa jauh hasil prediksi dapat dipercaya.")
figure(FIG / "app_04_tentang.png", "Halaman Tentang", 15.5)
h2("5.7 Pengujian Aplikasi")
table("Hasil pengujian fungsional aplikasi", ["No", "Skenario uji", "Hasil yang diharapkan", "Hasil"], [
    ["1", "Membuka aplikasi", "Form kuesioner tampil dengan nilai bawaan", "Sesuai"],
    ["2", "Menekan tombol Prediksi", "Kelas prediksi dan grafik probabilitas 7 kelas tampil", "Sesuai"],
    ["3", "Mengisi tinggi & berat (opsional)", "BMI dan kategorinya tampil terpisah, prediksi model tidak berubah", "Sesuai"],
    ["4", "Membuka halaman Performa Model", "Metrik, tabel, dan grafik tampil", "Sesuai"],
    ["5", "Membuka halaman Tentang", "Informasi dataset, metode, dan keterbatasan tampil", "Sesuai"],
    ["6", "Konsistensi model", "Model yang dimuat ulang memberi prediksi identik dengan notebook", "Sesuai (diuji di notebook)"],
    ["7", "Akses versi online", "Aplikasi di projectmlobesitas.streamlit.app terbuka dan memberi prediksi yang sama dengan versi lokal", "Sesuai"],
], [1, 4.5, 6.5, 3.5])

# ======================================================================= BAB VI
bab(6, "PENUTUP")
h2("6.1 Kesimpulan")
numbered([
    "Dataset obesitas UCI layak dipakai setelah dibersihkan: 24 duplikat dihapus, fitur kuesioner yang berdesimal "
    "dibulatkan, dan kategori langka digabung, sehingga tersisa 2.087 baris. Dataset ini sekitar 77% sintetis dan "
    "labelnya ditentukan dari BMI, sehingga berat, tinggi, dan BMI tidak boleh dipakai sebagai fitur.",
    f"Hanya dari kebiasaan hidup dan data diri (19 fitur), Random Forest mampu memprediksi tujuh tingkat obesitas "
    f"dengan akurasi ≈{pct(TUNED['Test Acc'], 0)}, jauh di atas tebakan acak (≈14%) dan Logistic Regression (≈58%).",
    f"*Hyperparameter tuning* dengan GridSearchCV ({M['n_combinations']} kombinasi × 5 fold) menunjukkan bahwa "
    "memilih skor CV tertinggi saja tidak mengurangi *overfitting*. Dengan aturan *one-standard-error*, dipilih "
    f"model `max_depth=10` dan `min_samples_leaf=2` yang menurunkan gap latih–uji dari {n(BASE['Gap'])} menjadi "
    f"{n(TUNED['Gap'])}. Akurasi uji turun dari {pct(BASE['Test Acc'])} ke {pct(TUNED['Test Acc'])}, masih di dalam "
    "ketidakpastian cross-validation, dan kesalahan yang melompat jauh berkurang.",
    "Fitur paling berpengaruh adalah usia, jenis kelamin, riwayat keluarga, `diet_score`, dan konsumsi alkohol. "
    "Kelas ekstrem mudah dikenali, sedangkan Normal_Weight dan Overweight_Level_II paling sering tertukar.",
    "Uji sensitivitas menunjukkan bahwa model mempelajari pola dataset, bukan hubungan sebab-akibat. Kelas obesitas "
    "hampir seluruhnya data sintetis dari sedikit responden asli (Obesitas III hanya dari 3 orang), sehingga untuk "
    "isian acak model paling sering memprediksi Normal, dan beberapa pola terbalik dengan logika kesehatan "
    "(responden yang sering ngemil justru banyak di kelas Normal).",
    "Model final berhasil diterapkan ke aplikasi Streamlit dengan tiga halaman (Prediksi, Performa Model, Tentang). "
    "Aplikasi memproses input dengan fungsi yang sama dengan data latih, lolos semua skenario uji fungsional, dan "
    "sudah dapat diakses online di https://projectmlobesitas.streamlit.app/.",
])
h2("6.2 Saran")
numbered([
    "Menguji model pada data asli (bukan sintetis), terutama data responden Indonesia, agar hasilnya lebih "
    "mencerminkan kondisi nyata. Untuk pelatihan, sebaiknya dipakai hanya responden asli, atau data sintetis "
    "dipisahkan dari data uji agar skor evaluasi tidak terlalu optimis.",
    "Mencoba algoritma *boosting* (misalnya XGBoost atau LightGBM) atau pendekatan klasifikasi ordinal, karena "
    "kelas target memiliki urutan.",
    "Menggabungkan kelas yang paling sering tertukar (misalnya Overweight I dan II) jika aplikasi hanya perlu "
    "memberi tingkat risiko secara umum.",
    "Menambahkan penjelasan per prediksi (misalnya SHAP) di aplikasi agar pengguna tahu kebiasaan mana yang paling "
    "mendorong hasil prediksinya.",
])

# ======================================================================= PUSTAKA
p = doc.add_heading("DAFTAR PUSTAKA", level=1)
refs = [
    "Breiman, L. (2001). Random forests. *Machine Learning*, 45(1), 5–32.",
    "Hastie, T., Tibshirani, R., & Friedman, J. (2009). *The Elements of Statistical Learning: Data Mining, "
    "Inference, and Prediction* (2nd ed.). Springer.",
    "Kementerian Kesehatan RI. (2018). *Hasil Utama Riset Kesehatan Dasar (Riskesdas) 2018*. Badan Penelitian dan "
    "Pengembangan Kesehatan.",
    "Palechor, F. M., & de la Hoz Manotas, A. (2019). Dataset for estimation of obesity levels based on eating "
    "habits and physical condition in individuals from Colombia, Peru and Mexico. *Data in Brief*, 25, 104344.",
    "Pedregosa, F., et al. (2011). Scikit-learn: Machine learning in Python. *Journal of Machine Learning "
    "Research*, 12, 2825–2830.",
    "Streamlit Inc. (2024). *Streamlit documentation*. https://docs.streamlit.io",
    "UCI Machine Learning Repository. (2019). *Estimation of obesity levels based on eating habits and physical "
    "condition* [Dataset]. https://doi.org/10.24432/C5H31Z",
    "World Health Organization. (2024). *Obesity and overweight* [Fact sheet]. "
    "https://www.who.int/news-room/fact-sheets/detail/obesity-and-overweight",
]
for ref in refs:
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.left_indent = Cm(1.25); p.paragraph_format.first_line_indent = Cm(-1.25)
    add_runs(p, ref)

out = ROOT / "laporan" / "Laporan_UAS_ML_Obesitas_Owen.docx"
doc.save(out)
print("saved", out)
