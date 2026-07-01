from __future__ import annotations

from copy import deepcopy
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor

BASE_DIR = Path(__file__).resolve().parent
TEMPLATE = Path('/mnt/data/New_Template_Jurnal_JITK_Nusa_Mandiri_V12 No 1 August 2026.docx')
OUT_DOCX = BASE_DIR / 'docs' / 'laporan_uas_klasifikasi_breast_cancer.docx'
FIG_DIR = BASE_DIR / 'outputs' / 'figures'
TABLE_DIR = BASE_DIR / 'outputs' / 'tables'
MEDIA_DIR = Path('/mnt/data/_template_media/word/media')


def clear_body_preserve_first_sectpr(doc: Document) -> None:
    body = doc._body._element
    sectprs = body.xpath('.//w:sectPr')
    sectpr = deepcopy(sectprs[0]) if sectprs else deepcopy(body.xpath('./w:sectPr')[0])
    # ensure first section is one column
    for cols in sectpr.xpath('./w:cols'):
        sectpr.remove(cols)
    for child in list(body):
        body.remove(child)
    body.append(sectpr)


def set_margins(section) -> None:
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(2.5)
    section.header_distance = Cm(1.25)
    section.footer_distance = Cm(0.7)


def set_columns(section, num_cols: int = 1, space_twips: int = 432) -> None:
    sectPr = section._sectPr
    cols = sectPr.xpath('./w:cols')
    if cols:
        cols = cols[0]
        for child in list(cols):
            cols.remove(child)
    else:
        cols = OxmlElement('w:cols')
        sectPr.append(cols)
    cols.set(qn('w:num'), str(num_cols))
    if num_cols > 1:
        cols.set(qn('w:space'), str(space_twips))
    else:
        cols.set(qn('w:space'), '0')


def set_cell_shading(cell, fill: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = tcPr.find(qn('w:shd'))
    if shd is None:
        shd = OxmlElement('w:shd')
        tcPr.append(shd)
    shd.set(qn('w:fill'), fill)


def set_cell_text(cell, text: str, bold: bool = False, size: float = 8.0) -> None:
    cell.text = ''
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(str(text))
    run.bold = bold
    run.font.name = 'Cambria'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), 'Cambria')
    run.font.size = Pt(size)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def set_table_borders(table) -> None:
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = tblPr.first_child_found_in('w:tblBorders')
    if borders is None:
        borders = OxmlElement('w:tblBorders')
        tblPr.append(borders)
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        tag = 'w:{}'.format(edge)
        element = borders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            borders.append(element)
        element.set(qn('w:val'), 'single')
        element.set(qn('w:sz'), '4')
        element.set(qn('w:space'), '0')
        element.set(qn('w:color'), 'BFBFBF')


def set_fixed_table_layout(table, widths_in: list[float] | None = None) -> None:
    """Make a table fit inside a two-column journal layout."""
    tbl = table._tbl
    tblPr = tbl.tblPr
    layout = tblPr.first_child_found_in('w:tblLayout')
    if layout is None:
        layout = OxmlElement('w:tblLayout')
        tblPr.append(layout)
    layout.set(qn('w:type'), 'fixed')
    if widths_in:
        total = int(sum(widths_in) * 1440)
        tblW = tblPr.first_child_found_in('w:tblW')
        if tblW is None:
            tblW = OxmlElement('w:tblW')
            tblPr.append(tblW)
        tblW.set(qn('w:type'), 'dxa')
        tblW.set(qn('w:w'), str(total))
        for row in table.rows:
            for i, cell in enumerate(row.cells):
                width = Inches(widths_in[min(i, len(widths_in)-1)])
                cell.width = width
                tcPr = cell._tc.get_or_add_tcPr()
                tcW = tcPr.find(qn('w:tcW'))
                if tcW is None:
                    tcW = OxmlElement('w:tcW')
                    tcPr.append(tcW)
                tcW.set(qn('w:type'), 'dxa')
                tcW.set(qn('w:w'), str(int(widths_in[min(i, len(widths_in)-1)] * 1440)))


def add_run(paragraph, text: str, bold: bool = False, italic: bool = False, size: float = 10.0):
    run = paragraph.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.name = 'Cambria'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), 'Cambria')
    run.font.size = Pt(size)
    return run


def add_paragraph(doc: Document, text: str = '', align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line: bool = True, space_after: float = 2.0):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    if first_line:
        p.paragraph_format.first_line_indent = Cm(0.6)
    if text:
        add_run(p, text)
    return p


def add_heading(doc: Document, text: str):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)
    r = add_run(p, text.upper(), bold=True, size=10)
    return p


def add_subheading(doc: Document, text: str):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    r = add_run(p, text, bold=True, size=10)
    return p


def add_caption(doc: Document, text: str, source: str | None = None):
    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.space_before = Pt(2)
    cap.paragraph_format.space_after = Pt(0)
    add_run(cap, text, size=9)
    if source:
        src = doc.add_paragraph()
        src.alignment = WD_ALIGN_PARAGRAPH.CENTER
        src.paragraph_format.space_after = Pt(4)
        add_run(src, f'Sumber: {source}', size=8)


def add_image(doc: Document, path: Path, width_in: float, caption: str):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(1)
    run = p.add_run()
    run.add_picture(str(path), width=Inches(width_in))
    add_caption(doc, caption, 'Hasil penelitian, 2026')


def add_simple_table(doc: Document, caption: str, headers: list[str], rows: list[list], source: str = 'Hasil penelitian, 2026', font_size: float = 7.0, widths_in: list[float] | None = None):
    add_caption(doc, caption)
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders(table)
    set_fixed_table_layout(table, widths_in)
    for i, h in enumerate(headers):
        set_cell_text(table.rows[0].cells[i], h, bold=True, size=font_size)
        set_cell_shading(table.rows[0].cells[i], 'EDEDED')
    if widths_in:
        set_fixed_table_layout(table, widths_in)
    for row in rows:
        cells = table.add_row().cells
        for i, val in enumerate(row):
            set_cell_text(cells[i], val, bold=False, size=font_size)
        if widths_in:
            set_fixed_table_layout(table, widths_in)
    src = doc.add_paragraph()
    src.alignment = WD_ALIGN_PARAGRAPH.CENTER
    src.paragraph_format.space_after = Pt(4)
    add_run(src, f'Sumber: {source}', size=8)


def add_reference(doc: Document, idx: int, text: str):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.first_line_indent = Cm(-0.6)
    p.paragraph_format.left_indent = Cm(0.6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.0
    add_run(p, f'[{idx}] ', size=8.5)
    add_run(p, text, size=8.5)


def format_default_styles(doc: Document) -> None:
    for style_name in ['Normal', 'normal']:
        try:
            style = doc.styles[style_name]
            style.font.name = 'Cambria'
            style._element.rPr.rFonts.set(qn('w:eastAsia'), 'Cambria')
            style.font.size = Pt(10)
        except Exception:
            pass


def build_report() -> None:
    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    doc = Document(str(TEMPLATE))
    clear_body_preserve_first_sectpr(doc)
    format_default_styles(doc)
    for section in doc.sections:
        set_margins(section)
        set_columns(section, 1)

    # Title block
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_after = Pt(10)
    tr = add_run(title, 'PERBANDINGAN ALGORITMA KLASIFIKASI PADA DATASET BREAST CANCER WISCONSIN DIAGNOSTIC', bold=True, size=14)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_run(p, 'Nama Mahasiswa', bold=True, size=10)
    add_run(p, '1*', bold=True, size=8)
    add_run(p, '; Dosen Pengampu: Dr. Tukiyat, M.Si', bold=True, size=10)

    for line in [
        'Program Studi Magister Teknik Informatika1',
        'Universitas Nusa Mandiri, Jakarta, Indonesia1',
        'E-mail: nama.mahasiswa@email.com1*',
        '',
        '(*) Corresponding Author',
        '(Paper UAS Mata Kuliah Big Data and Visualization)',
    ]:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        add_run(p, line, size=10)

    # CC license text using media from template if available
    cc = MEDIA_DIR / 'image5.png'
    if cc.exists():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run()
        run.add_picture(str(cc), width=Inches(1.0))
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(6)
    add_run(p, 'Artikel ini disusun untuk keperluan UAS dan mengikuti format template JITK.', size=8.5)

    abstract = (
        'Penelitian ini melakukan analisis klasifikasi pada dataset publik Breast Cancer Wisconsin Diagnostic untuk membandingkan kinerja beberapa algoritma machine learning dalam membedakan diagnosis benign dan malignant. Dataset berasal dari UCI Machine Learning Repository dan berisi 569 sampel dengan 30 fitur numerik hasil ekstraksi karakteristik inti sel. Tahapan penelitian meliputi pengumpulan data, pemeriksaan kualitas data, preprocessing, eksplorasi data, visualisasi, pembangunan model, evaluasi, dan interpretasi hasil melalui aplikasi Python berbasis Streamlit. Empat model diuji, yaitu Logistic Regression, K-Nearest Neighbor, Support Vector Machine, dan Random Forest. Data dibagi menjadi 80% data latih dan 20% data uji dengan stratified split. Evaluasi difokuskan pada accuracy, precision, recall, F1-score kelas malignant, ROC-AUC, serta confusion matrix. Hasil pengujian menunjukkan bahwa Support Vector Machine memperoleh kinerja terbaik berdasarkan F1-score malignant sebesar 0,9762 dengan accuracy 0,9825, recall malignant 0,9762, dan ROC-AUC 0,9954. Temuan ini menunjukkan bahwa model klasifikasi dapat digunakan sebagai alat bantu analisis data, namun tetap perlu validasi eksternal sebelum digunakan dalam konteks keputusan klinis.'
    )
    p = add_paragraph(doc, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line=False)
    add_run(p, 'Abstract-', bold=True, italic=True)
    add_run(p, abstract, italic=True)

    p = add_paragraph(doc, align=WD_ALIGN_PARAGRAPH.LEFT, first_line=False)
    add_run(p, 'Keywords: ', bold=True, italic=True)
    add_run(p, 'breast cancer wisconsin, klasifikasi, logistic regression, random forest, support vector machine.', italic=True)

    intisari = (
        'Artikel ini menyajikan kajian analisis data berbasis klasifikasi untuk membandingkan performa beberapa algoritma pada dataset Breast Cancer Wisconsin Diagnostic. Masalah yang dibahas adalah bagaimana membangun model yang mampu mengklasifikasikan sampel tumor menjadi benign atau malignant berdasarkan fitur numerik dari citra fine needle aspirate. Dataset publik dari UCI digunakan karena dapat diverifikasi, memiliki label yang jelas, dan sesuai dengan topik kelompok 2, yaitu classification. Proses analisis dilakukan menggunakan Python dan divisualisasikan dalam aplikasi Streamlit. Model yang dibandingkan meliputi Logistic Regression, K-Nearest Neighbor, Support Vector Machine, dan Random Forest. Hasil menunjukkan bahwa Support Vector Machine menjadi model terbaik pada pembagian data 80:20 dengan accuracy 98,25%, precision malignant 97,62%, recall malignant 97,62%, F1-score malignant 97,62%, dan ROC-AUC 99,54%. Random Forest memiliki ROC-AUC paling tinggi, tetapi recall malignant lebih rendah sehingga berpotensi melewatkan lebih banyak kasus malignant. Rekomendasi utama adalah menggunakan metrik recall dan F1-score kelas malignant sebagai pertimbangan utama, disertai validasi lanjutan pada data eksternal.'
    )
    p = add_paragraph(doc, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line=False)
    add_run(p, 'Intisari-', bold=True)
    add_run(p, intisari)

    p = add_paragraph(doc, align=WD_ALIGN_PARAGRAPH.LEFT, first_line=False)
    add_run(p, 'Kata Kunci: ', bold=True, italic=True)
    add_run(p, 'breast cancer wisconsin, klasifikasi, machine learning, random forest, support vector machine.', italic=True)

    # Start two-column body
    sec = doc.add_section(WD_SECTION.CONTINUOUS)
    set_margins(sec)
    set_columns(sec, 2)

    add_heading(doc, 'Pendahuluan')
    paragraphs_intro = [
        'Pemanfaatan big data dan visualisasi data semakin penting dalam pengambilan keputusan karena organisasi tidak hanya membutuhkan data yang tersimpan, tetapi juga membutuhkan analisis yang dapat menjelaskan pola, memprediksi kejadian, dan mendukung rekomendasi. Pada konteks kesehatan, data numerik yang berasal dari pemeriksaan laboratorium atau citra medis dapat dianalisis dengan pendekatan data mining untuk membantu melihat pola klasifikasi. Walaupun keputusan akhir tetap berada pada tenaga profesional, model machine learning dapat memberikan gambaran awal mengenai karakteristik data, faktor yang berpengaruh, dan potensi kesalahan klasifikasi yang perlu diwaspadai.',
        'Topik yang dipilih dalam tugas ini adalah klasifikasi sesuai pembagian kelompok 2. Klasifikasi merupakan proses membangun model dari data berlabel untuk memetakan setiap observasi ke dalam kelas tertentu. Berbeda dengan prediksi numerik atau clustering, klasifikasi memiliki target kategorikal sehingga evaluasi model harus memperhatikan kemampuan membedakan kelas. Pada studi ini, kelas yang dianalisis adalah benign dan malignant. Kelas malignant ditetapkan sebagai kelas positif karena kesalahan false negative pada kelas tersebut lebih kritis dibandingkan kesalahan lainnya.',
        'Dataset Breast Cancer Wisconsin Diagnostic dipilih karena merupakan dataset publik yang dapat diverifikasi melalui UCI Machine Learning Repository. Dataset ini memuat fitur-fitur nyata hasil ekstraksi citra fine needle aspirate, antara lain radius, texture, perimeter, area, smoothness, compactness, concavity, concave points, symmetry, dan fractal dimension. UCI mencatat bahwa dataset ini memiliki 569 instance, 30 fitur, karakteristik multivariate, dan tugas associated task berupa classification [1]. Dokumentasi scikit-learn juga menyediakan salinan dataset yang sama dengan 212 sampel malignant dan 357 sampel benign [2].',
        'Beberapa penelitian terdahulu menunjukkan bahwa dataset WDBC sering digunakan untuk mengevaluasi algoritma klasifikasi. Agarap membandingkan beberapa algoritma machine learning pada dataset WDBC dan melaporkan bahwa sebagian besar model mampu mencapai akurasi tinggi [3]. Karatza dkk. menekankan pentingnya interpretabilitas model pada diagnosis kanker payudara karena performa tinggi perlu disertai penjelasan yang dapat dipahami [4]. Hal ini relevan dengan tugas UAS karena model tidak hanya dibangun, tetapi juga perlu dievaluasi, divisualisasikan, dan diinterpretasikan.',
        'Berdasarkan latar belakang tersebut, tujuan penelitian ini adalah membangun aplikasi analisis klasifikasi menggunakan Python dan framework Streamlit, melakukan eksplorasi data, membandingkan minimal dua algoritma klasifikasi, serta menyusun rekomendasi berdasarkan hasil evaluasi. Agar perbandingan lebih komprehensif, penelitian ini menggunakan empat algoritma, yaitu Logistic Regression, K-Nearest Neighbor, Support Vector Machine, dan Random Forest. Hasil akhir disajikan dalam bentuk paper dan file program terpisah sehingga dapat direproduksi kembali.'
    ]
    for t in paragraphs_intro:
        add_paragraph(doc, t)

    add_heading(doc, 'Metode Penelitian')
    add_subheading(doc, 'Sumber Data dan Variabel')
    method_paras = [
        'Data yang digunakan adalah Breast Cancer Wisconsin Diagnostic dari UCI Machine Learning Repository. Dataset diakses melalui paket scikit-learn untuk memastikan struktur data konsisten dan mudah direproduksi. Salinan dataset juga disimpan dalam file CSV pada folder data agar aplikasi Streamlit dapat dijalankan tanpa mengunduh data ulang. Seluruh fitur bersifat numerik dan tidak terdapat missing value, sehingga fokus preprocessing diarahkan pada pengubahan label target, pembagian data, dan standardisasi fitur.',
        'Target asli pada scikit-learn menggunakan 0 untuk malignant dan 1 untuk benign. Dalam penelitian ini target diubah menjadi target_malignant dengan nilai 1 untuk malignant dan 0 untuk benign. Pengubahan ini dilakukan agar precision, recall, dan F1-score dapat dibaca langsung sebagai kinerja model terhadap kelas malignant. Dengan demikian, interpretasi hasil menjadi lebih sesuai dengan tujuan klasifikasi pada konteks kesehatan.'
    ]
    for t in method_paras:
        add_paragraph(doc, t)

    # Table 1 summary
    summary = pd.read_csv(TABLE_DIR / 'ringkasan_dataset.csv').iloc[0]
    add_simple_table(
        doc,
        'Tabel 1. Ringkasan Dataset Breast Cancer Wisconsin Diagnostic',
        ['Komponen', 'Nilai'],
        [
            ['Jumlah sampel', int(summary['jumlah_baris'])],
            ['Jumlah fitur numerik', int(summary['jumlah_fitur_numerik'])],
            ['Missing value total', int(summary['missing_value_total'])],
            ['Sampel malignant', int(summary['kelas_malignant'])],
            ['Sampel benign', int(summary['kelas_benign'])],
        ],
        font_size=8,
        widths_in=[1.70, 0.85],
    )

    add_subheading(doc, 'Preprocessing dan Pembagian Data')
    for t in [
        'Tahap preprocessing dimulai dengan pemeriksaan tipe data, jumlah baris, jumlah kolom, distribusi target, dan missing value. Karena seluruh fitur berupa numerik dan tidak ada nilai hilang, tidak dilakukan imputasi. Langkah berikutnya adalah memisahkan fitur X dan target y, kemudian membagi data menjadi 80% data latih dan 20% data uji dengan stratified split. Stratifikasi digunakan agar proporsi kelas malignant dan benign pada data latih serta data uji tetap seimbang secara relatif.',
        'StandardScaler diterapkan pada Logistic Regression, KNN, dan SVM karena ketiga model tersebut sensitif terhadap perbedaan skala fitur. Sebaliknya, Random Forest tidak diberi scaler karena algoritma berbasis pohon keputusan tidak bergantung pada jarak Euclidean atau besaran koefisien linier. Pendekatan pipeline digunakan agar proses scaling hanya dipelajari dari data latih dan diterapkan secara konsisten pada data uji, sehingga risiko data leakage dapat dikurangi.',
    ]:
        add_paragraph(doc, t)

    add_subheading(doc, 'Model dan Metrik Evaluasi')
    for t in [
        'Model pertama adalah Logistic Regression, yaitu model linier untuk klasifikasi biner yang menghasilkan probabilitas kelas berdasarkan kombinasi fitur. Model kedua adalah K-Nearest Neighbor, yaitu algoritma berbasis kedekatan jarak antarobservasi. Model ketiga adalah Support Vector Machine dengan kernel RBF yang bertujuan mencari pemisah antar kelas pada ruang fitur yang lebih fleksibel. Model keempat adalah Random Forest, yaitu ensemble dari banyak pohon keputusan yang menggunakan pemilihan sampel dan fitur secara acak untuk meningkatkan stabilitas prediksi.',
        'Evaluasi dilakukan menggunakan accuracy, precision, recall, F1-score, ROC-AUC, confusion matrix, dan validasi silang 5-fold. Accuracy menggambarkan proporsi prediksi benar secara umum. Precision malignant menunjukkan proporsi prediksi malignant yang benar-benar malignant. Recall malignant menunjukkan kemampuan model menemukan sampel malignant. F1-score menggabungkan precision dan recall sehingga cocok ketika ada kepentingan untuk menyeimbangkan kesalahan false positive dan false negative. ROC-AUC digunakan untuk melihat kemampuan diskriminasi model pada berbagai threshold probabilitas.',
        'Formula evaluasi yang digunakan adalah Accuracy = (TP + TN) / (TP + TN + FP + FN), Precision = TP / (TP + FP), Recall = TP / (TP + FN), dan F1-score = 2 x Precision x Recall / (Precision + Recall). Pada formula tersebut, TP adalah malignant yang diprediksi malignant, FN adalah malignant yang diprediksi benign, FP adalah benign yang diprediksi malignant, dan TN adalah benign yang diprediksi benign.',
        'Seluruh proses analisis dikembangkan dalam aplikasi Streamlit. Aplikasi berisi halaman dataset dan EDA, preprocessing, perbandingan model, simulasi prediksi, serta interpretasi dan rekomendasi. Dengan framework ini, pengguna dapat melihat tabel hasil, grafik distribusi, visualisasi PCA, ROC curve, confusion matrix, dan contoh prediksi secara interaktif.'
    ]:
        add_paragraph(doc, t)

    add_heading(doc, 'Hasil dan Pembahasan')
    add_subheading(doc, 'Eksplorasi Data')
    for t in [
        'Hasil pemeriksaan awal menunjukkan bahwa dataset memiliki 569 baris dan 30 fitur numerik. Tidak ditemukan missing value sehingga dataset dapat langsung digunakan setelah encoding target. Distribusi kelas terdiri dari 212 sampel malignant dan 357 sampel benign. Jumlah kelas benign lebih banyak, tetapi perbedaannya tidak terlalu ekstrem sehingga model masih dapat dilatih dengan stratified split dan class_weight pada beberapa model.',
        'Gambar 1 memperlihatkan distribusi kelas diagnosis. Proporsi kelas yang tidak sepenuhnya seimbang menjadi alasan mengapa evaluasi tidak hanya menggunakan accuracy. Apabila hanya memperhatikan accuracy, model dapat terlihat baik meskipun gagal mendeteksi sebagian sampel malignant. Oleh karena itu, recall dan F1-score malignant menjadi indikator penting dalam pembahasan.',
    ]:
        add_paragraph(doc, t)
    add_image(doc, FIG_DIR / 'gambar_1_distribusi_kelas.png', 2.85, 'Gambar 1. Distribusi kelas diagnosis')

    for t in [
        'Analisis korelasi menunjukkan bahwa beberapa fitur yang berhubungan dengan ukuran dan bentuk inti sel memiliki hubungan tinggi dengan target malignant. Fitur worst concave points, worst perimeter, mean concave points, worst radius, dan mean perimeter termasuk fitur dengan korelasi paling kuat. Temuan ini mendukung intuisi bahwa karakteristik kontur, area, dan perimeter inti sel dapat membantu membedakan pola benign dan malignant.',
    ]:
        add_paragraph(doc, t)

    corr_tbl = pd.read_csv(TABLE_DIR / 'top_korelasi_fitur.csv').head(6)
    add_simple_table(
        doc,
        'Tabel 2. Enam Fitur dengan Korelasi Tertinggi terhadap Target Malignant',
        ['Fitur', 'Korelasi'],
        [[r['fitur'], f"{r['korelasi_dengan_malignant']:.4f}"] for _, r in corr_tbl.iterrows()],
        font_size=7.3,
        widths_in=[1.75, 0.80],
    )

    add_image(doc, FIG_DIR / 'gambar_4_pca.png', 2.85, 'Gambar 2. Visualisasi PCA dua dimensi')
    add_paragraph(doc, 'Visualisasi PCA pada Gambar 2 memperlihatkan adanya kecenderungan pemisahan antara kelas malignant dan benign pada dua komponen utama, meskipun masih terdapat beberapa area tumpang tindih. Pola tersebut menunjukkan bahwa data memiliki sinyal klasifikasi yang cukup kuat, tetapi tetap memerlukan model yang mampu menangkap batas keputusan yang tidak sepenuhnya linier.')

    add_subheading(doc, 'Perbandingan Model Klasifikasi')
    for t in [
        'Empat model dilatih dan diuji pada pembagian data yang sama. Tabel 3 menyajikan perbandingan hasil evaluasi pada data uji. Karena kelas malignant dijadikan kelas positif, nilai precision, recall, dan F1-score pada tabel difokuskan pada kemampuan model mengenali malignant. Hasil menunjukkan bahwa seluruh model menghasilkan performa tinggi dengan accuracy di atas 95%. Hal ini sejalan dengan karakteristik dataset WDBC yang umum digunakan sebagai dataset klasifikasi biner yang relatif mudah.',
    ]:
        add_paragraph(doc, t)

    res = pd.read_csv(TABLE_DIR / 'hasil_evaluasi_model.csv')
    abbr = {
        'Support Vector Machine': 'SVM',
        'Logistic Regression': 'LR',
        'Random Forest': 'RF',
        'K-Nearest Neighbor': 'KNN',
    }
    add_paragraph(doc, 'Keterangan singkatan model pada Tabel 3: SVM = Support Vector Machine, LR = Logistic Regression, RF = Random Forest, dan KNN = K-Nearest Neighbor.', first_line=False, space_after=1)
    add_simple_table(
        doc,
        'Tabel 3. Ringkasan Evaluasi Model pada Data Uji',
        ['Model', 'Acc', 'Prec M', 'Recall M', 'F1 M', 'AUC'],
        [[abbr.get(r['Model'], r['Model']), f"{r['Accuracy']:.4f}", f"{r['Precision_Malignant']:.4f}", f"{r['Recall_Malignant']:.4f}", f"{r['F1_Malignant']:.4f}", f"{r['ROC_AUC']:.4f}"] for _, r in res.iterrows()],
        font_size=6.2,
        widths_in=[0.40, 0.40, 0.48, 0.52, 0.45, 0.40],
    )

    for t in [
        'Support Vector Machine menjadi model terbaik berdasarkan F1-score malignant sebesar 0,9762. Model ini menghasilkan 41 true positive malignant, 1 false negative, 1 false positive, dan 71 true negative. Nilai tersebut menunjukkan bahwa SVM mampu menjaga keseimbangan antara mendeteksi malignant dan menghindari kesalahan mengklasifikasikan benign sebagai malignant. Logistic Regression berada pada posisi kedua dengan F1-score malignant 0,9639 dan recall 0,9524. Perbedaan keduanya relatif kecil, tetapi SVM lebih unggul dalam menurunkan false negative.',
        'Random Forest memiliki ROC-AUC tertinggi sebesar 0,9970, tetapi recall malignant hanya 0,9048 karena menghasilkan 4 false negative. Hal ini penting untuk dibahas karena ROC-AUC tinggi tidak selalu berarti threshold default 0,5 menghasilkan keputusan terbaik untuk kelas yang lebih kritis. Dalam penggunaan praktis, threshold pada Random Forest dapat diturunkan untuk meningkatkan recall malignant, tetapi langkah tersebut biasanya akan meningkatkan false positive. KNN memperoleh F1-score 0,9383 dan menjadi model dengan performa terendah pada pengujian ini, meskipun nilainya tetap cukup baik.',
    ]:
        add_paragraph(doc, t)

    add_image(doc, FIG_DIR / 'gambar_5_roc_curve.png', 2.85, 'Gambar 3. Kurva ROC perbandingan model')
    add_image(doc, FIG_DIR / 'gambar_7_confusion_matrix_terbaik.png', 2.55, 'Gambar 4. Confusion matrix model terbaik')

    add_subheading(doc, 'Interpretasi Fitur')
    for t in [
        'Untuk melihat fitur yang paling banyak digunakan oleh model berbasis pohon, dilakukan analisis feature importance pada Random Forest. Hasilnya menunjukkan bahwa worst perimeter, worst area, worst concave points, mean concave points, dan worst radius memiliki kontribusi penting. Fitur-fitur ini berkaitan dengan ukuran, bentuk, dan tingkat ketidakberaturan kontur inti sel. Meskipun feature importance Random Forest tidak sama dengan hubungan sebab akibat, informasi tersebut membantu menjelaskan bahwa model tidak bekerja secara acak, melainkan memanfaatkan pola fitur yang masuk akal secara data.',
    ]:
        add_paragraph(doc, t)
    add_image(doc, FIG_DIR / 'gambar_8_feature_importance_rf.png', 2.85, 'Gambar 5. Sepuluh fitur terpenting Random Forest')

    add_subheading(doc, 'Implementasi Streamlit')
    for t in [
        'Aplikasi Streamlit yang disusun dalam file app.py menyediakan alur analisis dari awal sampai akhir. Pada bagian Dataset dan EDA, pengguna dapat melihat data mentah, distribusi target, boxplot fitur, korelasi, dan proyeksi PCA. Pada bagian Preprocessing, aplikasi menjelaskan keputusan encoding target, pembagian data, dan scaling. Pada bagian Model dan Evaluasi, aplikasi menampilkan tabel metrik, ROC curve, confusion matrix, serta feature importance. Pada bagian Simulasi Prediksi, pengguna dapat memilih sampel data uji untuk melihat prediksi dan probabilitas malignant.',
        'Keunggulan implementasi dengan Streamlit adalah hasil analisis tidak hanya berbentuk script statis, tetapi dapat dieksplorasi secara interaktif. Hal ini sesuai dengan capaian pembelajaran mata kuliah Big Data and Visualization karena mahasiswa diminta memahami konsep analisis data, membangun model, mengevaluasi kinerja, dan menyajikan visualisasi yang informatif. Dengan adanya file requirements.txt dan README.md, aplikasi dapat dijalankan ulang melalui perintah pip install -r requirements.txt dan streamlit run app.py.'
    ]:
        add_paragraph(doc, t)

    add_subheading(doc, 'Pembahasan Validasi dan Keterbatasan')
    for t in [
        'Hasil yang tinggi pada data uji perlu dipahami secara proporsional. Dataset WDBC memiliki ukuran sedang dan karakteristik fitur yang cukup informatif, sehingga model yang dilatih pada satu pembagian data dapat menghasilkan performa sangat baik. Namun, performa tersebut belum tentu sama ketika model diterapkan pada rumah sakit, alat akuisisi citra, atau populasi pasien yang berbeda. Oleh karena itu, hasil penelitian ini lebih tepat ditempatkan sebagai studi pembelajaran data mining dan visualisasi, bukan sebagai sistem diagnosis siap pakai.',
        'Keterbatasan lain adalah belum dilakukan hyperparameter tuning secara mendalam. Parameter yang digunakan masih bersifat baseline yang umum, misalnya C=1 pada SVM, jumlah pohon 300 pada Random Forest, dan n_neighbors=5 pada KNN. Tuning dengan GridSearchCV atau RandomizedSearchCV dapat dilakukan untuk mencari kombinasi parameter yang lebih optimal. Selain itu, threshold klasifikasi masih menggunakan nilai default 0,5. Pada kasus dengan prioritas recall malignant, threshold dapat disesuaikan untuk menurunkan false negative, tetapi konsekuensinya perlu dianalisis melalui perubahan precision dan false positive.',
        'Validasi silang 5-fold ditambahkan untuk melihat stabilitas umum model. Nilai rata-rata CV F1 menunjukkan bahwa SVM dan Logistic Regression tetap kompetitif, tetapi variasi antar fold tetap ada. Untuk penelitian lanjutan, evaluasi dapat diperluas dengan repeated stratified k-fold, nested cross-validation, calibration curve, serta pengujian pada dataset eksternal. Pendekatan explainable AI seperti SHAP atau LIME juga dapat ditambahkan agar pengguna memahami fitur mana yang paling mendorong prediksi pada setiap sampel.'
    ]:
        add_paragraph(doc, t)

    add_subheading(doc, 'Rekomendasi Implementasi')
    for t in [
        'Berdasarkan hasil model, rekomendasi pertama adalah menggunakan SVM sebagai model utama pada aplikasi pembelajaran karena keseimbangan precision, recall, dan F1-score kelas malignant paling baik. Rekomendasi kedua adalah menampilkan lebih dari satu metrik pada dashboard, bukan hanya accuracy. Pada aplikasi Streamlit, tabel evaluasi, confusion matrix, dan ROC curve perlu ditampilkan berdampingan agar pengguna memahami trade-off setiap model. Rekomendasi ketiga adalah menyediakan opsi pemilihan model sehingga mahasiswa atau analis dapat membandingkan dampak algoritma secara langsung.',
        'Untuk pengembangan aplikasi, folder proyek telah dilengkapi file requirements.txt, README.md, dataset CSV, script pipeline, dan app.py. Struktur tersebut memudahkan reproduksi hasil dan memenuhi petunjuk bahwa script program wajib dilampirkan atau dikumpulkan sebagai file terpisah. Pada penggunaan di kelas, mahasiswa dapat menjalankan streamlit run app.py untuk melihat dashboard, lalu menjalankan python analysis_pipeline.py untuk membangkitkan ulang tabel dan gambar yang digunakan dalam paper.'
    ]:
        add_paragraph(doc, t)

    add_subheading(doc, 'Rancangan Paket Program')
    add_paragraph(doc, 'Paket program disusun agar mudah diperiksa dan dijalankan kembali. File utama aplikasi adalah app.py, sedangkan analysis_pipeline.py disediakan untuk mereproduksi hasil evaluasi tanpa antarmuka Streamlit. Dataset CSV berada pada folder data, sedangkan tabel dan gambar hasil analisis berada pada folder outputs. Struktur ini dibuat untuk memisahkan data, kode, hasil, dan dokumen sehingga proses debugging serta penilaian menjadi lebih mudah.')
    add_simple_table(
        doc,
        'Tabel 4. Struktur File Program yang Dikumpulkan',
        ['File/Folder', 'Fungsi'],
        [
            ['app.py', 'Dashboard Streamlit interaktif untuk EDA, preprocessing, evaluasi, dan simulasi prediksi.'],
            ['analysis_pipeline.py', 'Script reproduksi dataset, tabel evaluasi, dan gambar laporan.'],
            ['data/', 'Menyimpan breast_cancer_wisconsin.csv sebagai dataset publik yang digunakan.'],
            ['outputs/', 'Menyimpan gambar, tabel, dan ringkasan hasil analisis.'],
            ['requirements.txt', 'Daftar pustaka Python yang perlu dipasang sebelum menjalankan aplikasi.'],
            ['README.md', 'Petunjuk instalasi, perintah menjalankan Streamlit, dan keterangan dataset.'],
        ],
        font_size=6.7,
        widths_in=[0.95, 1.75],
    )
    for t in [
        'Dari sisi reproducibility, analisis dibuat dengan random_state yang tetap, yaitu 42. Pengaturan tersebut menyebabkan pembagian data, model Random Forest, dan validasi silang dapat menghasilkan angka yang sama ketika dijalankan ulang pada lingkungan perangkat lunak yang setara. Walaupun demikian, versi pustaka machine learning dapat memengaruhi detail kecil pada hasil model. Oleh karena itu, requirements.txt dilampirkan agar lingkungan kerja dapat dibentuk secara konsisten.',
        'Dashboard juga dirancang untuk memperlihatkan proses secara bertahap, bukan hanya hasil akhir. Pengguna dapat memulai dari tab Dataset dan EDA untuk memahami struktur data, masuk ke tab Preprocessing untuk melihat keputusan transformasi data, lalu membandingkan model pada tab Model dan Evaluasi. Urutan ini mendukung pembelajaran karena setiap metrik dapat ditelusuri kembali ke sumber data dan keputusan preprocessing yang digunakan.',
        'Pada tab Simulasi Prediksi, pengguna dapat memilih satu sampel data uji dan melihat probabilitas malignant. Fitur ini tidak ditujukan sebagai alat diagnosis, tetapi sebagai demonstrasi bagaimana model klasifikasi menghasilkan keputusan biner dari fitur numerik. Dengan menyajikan probabilitas, pengguna dapat memahami bahwa prediksi model memiliki tingkat keyakinan yang dapat berubah, bukan sekadar label akhir. Hal tersebut penting ketika membahas pengaturan threshold dan konsekuensi false negative atau false positive.',
        'Secara keseluruhan, kombinasi paper, script pipeline, dan aplikasi Streamlit menjadikan tugas ini tidak hanya memenuhi aspek perbandingan minimal dua model, tetapi juga memenuhi aspek visualisasi dan interpretasi hasil. File terpisah yang disertakan dapat dipakai untuk memeriksa kode program, sedangkan paper berfungsi merangkum metodologi, hasil, pembahasan, dan rekomendasi dalam format artikel ilmiah.'
    ]:
        add_paragraph(doc, t)

    add_heading(doc, 'Kesimpulan')
    for t in [
        'Penelitian ini berhasil membangun analisis klasifikasi berbasis Python dan Streamlit pada dataset publik Breast Cancer Wisconsin Diagnostic. Dataset memiliki 569 sampel, 30 fitur numerik, dan tidak memiliki missing value. Empat algoritma dibandingkan, yaitu Logistic Regression, K-Nearest Neighbor, Support Vector Machine, dan Random Forest. Hasil evaluasi menunjukkan bahwa Support Vector Machine menjadi model terbaik berdasarkan F1-score kelas malignant sebesar 0,9762, accuracy 0,9825, recall malignant 0,9762, dan ROC-AUC 0,9954. Random Forest memiliki ROC-AUC tertinggi, tetapi recall malignant lebih rendah sehingga tidak dipilih sebagai model utama pada threshold default. Kesimpulan utama dari penelitian ini adalah bahwa pemilihan model klasifikasi tidak cukup berdasarkan accuracy saja; pada kasus dengan konsekuensi false negative tinggi, recall dan F1-score kelas malignant harus menjadi pertimbangan utama. Aplikasi yang dibuat dapat digunakan sebagai alat bantu pembelajaran dan eksplorasi, tetapi penerapan pada konteks klinis memerlukan validasi data eksternal, pengujian threshold, dan interpretasi dari pihak berkompeten.'
    ]:
        add_paragraph(doc, t)

    p_break = doc.add_paragraph()
    p_break.add_run().add_break(WD_BREAK.COLUMN)
    add_heading(doc, 'Referensi')
    references = [
        'W. Wolberg, O. Mangasarian, N. Street, and W. Street, "Breast Cancer Wisconsin (Diagnostic) [Dataset]," UCI Machine Learning Repository, 1993, doi: 10.24432/C5DW2B.',
        'F. Pedregosa et al., "Scikit-learn: Machine Learning in Python," Journal of Machine Learning Research, vol. 12, pp. 2825-2830, 2011.',
        'A. F. Agarap, "On Breast Cancer Detection: An Application of Machine Learning Algorithms on the Wisconsin Diagnostic Dataset," arXiv:1711.07831, 2017.',
        'P. Karatza, K. V. Dalakleidi, M. Athanasiou, and K. S. Nikita, "Interpretability methods of machine learning algorithms with applications in breast cancer diagnosis," arXiv:2202.02131, 2022.',
        'Y. Hasan, A. de Lima, F. Amerehi, D. R. Fernandez de Bulnes, P. Healy, and C. Ryan, "Interpretable Solutions for Breast Cancer Diagnosis with Grammatical Evolution and Data Augmentation," arXiv:2401.14255, 2024.',
        'D. R. Cox, "The regression analysis of binary sequences," Journal of the Royal Statistical Society: Series B, vol. 20, no. 2, pp. 215-242, 1958.',
        'T. Cover and P. Hart, "Nearest neighbor pattern classification," IEEE Transactions on Information Theory, vol. 13, no. 1, pp. 21-27, 1967.',
        'C. Cortes and V. Vapnik, "Support-vector networks," Machine Learning, vol. 20, pp. 273-297, 1995.',
        'L. Breiman, "Random forests," Machine Learning, vol. 45, pp. 5-32, 2001.',
        'Streamlit, "Streamlit documentation," 2026. [Online]. Available: https://docs.streamlit.io/.',
    ]
    for i, ref in enumerate(references, 1):
        add_reference(doc, i, ref)

    doc.save(str(OUT_DOCX))


if __name__ == '__main__':
    build_report()
    print(OUT_DOCX)
