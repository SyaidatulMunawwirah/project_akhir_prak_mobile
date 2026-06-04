# -*- coding: utf-8 -*-
"""
Generator PPT presentasi aplikasi Artesia - Art Gallery.
Tema: galeri seni (cream & hitam) mengikuti warna aplikasi.
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

# ---------- PALET WARNA (sesuai aplikasi) ----------
CREAM = RGBColor(0xFB, 0xF9, 0xF4)      # background aplikasi
BLACK = RGBColor(0x1A, 0x1A, 0x1A)      # teks utama / aksen
DARK = RGBColor(0x2B, 0x2B, 0x2B)
GREY = RGBColor(0x6F, 0x6A, 0x64)       # teks sekunder
GOLD = RGBColor(0xB8, 0x8A, 0x3E)       # aksen emas galeri
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LINE = RGBColor(0xD8, 0xD2, 0xC7)

FONT_TITLE = "Georgia"      # mirip Cormorant Garamond (serif elegan)
FONT_BODY = "Calibri"       # mirip Inter

# Ukuran slide 16:9
prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
SW = prs.slide_width
SH = prs.slide_height

BLANK = prs.slide_layouts[6]


def add_slide(bg=CREAM):
    slide = prs.slides.add_slide(BLANK)
    rect = slide.shapes.add_shape(
        1, 0, 0, SW, SH  # MSO_SHAPE.RECTANGLE = 1
    )
    rect.fill.solid()
    rect.fill.fore_color.rgb = bg
    rect.line.fill.background()
    rect.shadow.inherit = False
    # kirim ke belakang
    spTree = slide.shapes._spTree
    spTree.remove(rect._element)
    spTree.insert(2, rect._element)
    return slide


def add_text(slide, left, top, width, height, text, size, color=BLACK,
             bold=False, italic=False, font=FONT_BODY, align=PP_ALIGN.LEFT,
             anchor=MSO_ANCHOR.TOP, line_spacing=1.0):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    if line_spacing:
        p.line_spacing = line_spacing
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.name = font
    run.font.color.rgb = color
    return box


def add_bullets(slide, left, top, width, height, items, size=16,
                color=DARK, font=FONT_BODY, space_after=10, line_spacing=1.05):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.line_spacing = line_spacing
        p.space_after = Pt(space_after)
        # dukung tuple (teks, bold, indent_level)
        if isinstance(item, tuple):
            txt = item[0]
            bold = item[1] if len(item) > 1 else False
            lvl = item[2] if len(item) > 2 else 0
        else:
            txt, bold, lvl = item, False, 0
        p.level = lvl
        run = p.add_run()
        run.text = txt
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.name = font
        run.font.color.rgb = color
    return box


def add_line(slide, left, top, width, color=GOLD, height=Pt(3)):
    bar = slide.shapes.add_shape(1, left, top, width, height)
    bar.fill.solid()
    bar.fill.fore_color.rgb = color
    bar.line.fill.background()
    bar.shadow.inherit = False
    return bar


def add_chip(slide, left, top, width, height, text, fill=BLACK,
             text_color=CREAM, size=13, bold=True):
    chip = slide.shapes.add_shape(5, left, top, width, height)  # ROUNDED_RECTANGLE
    chip.fill.solid()
    chip.fill.fore_color.rgb = fill
    chip.line.fill.background()
    chip.shadow.inherit = False
    tf = chip.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.name = FONT_BODY
    run.font.color.rgb = text_color
    return chip


def header(slide, kicker, title):
    add_line(slide, Inches(0.7), Inches(0.55), Inches(0.9), GOLD)
    add_text(slide, Inches(0.7), Inches(0.62), Inches(8), Inches(0.4),
             kicker, 13, GREY, bold=True, font=FONT_BODY)
    add_text(slide, Inches(0.7), Inches(0.95), Inches(11.9), Inches(0.9),
             title, 32, BLACK, bold=True, font=FONT_TITLE)


def footer(slide, page):
    add_text(slide, Inches(0.7), Inches(7.0), Inches(6), Inches(0.35),
             "ARTESIA  ·  Art Gallery App", 10, GREY, font=FONT_BODY)
    add_text(slide, Inches(11.5), Inches(7.0), Inches(1.3), Inches(0.35),
             str(page), 10, GREY, font=FONT_BODY, align=PP_ALIGN.RIGHT)


def notes(slide, text):
    """Menambahkan catatan pembicara (speaker notes) ke slide."""
    slide.notes_slide.notes_text_frame.text = text


# =========================================================
# SLIDE 1 — COVER
# =========================================================
s = add_slide(CREAM)
# panel hitam kiri
panel = s.shapes.add_shape(1, 0, 0, Inches(4.6), SH)
panel.fill.solid()
panel.fill.fore_color.rgb = BLACK
panel.line.fill.background()
panel.shadow.inherit = False

add_text(s, Inches(0.55), Inches(2.5), Inches(3.6), Inches(0.5),
         "TUGAS AKHIR", 14, GOLD, bold=True, font=FONT_BODY)
add_text(s, Inches(0.5), Inches(2.95), Inches(3.8), Inches(1.6),
         "ARTESIA", 54, WHITE, bold=True, font=FONT_TITLE)
add_text(s, Inches(0.55), Inches(4.2), Inches(3.7), Inches(1.0),
         "Aplikasi Galeri Seni Digital berbasis Mobile",
         15, RGBColor(0xCF, 0xCA, 0xC0), italic=True, font=FONT_TITLE)

add_line(s, Inches(5.4), Inches(2.55), Inches(1.0), GOLD)
add_text(s, Inches(5.4), Inches(2.7), Inches(7.0), Inches(0.8),
         "Jelajahi koleksi karya seni dunia", 22, BLACK, bold=True, font=FONT_TITLE)
add_text(s, Inches(5.4), Inches(3.4), Inches(7.2), Inches(0.6),
         "Teknologi Pemrograman Mobile  ·  Flutter", 14, GREY, font=FONT_BODY)

add_text(s, Inches(5.4), Inches(4.7), Inches(7), Inches(0.4),
         "Disusun oleh:", 13, GREY, bold=True, font=FONT_BODY)
add_text(s, Inches(5.4), Inches(5.05), Inches(7), Inches(0.5),
         "Syaidatul Munawwirah", 20, BLACK, bold=True, font=FONT_TITLE)
add_text(s, Inches(5.4), Inches(5.55), Inches(7), Inches(0.4),
         "NIM 123230036  ·  Kelas IF-D", 14, GREY, font=FONT_BODY)
notes(s, "Selamat pagi/siang. Perkenalkan saya Syaidatul Munawwirah, NIM "
          "123230036 dari kelas IF-D. Pada kesempatan ini saya akan "
          "mempresentasikan tugas akhir mata kuliah Teknologi Pemrograman "
          "Mobile, yaitu aplikasi galeri seni digital bernama ARTESIA yang "
          "dibangun menggunakan Flutter.")

# =========================================================
# SLIDE 2 — TENTANG APLIKASI (Aplikasi tentang apa)
# =========================================================
s = add_slide()
header(s, "01  ·  PENGANTAR", "Aplikasi Tentang Apa?")
add_text(s, Inches(0.7), Inches(2.0), Inches(11.9), Inches(1.6),
         "Artesia adalah aplikasi galeri seni digital (art gallery) berbasis "
         "mobile. Aplikasi ini menampilkan koleksi karya seni dari museum "
         "dunia secara real-time, dan memungkinkan pengguna menjelajah, "
         "menyimpan karya favorit, melihat detail karya, hingga bermain "
         "kuis seni edukatif.",
         18, DARK, font=FONT_BODY, line_spacing=1.25)

cards = [
    ("Sumber Data Nyata", "Karya seni diambil langsung dari API The Metropolitan Museum of Art (Met Museum)."),
    ("Untuk Pecinta Seni", "Wadah menjelajah & mengoleksi karya seni favorit dalam satu genggaman."),
    ("Interaktif", "Sensor gerak, biometrik, konversi mata uang, dan kuis seni."),
]
x = Inches(0.7)
for title, desc in cards:
    card = s.shapes.add_shape(5, x, Inches(3.9), Inches(3.75), Inches(2.4))
    card.fill.solid(); card.fill.fore_color.rgb = WHITE
    card.line.color.rgb = LINE; card.line.width = Pt(1)
    card.shadow.inherit = False
    add_line(s, x + Inches(0.3), Inches(4.2), Inches(0.6), GOLD)
    add_text(s, x + Inches(0.3), Inches(4.35), Inches(3.2), Inches(0.6),
             title, 17, BLACK, bold=True, font=FONT_TITLE)
    add_text(s, x + Inches(0.3), Inches(4.95), Inches(3.2), Inches(1.2),
             desc, 13, GREY, font=FONT_BODY, line_spacing=1.15)
    x += Inches(3.95)
footer(s, 2)
notes(s, "Artesia adalah aplikasi galeri seni digital berbasis mobile. "
          "Lewat aplikasi ini pengguna bisa menjelajah koleksi karya seni "
          "dari museum dunia langsung dari HP. Yang membuat aplikasi ini "
          "istimewa: pertama, datanya nyata, diambil real-time dari API "
          "The Metropolitan Museum of Art. Kedua, ditujukan untuk pecinta "
          "seni yang ingin mengoleksi karya favorit. Ketiga, interaktif, "
          "ada sensor gerak, login sidik jari, konversi mata uang, dan kuis seni.")

# =========================================================
# SLIDE 3 — LATAR BELAKANG / ALASAN
# =========================================================
s = add_slide()
header(s, "02  ·  LATAR BELAKANG", "Mengapa Aplikasi Ini Dibuat?")
reasons = [
    ("Akses ke galeri seni masih terbatas.", True),
    ("Tidak semua orang bisa datang langsung ke museum karena jarak, biaya, dan waktu. Artesia menghadirkan museum dunia ke dalam smartphone.", False, 1),
    ("Belajar seni terasa membosankan.", True),
    ("Informasi seni sering kaku dan satu arah. Artesia membuatnya interaktif lewat kuis, sensor gerak, dan tampilan yang elegan.", False, 1),
    ("Menerapkan ilmu Teknologi Pemrograman Mobile.", True),
    ("Sebagai sarana mempraktikkan materi kuliah: REST API, database lokal, sensor perangkat, autentikasi biometrik, dan arsitektur MVC.", False, 1),
    ("Mendukung apresiasi & edukasi seni.", True),
    ("Memperkenalkan karya seni klasik dunia kepada generasi muda dengan cara yang menyenangkan dan mudah diakses.", False, 1),
]
add_bullets(s, Inches(0.7), Inches(2.0), Inches(11.9), Inches(4.6), reasons,
            size=16, color=DARK, space_after=8, line_spacing=1.1)
footer(s, 3)
notes(s, "Ada empat alasan utama saya membuat aplikasi ini. Pertama, akses "
          "ke galeri seni masih terbatas; tidak semua orang bisa ke museum "
          "karena jarak, biaya, dan waktu, jadi saya hadirkan museum ke dalam "
          "HP. Kedua, belajar seni sering terasa membosankan, maka saya buat "
          "interaktif. Ketiga, sebagai sarana menerapkan ilmu mobile: REST API, "
          "database lokal, sensor, biometrik, dan MVC. Keempat, mendukung "
          "apresiasi dan edukasi seni untuk generasi muda.")

# =========================================================
# SLIDE 4 — FITUR UTAMA (grid)
# =========================================================
s = add_slide()
header(s, "03  ·  FITUR", "Fitur Utama Aplikasi")
features = [
    ("Login & Register", "Autentikasi dengan password ter-enkripsi (SHA-256)."),
    ("Login Biometrik", "Verifikasi sidik jari sebelum masuk beranda."),
    ("Galeri Karya Seni", "Koleksi lukisan real-time dari API Met Museum."),
    ("Detail Karya", "Info lengkap: medium, ukuran, harga & lokasi museum."),
    ("Favorit", "Simpan karya kesukaan, tersimpan di database lokal."),
    ("Kategori", "Filter karya: Paintings, Drawings, Prints, Sculpture."),
    ("Konversi Mata Uang", "Harga USD dikonversi ke Rupiah via API kurs."),
    ("Waktu Lokal", "Menampilkan jam Jakarta dari WorldTimeAPI."),
    ("Kuis Seni (Game)", "Tebak karya seni + goyang HP untuk skip soal."),
]
cols, x0, y0 = 3, Inches(0.7), Inches(2.0)
cw, ch, gx, gy = Inches(3.85), Inches(1.45), Inches(0.1), Inches(0.15)
for i, (t, d) in enumerate(features):
    r, c = divmod(i, cols)
    x = x0 + c * (cw + gx)
    y = y0 + r * (ch + gy)
    card = s.shapes.add_shape(5, x, y, cw, ch)
    card.fill.solid(); card.fill.fore_color.rgb = WHITE
    card.line.color.rgb = LINE; card.line.width = Pt(1)
    card.shadow.inherit = False
    add_text(s, x + Inches(0.22), y + Inches(0.12), cw - Inches(0.4), Inches(0.45),
             t, 15, BLACK, bold=True, font=FONT_TITLE)
    add_text(s, x + Inches(0.22), y + Inches(0.6), cw - Inches(0.4), Inches(0.8),
             d, 11.5, GREY, font=FONT_BODY, line_spacing=1.1)
footer(s, 4)
notes(s, "Ini fitur-fitur utama Artesia. Ada autentikasi login/register "
          "dengan password yang dienkripsi, lalu login biometrik sidik jari. "
          "Di beranda ada galeri karya seni real-time, halaman detail lengkap, "
          "fitur favorit, dan filter kategori. Untuk fitur online ada konversi "
          "mata uang USD ke Rupiah dan waktu lokal Jakarta. Yang paling menarik, "
          "ada game kuis seni di mana pengguna bisa menggoyang HP untuk skip soal. "
          "Saat demo nanti saya akan tunjukkan beberapa fitur ini langsung.")

# =========================================================
# SLIDE 5 — TEKNOLOGI
# =========================================================
s = add_slide()
header(s, "04  ·  TEKNOLOGI", "Teknologi yang Digunakan")
add_text(s, Inches(0.7), Inches(1.95), Inches(11.9), Inches(0.5),
         "Dibangun dengan Flutter (Dart) dan sejumlah package pendukung:",
         15, DARK, font=FONT_BODY)
techs = [
    "Flutter & Dart", "sqflite (SQLite)", "http (REST API)",
    "crypto (SHA-256)", "local_auth (Biometrik)", "sensors_plus (Gyro/Shake)",
    "shared_preferences (Sesi)", "image_picker (Foto)", "google_fonts",
    "intl (Format angka)",
]
x0, y0 = Inches(0.7), Inches(2.7)
cw, ch, gx, gy = Inches(3.7), Inches(0.7), Inches(0.25), Inches(0.25)
for i, t in enumerate(techs):
    r, c = divmod(i, 3)
    x = x0 + c * (cw + gx)
    y = y0 + r * (ch + gy)
    add_chip(s, x, y, cw, ch, t, fill=WHITE, text_color=BLACK, size=13, bold=True)
    # garis aksen kiri tiap chip
    add_line(s, x, y, Pt(5), GOLD, height=ch)

add_text(s, Inches(0.7), Inches(6.35), Inches(11.9), Inches(0.6),
         "API eksternal: Met Museum (karya seni), ExchangeRate (kurs), "
         "WorldTimeAPI (waktu), GitHub JSON (soal kuis).",
         12.5, GREY, italic=True, font=FONT_BODY, line_spacing=1.1)
footer(s, 5)
notes(s, "Aplikasi ini dibangun dengan Flutter dan bahasa Dart. Untuk database "
          "lokal saya pakai sqflite (SQLite), untuk ambil data online pakai "
          "package http. Password diamankan dengan crypto SHA-256, login sidik "
          "jari pakai local_auth, dan sensor gerak pakai sensors_plus. Sesi "
          "login disimpan dengan shared_preferences. Aplikasi terhubung ke "
          "empat API: Met Museum untuk karya seni, ExchangeRate untuk kurs, "
          "WorldTimeAPI untuk waktu, dan file JSON di GitHub untuk soal kuis.")

# =========================================================
# SLIDE 6 — ARSITEKTUR MVC
# =========================================================
s = add_slide()
header(s, "05  ·  ARSITEKTUR", "Struktur Aplikasi (Pola MVC)")
add_text(s, Inches(0.7), Inches(1.95), Inches(11.9), Inches(0.7),
         "Kode disusun rapi dengan pola Model-View-Controller agar mudah "
         "dikelola dan dikembangkan.", 15, DARK, font=FONT_BODY, line_spacing=1.15)

layers = [
    ("VIEW", "Tampilan / UI tiap halaman (login, home, detail, game).", BLACK),
    ("CONTROLLER", "Logika penghubung antara tampilan dan data.", DARK),
    ("SERVICE", "Akses data: API, database, sensor, biometrik.", GREY),
    ("MODEL", "Struktur data (UserModel) & sumber data.", GOLD),
]
y = Inches(2.8)
for name, desc, col in layers:
    band = s.shapes.add_shape(5, Inches(0.7), y, Inches(3.0), Inches(0.85))
    band.fill.solid(); band.fill.fore_color.rgb = col
    band.line.fill.background(); band.shadow.inherit = False
    tf = band.text_frame; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    run = p.add_run(); run.text = name
    run.font.size = Pt(16); run.font.bold = True
    run.font.name = FONT_BODY; run.font.color.rgb = WHITE
    add_text(s, Inches(4.0), y + Inches(0.1), Inches(8.5), Inches(0.7),
             desc, 14, DARK, font=FONT_BODY, anchor=MSO_ANCHOR.MIDDLE)
    y += Inches(1.0)

add_text(s, Inches(0.7), Inches(6.85), Inches(11.9), Inches(0.4),
         "Alur: View  →  Controller  →  Service  →  (API / Database)  →  Model",
         13, BLACK, bold=True, font=FONT_BODY)
footer(s, 6)
notes(s, "Kode aplikasi saya susun dengan pola MVC, Model-View-Controller, "
          "agar rapi dan mudah dikembangkan. View adalah tampilan yang dilihat "
          "pengguna. Controller berisi logika penghubung. Service menangani "
          "akses data seperti API, database, dan sensor. Model adalah struktur "
          "datanya. Alurnya: View memanggil Controller, Controller memanggil "
          "Service, Service mengambil data dari API atau database, lalu "
          "dikembalikan dalam bentuk Model.")

# =========================================================
# SLIDE 7 — ALUR PENGGUNAAN
# =========================================================
s = add_slide()
header(s, "06  ·  ALUR", "Alur Penggunaan Aplikasi")
steps = [
    ("1", "Register / Login", "Buat akun atau masuk dengan password."),
    ("2", "Verifikasi Sidik Jari", "Login biometrik untuk keamanan."),
    ("3", "Beranda Galeri", "Jelajahi koleksi karya seni & kategori."),
    ("4", "Detail Karya", "Lihat info, harga, lokasi & efek sensor."),
    ("5", "Favorit & Game", "Simpan karya favorit & main kuis seni."),
]
x = Inches(0.7)
cw = Inches(2.3)
for num, title, desc in steps:
    circ = s.shapes.add_shape(9, x + Inches(0.75), Inches(2.3), Inches(0.8), Inches(0.8))  # OVAL
    circ.fill.solid(); circ.fill.fore_color.rgb = BLACK
    circ.line.fill.background(); circ.shadow.inherit = False
    tf = circ.text_frame; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    run = p.add_run(); run.text = num
    run.font.size = Pt(22); run.font.bold = True
    run.font.name = FONT_TITLE; run.font.color.rgb = GOLD
    add_text(s, x, Inches(3.3), cw, Inches(0.6), title, 15, BLACK,
             bold=True, font=FONT_TITLE, align=PP_ALIGN.CENTER)
    add_text(s, x, Inches(3.95), cw, Inches(1.4), desc, 12, GREY,
             font=FONT_BODY, align=PP_ALIGN.CENTER, line_spacing=1.15)
    x += Inches(2.45)
footer(s, 7)
notes(s, "Berikut alur penggunaan aplikasi dari awal sampai akhir. Pengguna "
          "pertama membuat akun atau login. Setelah itu diminta verifikasi "
          "sidik jari untuk keamanan. Lalu masuk ke beranda galeri untuk "
          "menjelajah koleksi dan kategori. Saat memilih sebuah karya, pengguna "
          "masuk ke halaman detail yang menampilkan info, harga, lokasi, dan "
          "efek sensor gerak. Terakhir, pengguna bisa menyimpan karya favorit "
          "dan bermain kuis seni.")

# =========================================================
# SLIDE 8 — PENUTUP
# =========================================================
s = add_slide(BLACK)
add_line(s, Inches(0.9), Inches(2.5), Inches(1.0), GOLD)
add_text(s, Inches(0.85), Inches(2.7), Inches(11), Inches(1.2),
         "Terima Kasih", 46, WHITE, bold=True, font=FONT_TITLE)
add_text(s, Inches(0.9), Inches(3.9), Inches(11), Inches(0.8),
         "ARTESIA — Menghadirkan galeri seni dunia ke dalam genggaman Anda.",
         18, RGBColor(0xCF, 0xCA, 0xC0), italic=True, font=FONT_TITLE)
add_text(s, Inches(0.9), Inches(5.2), Inches(11), Inches(0.5),
         "Syaidatul Munawwirah  ·  123230036  ·  IF-D", 15, GOLD,
         bold=True, font=FONT_BODY)
add_text(s, Inches(0.9), Inches(5.7), Inches(11), Inches(0.5),
         "Teknologi Pemrograman Mobile  ·  Flutter", 13,
         RGBColor(0x9A, 0x95, 0x8C), font=FONT_BODY)

notes(s, "Demikian presentasi saya tentang aplikasi Artesia. Sebagai penutup, "
          "Artesia menghadirkan galeri seni dunia ke dalam genggaman. Untuk "
          "pengembangan ke depan, halaman Inbox dan Profile masih bisa "
          "dilengkapi, serta fitur favorit akan disambungkan ke akun yang "
          "sedang login. Terima kasih atas perhatiannya, saya siap menerima "
          "pertanyaan.")

# ---------- SIMPAN ----------
out = "Presentasi_Artesia.pptx"
prs.save(out)
print("BERHASIL membuat:", out, "| Jumlah slide:", len(prs.slides._sldIdLst))
