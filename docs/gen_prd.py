"""Generate PRD NgeGym dari template Format PRD.docx.

Jalankan ulang setelah edit konten: python docs/gen_prd.py
"""
import copy
import os

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from docx.text.paragraph import Paragraph

SRC = r"C:\Users\Adham Baarigh\Downloads\Format PRD.docx"
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "PRD-ngegym.docx")

doc = docx.Document(SRC)
P = list(doc.paragraphs)          # referensi asli sebelum ada sisipan
BODY = P[12]                      # proto paragraf isi (indent 720, TNR 12)
BULLET = P[25]                    # proto item bullet


# ---------- helper ----------
def set_text(par, text):
    runs = par.runs
    if not runs:
        par.add_run(text)
        return par
    runs[0].text = text
    for r in runs[1:]:
        r._r.getparent().remove(r._r)
    # buang warna merah template
    rpr = runs[0]._r.find(qn("w:rPr"))
    if rpr is not None:
        for c in rpr.findall(qn("w:color")):
            rpr.remove(c)
    return par


def clone_after(par, text, proto):
    el = copy.deepcopy(proto._p)
    for child in list(el):
        if child.tag in (qn("w:r"), qn("w:hyperlink")):
            el.remove(child)
    rpr = copy.deepcopy(proto.runs[0]._r.find(qn("w:rPr"))) if proto.runs else None
    r = OxmlElement("w:r")
    if rpr is not None:
        for c in rpr.findall(qn("w:color")):
            rpr.remove(c)
        r.append(rpr)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    r.append(t)
    el.append(r)
    par._p.addnext(el)
    return Paragraph(el, par._parent)


def add(par, items, proto=BODY):
    """Sisipkan beberapa paragraf setelah `par`, kembalikan paragraf terakhir."""
    last = par
    for text in items:
        last = clone_after(last, text, proto)
    return last


def drop(par):
    par._p.getparent().remove(par._p)


def cell_text(cell, text, bold=False):
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(2)
    lines = text.split("\n")
    for i, line in enumerate(lines):
        r = p.add_run(line)
        r.font.name = "Times New Roman"
        r.font.size = Pt(11)
        r.bold = bold
        if i < len(lines) - 1:
            r.add_break()


def table_after(par, data):
    t = doc.add_table(rows=len(data), cols=len(data[0]))
    tblPr = t._tbl.tblPr
    w = OxmlElement("w:tblW")
    w.set(qn("w:w"), "5000")
    w.set(qn("w:type"), "pct")
    tblPr.append(w)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "4")
        e.set(qn("w:space"), "0")
        e.set(qn("w:color"), "000000")
        borders.append(e)
    tblPr.append(borders)
    for i, row in enumerate(data):
        for j, val in enumerate(row):
            cell = t.cell(i, j)
            cell_text(cell, val, bold=(i == 0))
            if i == 0:
                shd = OxmlElement("w:shd")
                shd.set(qn("w:val"), "clear")
                shd.set(qn("w:fill"), "D9D9D9")
                cell._tc.get_or_add_tcPr().append(shd)
    par._p.addnext(t._tbl)
    return t


# ---------- 1. Informasi Proyek ----------
set_text(P[1], "Judul Project \t: NgeGym - Aplikasi Tutorial Gym dari Rumah")
set_text(P[6], "Nama Proyek \t\t: NgeGym")
set_text(P[7], "Versi Dokumen \t: v 1.9")
set_text(P[8], "Tanggal \t\t: 24 Desember 2026")

# ---------- 2. Overview ----------
set_text(P[11], "Banyak orang ingin berolahraga tetapi tidak punya waktu atau keberanian untuk langsung ke gym. "
                "Mereka mencari panduan latihan di internet, tetapi tutorial yang tersedia berserakan, tidak berurutan, "
                "dan tidak menunjukkan sejauh mana progres mereka. Akibatnya latihan berhenti di tengah jalan karena "
                "tidak tahu harus mulai dari mana dan apa langkah berikutnya.")
set_text(P[12], "Di sisi lain, gym dan trainer ingin menjual program latihan yang terstruktur kepada lebih banyak orang "
                "tanpa terbatas ruang dan jam operasional. Program latihan rumahan dapat dijual sebagai kelas sekali "
                "bayar maupun langganan bulanan, sehingga jangkauannya tidak terbatas pada anggota yang datang ke gym.")
set_text(P[13], "NgeGym hadir sebagai aplikasi mobile Flutter yang menyediakan kelas tutorial gym dari rumah. Setiap "
                "kelas disusun dalam hari berurutan (Hari 1, Hari 2, dan seterusnya) yang dapat diikuti member, dengan "
                "progres yang tercatat. Kelas tersedia dalam skema gratis, beli sekali per kelas, atau langganan bulanan. "
                "Admin mengelola kelas, hari latihan, trainer, harga, dan transaksi melalui panel admin.")
drop(P[14])

set_text(P[16], "Tujuan pembuatan aplikasi NgeGym adalah sebagai berikut:")
add(P[16], [
    "Menyediakan tutorial gym dari rumah yang terstruktur dalam hari berurutan sehingga member tahu urutan latihan.",
    "Menampilkan progres member pada setiap kelas agar motivasi dan konsistensi latihan terjaga.",
    "Menyediakan akses kelas gratis, beli sekali per kelas, dan langganan bulanan sesuai kebutuhan member.",
    "Mempermudah admin mengelola kelas, hari latihan, trainer, harga, dan transaksi dalam satu sistem.",
], proto=BULLET)
drop(P[17])

set_text(P[19], "NgeGym adalah aplikasi tutorial gym dari rumah berbasis Flutter (Dart) dengan backend Supabase. Aplikasi "
                "memiliki peran: Member, Coach, dan Admin. Member dapat mendaftar, melihat katalog kelas, mengakses kelas "
                "gratis, membeli kelas sekali bayar atau berlangganan bulanan melalui Midtrans, membuka hari latihan "
                "secara berurutan, melihat progres serta riwayat transaksi, dan mendaftar sebagai coach. Coach yang "
                "disetujui admin dapat membuat kelas sendiri beserta harga dan skema aksesnya. Admin mengelola data member, "
                "kelas beserta hari latihan, trainer, verifikasi pendaftaran coach, harga dan skema akses kelas, serta memantau transaksi.")

set_text(P[21], "Member gym rumahan berusia 16-45 tahun yang terbiasa menggunakan smartphone dan ingin berlatih dengan "
                "panduan terstruktur dari rumah; calon coach/pelatih yang ingin membagikan program latihan lewat aplikasi; "
                "admin/pengelola yang mengurus konten kelas, trainer, harga, dan transaksi.")

set_text(P[23], "Ruang lingkup versi 1.0 meliputi: autentikasi (register, login, logout) via Supabase Auth; manajemen "
                "profil member; katalog kelas dengan filter gratis/berbayar; detail kelas berisi daftar hari latihan; "
                "akses kelas gratis; pembelian kelas sekali bayar dan langganan bulanan melalui Midtrans; pembukaan "
                "hari latihan berurutan dan pencatatan progres; riwayat transaksi; fitur Latihan Harian berupa target "
                "gerakan per waktu sholat dengan notifikasi lokal; serta panel admin untuk mengelola member, kelas, "
                "hari latihan, trainer, harga dan skema akses, serta memantau transaksi.")
add(P[23], [
    "Di luar lingkup versi 1.0: jadwal kelas live, QR check-in, notifikasi push, aplikasi terpisah untuk trainer, "
    "dan laporan analitik lanjutan.",
])

# ---------- 3. Problem Statement ----------
add(P[25], [
    "Tutorial latihan di internet berserakan dan tidak berurutan sehingga pemula tidak tahu harus mulai dari mana.",
    "Tidak ada pencatatan progres, sehingga member sulit melihat sudah sampai tahap mana latihannya.",
    "Program latihan dari trainer sulit dijual dan diakses di luar jam operasional gym.",
    "Pembayaran program latihan dan akses materi dicatat manual sehingga rawan salah catat.",
    "Member tidak tahu kelas mana yang gratis dan mana yang berbayar sebelum mencoba.",
    "Member sibuk dan tidak punya blok waktu khusus untuk workout; latihan bervolume panjang sulit dijalani.",
], proto=BULLET)
add(P[26], [
    "Latihan berhenti di tengah jalan karena member tidak punya panduan bertahap.",
    "Trainer dan pemilik gym kehilangan peluang pendapatan dari program latihan rumahan.",
    "Admin menghabiskan waktu merekap pembayaran dan mengatur akses materi secara manual.",
    "Pengalaman member kurang profesional sehingga memengaruhi retensi.",
], proto=BULLET)

# ---------- 4. Proposed Solution ----------
add(P[28], [
    "Kelas tutorial gym dari rumah yang disusun dalam hari berurutan (Hari 1, Hari 2, dan seterusnya). Tiap hari berisi daftar gerakan beserta jumlahnya, dengan video tutorial opsional.",
    "Progres tiap hari tercatat; member dapat menandai hari selesai dan melihat persentase progres kelas.",
    "Skema akses fleksibel: kelas gratis, kelas sekali bayar, atau langganan bulanan per kelas.",
    "Pembayaran kelas berbayar melalui payment gateway Midtrans, dengan verifikasi otomatis lewat webhook.",
    "Admin panel untuk mengelola member, kelas, hari latihan, trainer, harga dan skema akses, serta memantau transaksi.",
    "Fitur Latihan Harian: user menyusun target gerakan per waktu sholat, dengan pengingat notifikasi lokal dan checklist harian.",
], proto=BULLET)
add(P[29], [
    "Saat pertama kali membuka aplikasi, pengguna melihat 3 layar onboarding singkat tentang NgeGym (Lanjut + indikator titik), "
    "lalu diarahkan ke login atau masuk sebagai tamu; pengguna yang sudah login langsung ke beranda.",
    "Member membuka aplikasi lalu login; beranda menampilkan katalog kelas dan lanjutkan latihan terakhir.",
    "Tamu dapat membuka aplikasi tanpa login untuk melihat katalog dan detail kelas; aksi membuka hari latihan, membeli, "
    "atau melihat progres meminta tamu login/register terlebih dahulu.",
    "Member memilih kelas, melihat detail dan daftar hari; kelas gratis langsung dapat diakses.",
    "Untuk kelas berbayar, member memilih beli sekali atau langganan bulanan, lalu membayar melalui Midtrans.",
    "Setelah pembayaran berhasil, akses kelas aktif dan member membuka hari latihan secara berurutan tanpa boleh loncat.",
    "Member menandai hari selesai sehingga progres kelas bertambah.",
    "Member membuka Kelas Saya (dari Beranda atau Profil) untuk melihat semua kelas miliknya tanpa tenggat waktu, "
    "lalu mengaktifkan pengingat latihan harian dan mengatur jamnya (default 07:00).",
    "Notifikasi pengingat harian muncul pada jam pilihan berisi kelas yang sedang dijalani dan hari berikutnya; "
    "pengingat berhenti untuk kelas yang sudah selesai.",
    "Admin mengelola kelas, hari latihan, trainer, harga, dan memantau transaksi dari panel admin.",
    "Member membuka Latihan Harian, mengaktifkan izin notifikasi dan lokasi, lalu tap ikon edit pada kartu waktu sholat "
    "untuk mengatur target: pilih gerakan custom, isi jumlah dan satuan, lalu simpan. Target bisa diubah kapan saja.",
    "Calon coach membuka \"Daftar sebagai Coach\" dari layar login atau Profil, mengisi data pelatih standar dan membuat akun, "
    "lalu menunggu verifikasi admin; setelah disetujui, login coach membuka halaman Coach untuk membuat kelas dan mengatur harga.",
    "Notifikasi lokal muncul tepat saat waktu sholat tiba berisi daftar gerakan yang harus dilakukan; member tap notifikasi "
    "untuk membuka checklist hari itu dan mencentang gerakan yang sudah dilakukan.",
], proto=BULLET)

# ---------- 5. Business Model Canvas ----------
table_after(P[31], [
    ["Blok BMC", "Isi"],
    ["Customer Segments", "Orang yang ingin berlatih gym dari rumah dan pengelola gym/trainer yang menjual program latihan."],
    ["Value Propositions", "Tutorial gym dari rumah yang terstruktur dalam hari berurutan; progres tercatat; akses fleksibel gratis, sekali bayar, atau langganan bulanan."],
    ["Channels", "Aplikasi mobile (Android/iOS), panel admin, dan media sosial gym/trainer."],
    ["Customer Relationships", "Self-service untuk member; dukungan langsung oleh admin."],
    ["Revenue Streams", "Pembelian kelas sekali bayar dan langganan bulanan per kelas."],
    ["Key Resources", "Aplikasi NgeGym, konten latihan dan video kelas, database Supabase, serta trainer."],
    ["Key Activities", "Penyusunan konten kelas dan hari latihan, pengelolaan harga dan skema akses, pemrosesan pembayaran, dan pemeliharaan aplikasi."],
    ["Key Partners", "Pemilik gym, trainer, penyedia cloud (Supabase), dan payment gateway (Midtrans)."],
    ["Cost Structure", "Pengembangan dan pemeliharaan aplikasi, hosting Supabase, biaya transaksi payment gateway, serta honor trainer dan admin."],
])

# ---------- 6. User Roles ----------
add(P[33], ["Aktor dalam sistem: Tamu, Member, Coach, dan Admin."])
table_after(P[34], [
    ["Role", "Deskripsi", "Hak Akses"],
    ["Tamu", "Pengunjung yang belum login; hanya dapat menjelajahi aplikasi.",
     "Melihat katalog kelas dan detail kelas (deskripsi, trainer, daftar hari) serta profil coach publik. Tidak dapat membuka hari latihan, membeli kelas, "
     "berlangganan, atau melihat progres; aksi tersebut meminta login/register."],
    ["Member", "Pengguna terdaftar yang mengikuti kelas tutorial gym dari rumah.",
     "Registrasi dan login (termasuk login Google), mengubah profil, melihat katalog dan detail kelas, mengakses kelas gratis, membeli kelas "
     "sekali bayar atau berlangganan bulanan, membuka hari latihan secara berurutan dan menandai hari selesai, melihat progres kelas, melihat "
     "riwayat transaksi, menggunakan Latihan Harian (target gerakan per waktu sholat, kelola gerakan custom, "
     "checklist harian), serta mendaftar sebagai coach."],
    ["Coach", "Pelatih yang pendaftarannya disetujui admin; dapat membuat dan mengelola kelas sendiri.",
     "Membuat, mengubah, dan menghapus kelasnya sendiri beserta hari latihan dan gerakan, mengatur skema akses "
     "(gratis, sekali bayar, langganan bulanan) dan harga kelasnya. Hanya dapat mengelola kelas miliknya sendiri."],
    ["Admin", "Pengelola yang mengoperasikan panel admin.",
     "Mengelola data member (tambah, edit, nonaktifkan), mengelola kelas beserta hari latihan dan gerakannya, mengelola trainer "
     "dan memverifikasi pendaftaran coach (setujui/tolak), mengatur harga dan skema akses kelas (gratis, sekali bayar, "
     "langganan bulanan), memantau transaksi pembayaran, serta melihat dan menonaktifkan kelas buatan coach."],
])

# ---------- 7. Functional Requirements ----------
add(P[36], ["Fitur utama NgeGym terbagi menjadi fitur tamu (F-00), fitur member app (F-01 s.d. F-10), fitur Latihan Harian (F-16 s.d. F-19), fitur pengingat latihan kelas (F-20), fitur pendaftaran coach dan halaman coach (F-21 s.d. F-22), fitur streak dan pencapaian (F-23), fitur export CSV transaksi (F-24), login Google (F-25), profil coach publik (F-26), dan fitur admin panel (F-11 s.d. F-15)."])
table_after(P[37], [
    ["ID", "Fitur", "Deskripsi", "Aktor", "Prioritas"],
    ["F-00", "Onboarding, Katalog & Detail Kelas Publik", "Saat pertama kali membuka aplikasi, tampil 3 layar onboarding singkat (Lanjut + indikator titik) sebelum ke login atau mode tamu. Tamu dapat melihat katalog kelas dan detail kelas (deskripsi, trainer, daftar hari) tanpa login. Membuka hari latihan, membeli kelas, berlangganan, atau melihat progres memicu prompt login/register.", "Tamu", "Must"],
    ["F-01", "Registrasi Member", "Member mendaftar dengan nama, email, password, dan nomor telepon; akun dibuat melalui Supabase Auth.", "Member", "Must"],
    ["F-02", "Login / Logout", "Autentikasi email dan password; sesi tersimpan; logout menghapus sesi. Tersedia juga login dengan akun Google (OAuth) di layar login dan register.", "Member, Admin", "Must"],
    ["F-03", "Kelola Profil", "Member melihat dan mengubah nama, nomor telepon, dan foto profil.", "Member", "Should"],
    ["F-04", "Katalog Kelas", "Menampilkan daftar kelas tutorial gym dari rumah dengan penanda gratis, sekali bayar, atau langganan bulanan; dapat difilter.", "Member", "Must"],
    ["F-05", "Detail Kelas", "Menampilkan deskripsi kelas, trainer (atau label \"NgeGym Official\" bila kelas tidak memiliki trainer), daftar hari latihan, dan status akses member.", "Member", "Must"],
    ["F-06", "Akses Kelas Gratis", "Member dapat langsung membuka dan menjalani hari latihan pada kelas gratis.", "Member", "Must"],
    ["F-07", "Beli Kelas Sekali Bayar", "Member memilih metode pembayaran (QRIS, VA, GoPay, OVO) lalu mendapat instruksi pembayaran dengan batas waktu 15 menit. Akses kelas selamanya baru aktif setelah status pembayaran dari Midtrans sukses; bila gagal atau kedaluwarsa, tampil layar gagal dengan tombol coba lagi.", "Member", "Must"],
    ["F-08", "Langganan Bulanan", "Member berlangganan kelas bulanan melalui Midtrans (pilih metode, instruksi pembayaran, status pending) dan mendapat akses selama periode langganan aktif. Tanggal perpanjangan berikutnya ditampilkan, dan member dapat membatalkan perpanjangan; akses tetap berlaku sampai periode berakhir.", "Member", "Must"],
    ["F-09", "Buka Hari & Tandai Selesai", "Member membuka hari latihan secara berurutan (Hari N terbuka setelah Hari N-1 selesai), melihat daftar gerakan (nama, jumlah, satuan) dan video tutorial opsional, lalu menandai hari selesai.", "Member", "Must"],
    ["F-10", "Kelas Saya, Progres & Riwayat Transaksi", "Menampilkan layar Kelas Saya berisi semua kelas milik member (gratis, sekali bayar, langganan aktif) tanpa tenggat waktu, beserta progres tiap kelas (hari selesai dibagi total hari) dan riwayat transaksi pembelian.", "Member", "Should"],
    ["F-11", "Admin: Kelola Member", "Melihat, menambah, mengubah, dan menonaktifkan data member.", "Admin", "Must"],
    ["F-12", "Admin: Kelola Kelas & Hari", "Menambah, mengubah, dan menghapus kelas beserta hari latihan berurutan (judul, video opsional) dan gerakan tiap hari (nama, jumlah, satuan). Field trainer bersifat opsional; kelas tanpa trainer ditampilkan sebagai \"NgeGym Official\". Admin dapat melihat dan menonaktifkan kelas buatan coach.", "Admin", "Must"],
    ["F-13", "Admin: Kelola Trainer & Verifikasi Coach", "Menambah, mengubah, dan menghapus data trainer, serta memverifikasi pendaftaran coach (setujui/tolak). Coach yang disetujui otomatis masuk daftar trainer.", "Admin", "Must"],
    ["F-14", "Admin: Harga & Skema Akses", "Mengatur skema akses tiap kelas (gratis, sekali bayar, atau langganan bulanan) beserta harganya.", "Admin", "Must"],
    ["F-15", "Admin: Pantau Transaksi", "Melihat daftar transaksi pembayaran dan statusnya dari Midtrans.", "Admin", "Must"],
    ["F-16", "Latihan Harian: Susun Target", "Member menyusun target harian per waktu sholat (Subuh, Dzuhur, Ashar, Maghrib, Isya) dengan memilih gerakan custom miliknya dan mengisi jumlah serta satuan tiap gerakan. Target dapat diubah kapan saja dan langsung berlaku.", "Member", "Must"],
    ["F-17", "Latihan Harian: Gerakan Custom", "Member menambah, mengubah, dan menghapus daftar gerakan miliknya sendiri (nama gerakan dan satuan, mis. pushup/rep atau plank/detik).", "Member", "Must"],
    ["F-18", "Latihan Harian: Notifikasi Waktu Sholat", "Notifikasi lokal muncul tepat saat waktu sholat tiba sesuai jadwal sholat otomatis dari lokasi member, berisi daftar gerakan (nama, jumlah, satuan) yang harus dilakukan pada waktu tersebut; tap notifikasi membuka checklist hari itu.", "Member", "Must"],
    ["F-19", "Latihan Harian: Checklist Harian", "Member mencentang gerakan yang sudah dilakukan pada tiap waktu sholat; checklist berjalan hari ini dan direset otomatis setiap hari.", "Member", "Must"],
    ["F-20", "Pengingat Latihan Kelas", "Notifikasi lokal harian sesuai jam pilihan member (default 07:00) yang mengingatkan kelas yang sedang dijalani, mis. \"Hari ini latihan: Core & Abs 30 Hari — Hari 3\". Diatur lewat satu toggle global di layar Kelas Saya; pengingat berhenti untuk kelas yang sudah selesai.", "Member", "Should"],
    ["F-21", "Pendaftaran Coach", "Form pendaftaran coach dengan data standar pelatih (nama lengkap, foto, email, no. HP, alamat, pengalaman tahun, spesialisasi, bio, sertifikat) sekaligus membuat akun login ber-role coach. Pendaftaran berstatus pending sampai admin menyetujui; bila disetujui, data masuk ke trainers dan halaman Coach terbuka.", "Calon Coach", "Should"],
    ["F-22", "Coach: Kelola Kelas & Harga", "Coach yang sudah disetujui dapat membuat, mengubah, dan menghapus kelasnya sendiri (hari latihan dan gerakan), mengatur skema akses (gratis, sekali bayar, langganan bulanan) dan harga kelasnya, serta melihat daftar member yang mengikuti kelasnya beserta progresnya. Hanya berlaku untuk kelas miliknya sendiri.", "Coach", "Must"],
    ["F-23", "Streak & Pencapaian", "Streak dihitung per hari kalender: bertambah 1 bila member menyelesaikan minimal satu aktivitas pada hari itu (satu hari latihan kelas atau checklist Latihan Harian). Bila satu hari terlewat, streak kembali ke 1. Badge pencapaian diturunkan dari jumlah streak (3, 7, 30, 100 hari) dan ditampilkan di beranda, profil, serta halaman Streak & Pencapaian.", "Member", "Should"],
    ["F-24", "Export CSV Transaksi", "Admin mengekspor daftar transaksi ke file CSV (order_id, tanggal, member, email, kelas, skema, jumlah, status, metode) untuk rentang 30 hari terakhir, bulan ini, atau semua data. File dibuat di aplikasi dari data yang boleh dibaca admin lalu dibagikan atau disimpan ke perangkat.", "Admin", "Should"],
    ["F-25", "Login Google", "Member dan calon coach dapat masuk atau mendaftar satu tap memakai akun Google (OAuth Supabase). Bila email Google sudah terdaftar, akun otomatis ditautkan; bila belum, akun member baru dibuat dengan nama dan foto dari Google.", "Tamu", "Should"],
    ["F-26", "Profil Coach Publik", "Tamu dan member dapat membuka halaman profil coach dari nama trainer di detail kelas atau kartu kelas: foto, nama, badge terverifikasi, spesialisasi, pengalaman, bio, statistik (jumlah kelas, total member), pencapaian turunan otomatis, dan daftar kelas milik coach.", "Tamu, Member", "Should"],
    ["F-27", "Batal Langganan", "Member dapat membatalkan perpanjangan langganan kelas bulanan dari halaman Langganan Saya; akses tetap berlaku sampai tanggal berakhir periode yang sudah dibayar dan tidak ada penagihan berikutnya.", "Member", "Should"],
])
add(P[38], ["Prioritas: Must = wajib ada di versi 1.0; Should = penting dan diusahakan ada; Could = opsional."])

# ---------- 8. Non Functional Requirements ----------
add(P[40], ["Waktu muat halaman utama kurang dari 2 detik; query database di bawah 500 ms; pemutaran video tutorial "
            "(bila ada) berjalan lancar pada koneksi 4G; mendukung minimal 500 member aktif."])
add(P[41], ["Autentikasi menggunakan Supabase Auth; password tidak disimpan dalam bentuk plaintext; Row Level Security "
            "(RLS) diterapkan agar member hanya dapat mengakses datanya sendiri; status pembayaran hanya diubah oleh "
            "webhook Midtrans yang terverifikasi signature-nya; hak akses admin diverifikasi di sisi server."])
add(P[42], ["Alur mulai menonton kelas gratis maksimal tiga tap dari beranda; label dan pesan error menggunakan bahasa "
            "Indonesia; tampilan konsisten mengikuti Material Design 3."])
add(P[43], ["Berjalan di Android 8.0 ke atas dan iOS 13 ke atas dengan Flutter stable channel."])
add(P[44], ["Data tersimpan di PostgreSQL Supabase dengan backup berkala; transaksi pembayaran tercatat dan dapat "
            "direkonsiliasi dengan status Midtrans; aplikasi menampilkan pesan error yang jelas saat koneksi terputus."])

# ---------- 9. Business Rules ----------
add(P[46], [
    "Katalog dan detail kelas dapat dilihat tanpa login (mode tamu).",
    "Membuka hari latihan kelas (termasuk kelas gratis), membeli kelas, berlangganan, dan melihat progres wajib login.",
    "Setelah login berhasil, pengguna dikembalikan ke kelas yang tadi dipilih.",
    "Kelas gratis dapat diakses semua member yang sudah login.",
    "Kelas dengan skema sekali bayar dapat diakses selamanya setelah transaksi berstatus sukses.",
    "Kelas dengan skema langganan bulanan dapat diakses selama periode langganan belum berakhir.",
    "Member hanya dapat membuka hari latihan kelas yang sudah dimilikinya; hari kelas berbayar yang belum dibeli ditampilkan terkunci.",
    "Akses baru aktif setelah status pembayaran dari Midtrans sukses (paid/settlement).",
    "Progres kelas dihitung dari jumlah hari selesai dibagi total hari.",
    "Hari N terbuka setelah Hari N-1 ditandai selesai; hari tidak boleh diloncati dan tidak terikat tanggal (boleh dikerjakan kapan saja).",
    "Satu hari berisi satu atau lebih gerakan; video tutorial bersifat opsional.",
    "Transaksi yang gagal atau kedaluwarsa tidak memberikan akses kelas.",
    "Latihan Harian gratis untuk semua member dan wajib login.",
    "Target Latihan Harian diatur per waktu sholat; jumlah dan jenis gerakan tiap waktu bebas berbeda.",
    "Checklist Latihan Harian hanya berlaku untuk hari ini dan direset otomatis setiap pergantian hari.",
    "Jadwal waktu sholat dihitung otomatis dari lokasi perangkat member.",
    "Gerakan custom hanya dapat dilihat dan diubah oleh member pemiliknya.",
    "Notifikasi Latihan Harian hanya terkirim jika izin notifikasi perangkat diberikan.",
    "Target tiap waktu sholat disusun dari daftar gerakan custom milik member, masing-masing dengan jumlah dan satuan (mis. 3 x 12 rep, 30 detik).",
    "Target berlaku sama setiap hari dan dapat diubah kapan saja; perubahan langsung berlaku.",
    "Notifikasi pengingat dikirim tepat saat waktu sholat tiba, berisi daftar gerakan pada waktu tersebut.",
    "Kelas boleh tidak memiliki trainer; kelas tersebut ditampilkan sebagai \"NgeGym Official\" di katalog dan detail kelas.",
    "Pendaftaran coach berstatus pending sampai disetujui admin; selama pending calon coach belum bisa login ke halaman Coach.",
    "Coach yang disetujui hanya dapat membuat dan mengubah kelas miliknya sendiri; admin dapat melihat dan menonaktifkan kelas tersebut.",
    "Kelas yang dibuat coach mengikuti aturan urutan hari yang sama (Hari N terbuka setelah Hari N-1 selesai).",
    "Coach dapat melihat daftar member kelasnya (nama, hari terakhir, progres, waktu aktif terakhir) tetapi tidak dapat mengubah data member.",
    "Kelas yang dibeli sekali bayar berlaku selamanya tanpa tenggat waktu dan dapat dibuka kapan saja.",
    "Kelas milik member (gratis, sekali bayar, langganan aktif) tampil di layar Kelas Saya beserta progresnya.",
    "Pengingat latihan kelas hanya dikirim untuk kelas yang belum selesai, mengikuti jam pilihan member (default 07:00), dan dapat dimatikan lewat toggle.",
    "Streak bertambah satu per hari kalender bila member menyelesaikan minimal satu hari latihan kelas atau checklist Latihan Harian; satu hari terlewat mereset streak ke 1.",
    "Badge pencapaian (3, 7, 30, 100 hari) diturunkan dari nilai streak dan tidak disimpan sebagai data terpisah.",
    "Profil coach dapat dilihat tanpa login; data yang tampil hanya data publik coach (nama, foto, bio, spesialisasi, pengalaman, statistik, pencapaian, daftar kelas).",
    "Pencapaian di profil coach dihitung otomatis dari data (jumlah kelas, total member, tahun pengalaman, status terverifikasi) dan tidak dapat disunting manual.",
    "Export CSV transaksi hanya dapat dilakukan oleh admin dan mengikuti filter rentang yang dipilih.",
    "Transaksi berstatus pending belum memberikan akses kelas; akses aktif hanya setelah status pembayaran sukses (settlement) dari Midtrans.",
    "Instruksi pembayaran kedaluwarsa setelah 15 menit; transaksi kedaluwarsa atau gagal tidak memberikan akses dan tidak dikenakan biaya.",
    "Pembatalan langganan menghentikan perpanjangan otomatis; akses tetap berlaku sampai tanggal berakhir periode yang sudah dibayar.",
    "Metode pembayaran yang didukung: QRIS, Virtual Account, GoPay, dan OVO.",
], proto=BULLET)
add(P[47], [
    "Email harus berformat valid dan unik; password minimal 8 karakter.",
    "Nomor telepon terdiri dari 10-15 digit angka.",
    "Harga kelas dan harga langganan berupa angka positif; kelas gratis memiliki harga nol.",
    "Nomor hari (hari_ke) unik dalam satu kelas.",
], proto=BULLET)
add(P[48], [
    "Member hanya dapat melihat dan mengubah data miliknya sendiri.",
    "Admin dapat mengakses seluruh data operasional dan tidak dapat mengubah rolenya sendiri menjadi member.",
], proto=BULLET)
add(P[49], [
    "Pembayaran diproses oleh Midtrans; admin tidak mengubah status pembayaran secara manual.",
    "Akun member yang tidak aktif lebih dari 90 hari dapat dinonaktifkan oleh admin.",
], proto=BULLET)

# ---------- 10. Use Case Diagram (menyusul) ----------
set_text(P[51], "Diagram use case akan dilengkapi pada revisi berikutnya.")
set_text(P[52], "Deskripsi setiap use case akan dilengkapi pada revisi berikutnya.")

# ---------- 11. Activity Diagram (menyusul) ----------
set_text(P[54], "Diagram activity akan dilengkapi pada revisi berikutnya.")
set_text(P[55], "Deskripsi alur activity diagram akan dilengkapi pada revisi berikutnya.")

# ---------- 12. Wireframe ----------
set_text(P[57], "Rancangan wireframe disusun terpisah menggunakan FigCraft. Daftar halaman yang direncanakan:")
set_text(P[58], "Halaman login dan register member.")
add(P[58], [
    "3 layar onboarding sebelum login: ilustrasi, judul, dua kalimat penjelasan, indikator titik, tombol \"Lanjut\"; layar ketiga berisi tombol \"Masuk / Daftar\" dan \"Masuk sebagai Tamu\".",
    "Alur tamu: katalog kelas → detail kelas → tap \"Mulai\" atau \"Beli\" → bottom sheet login/register.",
    "Beranda member: katalog kelas dan lanjutkan latihan terakhir.",
    "Halaman katalog kelas dengan filter gratis/berbayar.",
    "Halaman detail kelas: deskripsi, trainer (atau label \"NgeGym Official\"), daftar hari latihan, dan status akses.",
    "Halaman hari latihan: video opsional, daftar gerakan (nama, jumlah, satuan), tombol tandai selesai, dan indikator progres.",
    "Halaman Kelas Saya: daftar kelas milik member (gratis, sekali bayar, langganan aktif) tanpa tenggat waktu, progres tiap kelas, toggle dan jam pengingat latihan harian.",
    "Halaman progres kelas dan riwayat transaksi.",
    "Halaman profil member.",
    "Halaman Latihan Harian: setup target per waktu sholat, kelola gerakan custom, checklist harian, dan izin notifikasi.",
    "Halaman Atur Target Sholat: daftar gerakan (nama, jumlah, satuan) untuk satu waktu sholat, tombol tambah/hapus gerakan, dan simpan.",
    "Bottom sheet Pilih Gerakan: cari dan pilih gerakan custom milik member, atau buat gerakan baru.",
    "Halaman Daftar sebagai Coach: form data pelatih standar (nama, foto, email, no. HP, alamat, pengalaman, spesialisasi, bio, sertifikat) dan akun login.",
    "Halaman Status Pendaftaran Coach: status menunggu verifikasi admin, alur verifikasi, dan tombol kembali.",
    "Halaman Coach: daftar kelas milik coach beserta skema dan harga, tombol buat kelas baru, form kelas (nama, deskripsi, skema akses, harga, jumlah hari).",
    "Halaman Coach Kelola Hari: daftar hari kelas (judul, jumlah gerakan, status video) dan tombol tambah hari.",
    "Halaman Coach Form Hari: judul hari, hari ke, video URL opsional, dan daftar gerakan (nama, jumlah, satuan).",
    "Halaman Coach Daftar Member: daftar member yang mengikuti kelas coach beserta hari terakhir, progres, dan waktu aktif terakhir.",
    "Halaman Profil Coach (publik): foto, nama, badge terverifikasi, spesialisasi, pengalaman, bio, statistik, pencapaian turunan, dan daftar kelas coach.",
    "Halaman Streak & Pencapaian: jumlah hari beruntun, cara menambah streak, dan daftar badge (3, 7, 30, 100 hari) beserta status tercapai.",
    "Halaman admin: dashboard, kelola member, kelola kelas, hari & gerakan, kelola trainer, verifikasi pendaftaran coach, kelola harga & skema akses, transaksi (termasuk Export CSV).",
    "Halaman admin Export CSV: pilih rentang data (30 hari terakhir, bulan ini, semua data), daftar kolom CSV, tombol Export, dan pratinjau baris.",
    "Halaman Pilih Pembayaran: ringkasan kelas, pilihan metode (QRIS, VA BCA, GoPay, OVO), total bayar, tombol bayar.",
    "Halaman Instruksi Pembayaran: status menunggu pembayaran dengan timer 15 menit, QR/kode pembayaran dan tombol salin, rincian kelas, tombol sudah bayar dan batalkan.",
    "Halaman Pembayaran Sukses: ringkasan order, metode, waktu, total, tombol mulai latihan dan lihat Kelas Saya.",
    "Halaman Pembayaran Gagal: alasan kedaluwarsa/gagal, catatan tidak dikenakan biaya, tombol coba lagi dan kembali.",
    "Halaman Langganan Saya: tanggal mulai, perpanjangan berikutnya, harga per bulan, status aktif, dan tombol batalkan langganan.",
], proto=BULLET)

# ---------- 13. ERD ----------
set_text(P[60], "Diagram ERD akan dilengkapi pada revisi berikutnya.")
add(P[61], [
    "users: data akun dan profil member/coach/admin (id, nama, email, telepon, role: member/coach/admin, foto, status, reminder_enabled, reminder_time, streak_count, streak_last_date).",
    "trainers: data trainer penyusun kelas (id, user_id nullable, nama, bio, foto, spesialisasi, pengalaman_tahun, sertifikat_url).",
    "coach_registrations: pendaftaran coach (id, nama, foto, email, telepon, alamat, pengalaman_tahun, spesialisasi, bio, sertifikat_url, status: pending/disetujui/ditolak, catatan_admin, waktu_daftar).",
    "classes: kelas tutorial gym dari rumah (id, nama, deskripsi, trainer_id nullable, owner_user_id nullable, tipe_akses: gratis/beli/langganan, harga, harga_bulanan, aktif).",
    "class_days: hari latihan berurutan dalam kelas (id, class_id, hari_ke, judul, video_url nullable).",
    "day_exercises: gerakan dalam satu hari latihan (id, day_id, nama, jumlah, satuan).",
    "class_access: hak akses member atas kelas (id, user_id, class_id, tipe: beli/langganan, mulai, berakhir, perpanjangan_berikutnya, auto_perpanjang, status).",
    "day_progress: progres hari member (id, user_id, day_id, selesai_pada).",
    "transactions: transaksi pembayaran (id, user_id, class_id, tipe, jumlah, metode, midtrans_order_id, status: pending/sukses/gagal/kedaluwarsa, waktu, kedaluwarsa_pada).",
    "exercises: gerakan custom milik member (id, user_id, nama, satuan).",
    "daily_plans: target Latihan Harian per waktu sholat (id, user_id, waktu_sholat, aktif).",
    "daily_plan_items: gerakan dan jumlah dalam satu waktu sholat (id, plan_id, exercise_id, jumlah).",
    "daily_checklists: checklist harian (id, user_id, tanggal, plan_item_id, selesai).",
], proto=BULLET)
add(P[62], [
    "trainers 1 - N classes (relasi opsional; kelas boleh tanpa trainer); classes 1 - N class_days; class_days 1 - N day_exercises.",
    "users 1 - N coach_registrations; users 1 - N classes (owner_user_id untuk kelas buatan coach).",
    "users 1 - N class_access; classes 1 - N class_access.",
    "users 1 - N day_progress; class_days 1 - N day_progress.",
    "users 1 - N transactions; classes 1 - N transactions.",
    "users 1 - N exercises.",
    "users 1 - N daily_plans; daily_plans 1 - N daily_plan_items; exercises 1 - N daily_plan_items.",
    "users 1 - N daily_checklists; daily_plan_items 1 - N daily_checklists.",
], proto=BULLET)

# ---------- 14. Technology Stack ----------
add(P[64], ["Dart (Flutter SDK stable)."])
add(P[65], ["Flutter dengan Material Design 3, Riverpod untuk state management, dan go_router untuk navigasi."])
add(P[66], ["Supabase (Auth, PostgreSQL, Storage) dan Midtrans untuk pembayaran (Snap/QRIS/VA) dengan webhook ke "
            "Supabase Edge Function."])
add(P[67], ["Flutter SDK stable, supabase_flutter, midtrans SDK atau REST API, video_player, flutter_local_notifications, "
            "adhan (jadwal sholat otomatis), timezone, dan geolocator."])
add(P[68], ["PostgreSQL (Supabase)."])
add(P[69], ["Visual Studio Code, FigCraft (desain UI melalui MCP), Git, Supabase CLI, Android Studio, dan Midtrans Sandbox."])
add(P[70], ["Supabase Cloud untuk backend; aplikasi dibuild untuk Android dan iOS."])

# ---------- 15. Future Development ----------
add(P[72], [
    "Notifikasi push untuk pengingat latihan dan masa aktif langganan.",
    "Program latihan personal dan paket bundling kelas.",
    "Aplikasi terpisah untuk trainer mengunggah materi.",
    "Komentar dan rating kelas dari member.",
    "Sertifikat penyelesaian kelas.",
], proto=BULLET)
add(P[73], [
    "Firebase Cloud Messaging untuk notifikasi.",
    "Google Fit atau Health Connect untuk data aktivitas.",
    "Midtrans recurring untuk perpanjangan langganan otomatis.",
], proto=BULLET)

doc.save(OUT)
print("saved:", OUT)

# self-check
check = docx.Document(OUT)
text = "\n".join(p.text for p in check.paragraphs)
for bad in ("Lorem", "(Berisi", "GRAFIS"):
    assert bad not in text, f"sisa placeholder: {bad}"
assert len(check.tables) == 3, len(check.tables)
print("self-check ok")
