"""
SCRIPT PEMBERSIHAN V3 - SESUAI GAMBAR DARI USER
1. Rumus Monev -> Instansi diganti inline.
2. Mediacenter -> Ganti header A1 jadi "Nama DB mediacenter", insert kolom B dengan header "Nama sheet 550" lalu isi dengan hasil revisi. Kolom lama (Telepon, dll) geser ke kanan.
"""
import openpyxl
from openpyxl.styles import Alignment, Border, Side
import sys
import shutil
sys.stdout.reconfigure(encoding='utf-8')

# =====================================================================
# DATA DAN MAPPING
# =====================================================================
PD_RESMI = [
    "Badan Kepegawaian dan Pengembangan Sumber Daya Manusia", "Badan Kesatuan Bangsa dan Politik",
    "Badan Penanggulangan Bencana Daerah", "Badan Pendapatan Daerah", "Badan Pengelolaan Keuangan dan Aset Daerah",
    "Badan Perencanaan Pembangunan Daerah", "Badan Riset dan Inovasi Daerah",
    "Bagian Administrasi Perekonomian dan Sumber Daya Alam", "Bagian Hukum dan Kerjasama",
    "Bagian Organisasi", "Bagian Pemerintahan dan Kesejahteraan Rakyat",
    "Bagian Pengadaan Barang/Jasa dan Administrasi Pembangunan", "Bagian Umum, Protokol dan Komunikasi Pimpinan",
    "Dinas Kebudayaan, Kepemudaan dan Olah Raga serta Pariwisata", "Dinas Kependudukan dan Pencatatan Sipil",
    "Dinas Kesehatan", "Dinas Ketahanan Pangan dan Pertanian", "Dinas Komunikasi dan Informatika",
    "Dinas Koperasi Usaha Kecil dan Menengah dan Perdagangan", "Dinas Lingkungan Hidup",
    "Dinas Pemadam Kebakaran dan Penyelamatan", 
    "Dinas Pemberdayaan Perempuan dan Perlindungan Anak serta Pengendalian Penduduk dan Keluarga Berencana",
    "Dinas Penanaman Modal dan Pelayanan Terpadu Satu Pintu", "Dinas Pendidikan", "Dinas Perhubungan",
    "Dinas Perindustrian dan Tenaga Kerja", "Dinas Perpustakaan dan Kearsipan",
    "Dinas Perumahan Rakyat dan Kawasan Permukiman serta Pertanahan", "Dinas Sosial",
    "Dinas Sumber Daya Air dan Bina Marga", "Inspektorat",
    "Kec. Asemrowo", "Kec. Benowo", "Kec. Bubutan", "Kec. Bulak", "Kec. Dukuh Pakis", "Kec. Gayungan",
    "Kec. Genteng", "Kec. Gubeng", "Kec. Gunung Anyar", "Kec. Jambangan", "Kec. Karangpilang", "Kec. Kenjeran",
    "Kec. Krembangan", "Kec. Lakarsantri", "Kec. Mulyorejo", "Kec. Pabean Cantian", "Kec. Pakal", "Kec. Rungkut",
    "Kec. Sambikerep", "Kec. Sawahan", "Kec. Semampir", "Kec. Simokerto", "Kec. Sukolilo", "Kec. Sukomanunggal",
    "Kec. Tambaksari", "Kec. Tandes", "Kec. Tegalsari", "Kec. Tenggilis Mejoyo", "Kec. Wiyung", "Kec. Wonocolo",
    "Kec. Wonokromo", "RSUD Bhakti Dharma Husada", "RSUD Eka Candrarini", "RSUD dr. Mohamad Soewandhie",
    "Satuan Polisi Pamong Praja", "Sekretariat DPRD",
]
PD_SET = set(PD_RESMI)

KEL_TO_KEC = {
    "Kelurahan Asemrowo": "Kec. Asemrowo", "Kelurahan Genting Kalianak": "Kec. Asemrowo", "Kelurahan Tambak Sarioso": "Kec. Asemrowo",
    "Kelurahan Benowo": "Kec. Benowo", "Kelurahan Kandangan": "Kec. Benowo", "Kelurahan Romokalisari": "Kec. Benowo", "Kelurahan Sememi": "Kec. Benowo", "Kelurahan Tambak Oso Wilangun": "Kec. Benowo",
    "Kelurahan Alun-Alun Contong": "Kec. Bubutan", "Kelurahan Bubutan": "Kec. Bubutan", "Kelurahan Gundih": "Kec. Bubutan", "Kelurahan Jepara": "Kec. Bubutan", "Kelurahan Tembok Dukuh": "Kec. Bubutan",
    "Kelurahan Bulak": "Kec. Bulak", "Kelurahan Kedung Cowek": "Kec. Bulak", "Kelurahan Kenjeran": "Kec. Bulak", "Kelurahan Sukolilo Baru": "Kec. Bulak",
    "Kelurahan Dukuh Kupang": "Kec. Dukuh Pakis", "Kelurahan Dukuh Pakis": "Kec. Dukuh Pakis", "Kelurahan Gunung Sari": "Kec. Dukuh Pakis", "Kelurahan Pradah Kali Kendal": "Kec. Dukuh Pakis",
    "Kelurahan Dukuh Menanggal": "Kec. Gayungan", "Kelurahan Gayungan": "Kec. Gayungan", "Kelurahan Ketintang": "Kec. Gayungan", "Kelurahan Menanggal": "Kec. Gayungan",
    "Kelurahan Embong Kaliasin": "Kec. Genteng", "Kelurahan Genteng": "Kec. Genteng", "Kelurahan Kapasari": "Kec. Genteng", "Kelurahan Kedungdoro": "Kec. Genteng", "Kelurahan Ketabang": "Kec. Genteng", "Kelurahan Peneleh": "Kec. Genteng",
    "Kelurahan Airlangga": "Kec. Gubeng", "Kelurahan Baratajaya": "Kec. Gubeng", "Kelurahan Gubeng": "Kec. Gubeng", "Kelurahan Kertajaya": "Kec. Gubeng", "Kelurahan Mojo": "Kec. Gubeng", "Kelurahan Pucang Sewu": "Kec. Gubeng",
    "Kelurahan Gunung Anyar": "Kec. Gunung Anyar", "Kelurahan Gunung Anyar Tambak": "Kec. Gunung Anyar", "Kelurahan Rungkut Menanggal": "Kec. Gunung Anyar", "Kelurahan Rungkut Tengah": "Kec. Gunung Anyar",
    "Kelurahan Jambangan": "Kec. Jambangan", "Kelurahan Karah": "Kec. Jambangan", "Kelurahan Kebonsari": "Kec. Jambangan", "Kelurahan Pagesangan": "Kec. Jambangan",
    "Kelurahan Karangpilang": "Kec. Karangpilang", "Kelurahan Kebraon": "Kec. Karangpilang", "Kelurahan Kedurus": "Kec. Karangpilang", "Kelurahan Waru Gunung": "Kec. Karangpilang",
    "Kelurahan Bulak Banteng": "Kec. Kenjeran", "Kelurahan Sidotopo Wetan": "Kec. Kenjeran", "Kelurahan Tambak Wedi": "Kec. Kenjeran", "Kelurahan Tanah Kali Kedinding": "Kec. Kenjeran",
    "Kelurahan Dupak": "Kec. Krembangan", "Kelurahan Kemayoran": "Kec. Krembangan", "Kelurahan Krembangan Selatan": "Kec. Krembangan", "Kelurahan Krembangan Utara": "Kec. Krembangan", "Kelurahan Morokrembangan": "Kec. Krembangan", "Kelurahan Perak Barat": "Kec. Krembangan",
    "Kelurahan Bangkingan": "Kec. Lakarsantri", "Kelurahan Jeruk": "Kec. Lakarsantri", "Kelurahan Lakarsantri": "Kec. Lakarsantri", "Kelurahan Lidah Kulon": "Kec. Lakarsantri", "Kelurahan Lidah Wetan": "Kec. Lakarsantri", "Kelurahan Sumur Welut": "Kec. Lakarsantri",
    "Kelurahan Dukuh Sutorejo": "Kec. Mulyorejo", "Kelurahan Kalijudan": "Kec. Mulyorejo", "Kelurahan Kalisari": "Kec. Mulyorejo", "Kelurahan Kejawan Putih Tambak": "Kec. Mulyorejo", "Kelurahan Manyar Sabrangan": "Kec. Mulyorejo", "Kelurahan Mulyorejo": "Kec. Mulyorejo",
    "Kelurahan Bongkaran": "Kec. Pabean Cantian", "Kelurahan Kapasan": "Kec. Pabean Cantian", "Kelurahan Nyamplungan": "Kec. Pabean Cantian", "Kelurahan Pegirian": "Kec. Pabean Cantian", "Kelurahan Tanjung Perak": "Kec. Pabean Cantian",
    "Kelurahan Babat Jerawat": "Kec. Pakal", "Kelurahan Pakal": "Kec. Pakal", "Kelurahan Sumber Rejo": "Kec. Pakal",
    "Kelurahan Kalirungkut": "Kec. Rungkut", "Kelurahan Kedung Baruk": "Kec. Rungkut", "Kelurahan Medokan Ayu": "Kec. Rungkut", "Kelurahan Penjaringan Sari": "Kec. Rungkut", "Kelurahan Rungkut Kidul": "Kec. Rungkut", "Kelurahan Wonorejo - Rungkut": "Kec. Rungkut",
    "Kelurahan Bringin": "Kec. Sambikerep", "Kelurahan Lontar": "Kec. Sambikerep", "Kelurahan Made": "Kec. Sambikerep", "Kelurahan Sambikerep": "Kec. Sambikerep",
    "Kelurahan Banyu Urip": "Kec. Sawahan", "Kelurahan Kupang Krajan": "Kec. Sawahan", "Kelurahan Pakis": "Kec. Sawahan", "Kelurahan Petemon": "Kec. Sawahan", "Kelurahan Putat Jaya": "Kec. Sawahan", "Kelurahan Sawahan": "Kec. Sawahan",
    "Kelurahan Ampel": "Kec. Semampir", "Kelurahan Sidotopo": "Kec. Semampir", "Kelurahan Ujung": "Kec. Semampir", "Kelurahan Wonokusumo": "Kec. Semampir",
    "Kelurahan Kapas Madya Baru": "Kec. Simokerto", "Kelurahan Sidodadi": "Kec. Simokerto", "Kelurahan Simokerto": "Kec. Simokerto", "Kelurahan Simolawang": "Kec. Simokerto", "Kelurahan Tambak Rejo": "Kec. Simokerto",
    "Kelurahan Gebang Putih": "Kec. Sukolilo", "Kelurahan Keputih": "Kec. Sukolilo", "Kelurahan Klampis Ngasem": "Kec. Sukolilo", "Kelurahan Medokan Semampir": "Kec. Sukolilo", "Kelurahan Menur Pumpungan": "Kec. Sukolilo", "Kelurahan Nginden Jangkungan": "Kec. Sukolilo", "Kelurahan Semolowaru": "Kec. Sukolilo",
    "Kelurahan Putat Gede": "Kec. Sukomanunggal", "Kelurahan Simomulyo": "Kec. Sukomanunggal", "Kelurahan Simomulyo Baru": "Kec. Sukomanunggal", "Kelurahan Sonokwijenan": "Kec. Sukomanunggal", "Kelurahan Sukomanunggal": "Kec. Sukomanunggal", "Kelurahan Tanjung Sari": "Kec. Sukomanunggal",
    "Kelurahan Dukuh Setro": "Kec. Tambaksari", "Kelurahan Gading": "Kec. Tambaksari", "Kelurahan Pacar Keling": "Kec. Tambaksari", "Kelurahan Pacar Kembang": "Kec. Tambaksari", "Kelurahan Ploso": "Kec. Tambaksari", "Kelurahan Rangkah": "Kec. Tambaksari", "Kelurahan Tambaksari": "Kec. Tambaksari",
    "Kelurahan Balongsari": "Kec. Tandes", "Kelurahan Banjar Sugihan": "Kec. Tandes", "Kelurahan Karangpoh": "Kec. Tandes", "Kelurahan Manukan Kulon": "Kec. Tandes", "Kelurahan Manukan Wetan": "Kec. Tandes", "Kelurahan Tandes": "Kec. Tandes",
    "Kelurahan dr. Soetomo": "Kec. Tegalsari", "Kelurahan Keputran": "Kec. Tegalsari", "Kelurahan Tegalsari": "Kec. Tegalsari", "Kelurahan Wonorejo-Tegalsari": "Kec. Tegalsari",
    "Kelurahan Kendangsari": "Kec. Tenggilis Mejoyo", "Kelurahan Kutisari": "Kec. Tenggilis Mejoyo", "Kelurahan Panjang Jiwo": "Kec. Tenggilis Mejoyo", "Kelurahan Tenggilis Mejoyo": "Kec. Tenggilis Mejoyo",
    "Kelurahan Balas Klumprik": "Kec. Wiyung", "Kelurahan Babatan": "Kec. Wiyung", "Kelurahan Jajar Tunggal": "Kec. Wiyung", "Kelurahan Wiyung": "Kec. Wiyung",
    "Kelurahan Bendul Merisi": "Kec. Wonocolo", "Kelurahan Jemur Wonosari": "Kec. Wonocolo", "Kelurahan Margorejo": "Kec. Wonocolo", "Kelurahan Sidosermo": "Kec. Wonocolo", "Kelurahan Siwalankerto": "Kec. Wonocolo",
    "Kelurahan Darmo": "Kec. Wonokromo", "Kelurahan Jagir": "Kec. Wonokromo", "Kelurahan Ngagel": "Kec. Wonokromo", "Kelurahan Ngagel Rejo": "Kec. Wonokromo", "Kelurahan Sawunggaling": "Kec. Wonokromo", "Kelurahan Wonokromo": "Kec. Wonokromo",
}

NAMA_KOREKSI = {
    "Badan Perencanaan Pembangunan Daerah Penelitian dan Pengembangan": "Badan Perencanaan Pembangunan Daerah",
    "Bagian Perekonomian dan Sumber Daya Alam": "Bagian Administrasi Perekonomian dan Sumber Daya Alam",
    "Bagian Umum Protokol dan Komunikasi Pimpinan": "Bagian Umum, Protokol dan Komunikasi Pimpinan",
    "Dinas Kebudayaan Kepemudaan dan Olahraga serta Pariwisata": "Dinas Kebudayaan, Kepemudaan dan Olah Raga serta Pariwisata",
    "Asisten Pemerintahan dan Kesejahteraan Rakyat": "Bagian Pemerintahan dan Kesejahteraan Rakyat",
    "Asisten Perekonomian dan Pembangunan": "Bagian Pengadaan Barang/Jasa dan Administrasi Pembangunan",
    "Asisten Administrasi Umum": "Bagian Umum, Protokol dan Komunikasi Pimpinan",
    "Sekretariat Daerah": "Bagian Umum, Protokol dan Komunikasi Pimpinan",
    "Kecamatan Karang Pilang": "Kec. Karangpilang",
}

GARBAGE = {"Sonokwijr", "mul", "nyampli"}

def clean_instansi(val):
    if not val or not isinstance(val, str): return val
    name = val.strip()
    if not name or name == "Nama": return name
    if name in PD_SET: return name
    if name in GARBAGE: return ""
    if name in NAMA_KOREKSI: return NAMA_KOREKSI[name]
    if name in KEL_TO_KEC: return KEL_TO_KEC[name]
    if name.startswith("Kecamatan "):
        kec = "Kec. " + name.replace("Kecamatan ", "")
        if kec in PD_SET: return kec
    return name

def apply_formatting(ws):
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    center_aligned_text = Alignment(horizontal='center', vertical='center', wrap_text=True)
    column_widths = {}

    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
        for cell in row:
            if cell.value is not None or ws.cell(row=1, column=cell.column).value is not None:
                cell.border = thin_border
                cell.alignment = center_aligned_text
                if cell.value:
                    lines = str(cell.value).split('\n')
                    max_len = max(len(str(line)) for line in lines)
                    if max_len > 40: max_len = 40
                    if max_len < 10: max_len = 10  # minimum width
                    current_max = column_widths.get(cell.column_letter, 0)
                    if max_len > current_max:
                        column_widths[cell.column_letter] = max_len

    for col_letter, width in column_widths.items():
        ws.column_dimensions[col_letter].width = width + 3

# =====================================================================
# 1. RUMUS MONEV
# =====================================================================
print("Mempersiapkan: rumus monev apr-jun 26 - SUDAH REVISI.xlsx")
wb_rm = openpyxl.load_workbook("rumus monev apr-jun 26_BACKUP.xlsx")
ws_rm = wb_rm[wb_rm.sheetnames[0]]

# Replace inline Instansi column (col 12 / L)
for r in range(2, ws_rm.max_row + 1):
    cell = ws_rm.cell(row=r, column=12)
    new_val = clean_instansi(cell.value)
    if new_val != cell.value:
        cell.value = new_val

apply_formatting(ws_rm)
wb_rm.save("rumus monev apr-jun 26 - SUDAH REVISI.xlsx")
wb_rm.close()
print("✅ Rumus Monev Selesai!")

# =====================================================================
# 2. MEDIACENTER
# =====================================================================
print("\nMempersiapkan: mediacenter.instansi 2026 - SUDAH REVISI.xlsx")
wb_mc = openpyxl.load_workbook("mediacenter.instansi 2026_BACKUP.xlsx")
ws_mc = wb_mc[wb_mc.sheetnames[0]]

# Insert column at index 2 (Column B)
ws_mc.insert_cols(2)

# Set the new headers exactly as requested
ws_mc.cell(row=1, column=1).value = "Nama DB mediacenter"
ws_mc.cell(row=1, column=2).value = "Nama sheet 550"

# Fill in the cleaned values into Column B
for r in range(2, ws_mc.max_row + 1):
    original_val = ws_mc.cell(row=r, column=1).value
    cleaned_val = clean_instansi(original_val)
    if cleaned_val:
        ws_mc.cell(row=r, column=2).value = cleaned_val

apply_formatting(ws_mc)
wb_mc.save("mediacenter.instansi 2026 - SUDAH REVISI.xlsx")
wb_mc.close()
print("✅ Mediacenter Selesai!")
