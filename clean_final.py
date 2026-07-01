"""
==========================================================================
SCRIPT PEMBERSIHAN FINAL - MEDIACENTER + RUMUS MONEV
Isi data tetap utuh. Hanya nama instansi yang dirapikan.
Acuan: daftar PD Sheet 550 PILIHAN
==========================================================================
"""
import openpyxl
import sys
import shutil
sys.stdout.reconfigure(encoding='utf-8')

# =====================================================================
# DAFTAR PD RESMI DARI SHEET 550 PILIHAN (67 entries)
# =====================================================================
PD_RESMI = [
    "Badan Kepegawaian dan Pengembangan Sumber Daya Manusia",
    "Badan Kesatuan Bangsa dan Politik",
    "Badan Penanggulangan Bencana Daerah",
    "Badan Pendapatan Daerah",
    "Badan Pengelolaan Keuangan dan Aset Daerah",
    "Badan Perencanaan Pembangunan Daerah",
    "Badan Riset dan Inovasi Daerah",
    "Bagian Administrasi Perekonomian dan Sumber Daya Alam",
    "Bagian Hukum dan Kerjasama",
    "Bagian Organisasi",
    "Bagian Pemerintahan dan Kesejahteraan Rakyat",
    "Bagian Pengadaan Barang/Jasa dan Administrasi Pembangunan",
    "Bagian Umum, Protokol dan Komunikasi Pimpinan",
    "Dinas Kebudayaan, Kepemudaan dan Olah Raga serta Pariwisata",
    "Dinas Kependudukan dan Pencatatan Sipil",
    "Dinas Kesehatan",
    "Dinas Ketahanan Pangan dan Pertanian",
    "Dinas Komunikasi dan Informatika",
    "Dinas Koperasi Usaha Kecil dan Menengah dan Perdagangan",
    "Dinas Lingkungan Hidup",
    "Dinas Pemadam Kebakaran dan Penyelamatan",
    "Dinas Pemberdayaan Perempuan dan Perlindungan Anak serta Pengendalian Penduduk dan Keluarga Berencana",
    "Dinas Penanaman Modal dan Pelayanan Terpadu Satu Pintu",
    "Dinas Pendidikan",
    "Dinas Perhubungan",
    "Dinas Perindustrian dan Tenaga Kerja",
    "Dinas Perpustakaan dan Kearsipan",
    "Dinas Perumahan Rakyat dan Kawasan Permukiman serta Pertanahan",
    "Dinas Sosial",
    "Dinas Sumber Daya Air dan Bina Marga",
    "Inspektorat",
    "Kec. Asemrowo",
    "Kec. Benowo",
    "Kec. Bubutan",
    "Kec. Bulak",
    "Kec. Dukuh Pakis",
    "Kec. Gayungan",
    "Kec. Genteng",
    "Kec. Gubeng",
    "Kec. Gunung Anyar",
    "Kec. Jambangan",
    "Kec. Karangpilang",
    "Kec. Kenjeran",
    "Kec. Krembangan",
    "Kec. Lakarsantri",
    "Kec. Mulyorejo",
    "Kec. Pabean Cantian",
    "Kec. Pakal",
    "Kec. Rungkut",
    "Kec. Sambikerep",
    "Kec. Sawahan",
    "Kec. Semampir",
    "Kec. Simokerto",
    "Kec. Sukolilo",
    "Kec. Sukomanunggal",
    "Kec. Tambaksari",
    "Kec. Tandes",
    "Kec. Tegalsari",
    "Kec. Tenggilis Mejoyo",
    "Kec. Wiyung",
    "Kec. Wonocolo",
    "Kec. Wonokromo",
    "RSUD Bhakti Dharma Husada",
    "RSUD Eka Candrarini",
    "RSUD dr. Mohamad Soewandhie",
    "Satuan Polisi Pamong Praja",
    "Sekretariat DPRD",
]
PD_SET = set(PD_RESMI)

# =====================================================================
# PETA KOREKSI NAMA DINAS/BADAN
# =====================================================================
NAMA_KOREKSI = {
    # Dinas/Badan
    "Badan Perencanaan Pembangunan Daerah Penelitian dan Pengembangan": "Badan Perencanaan Pembangunan Daerah",
    "Bagian Perekonomian dan Sumber Daya Alam": "Bagian Administrasi Perekonomian dan Sumber Daya Alam",
    "Bagian Umum Protokol dan Komunikasi Pimpinan": "Bagian Umum, Protokol dan Komunikasi Pimpinan",
    "Dinas Kebudayaan Kepemudaan dan Olahraga serta Pariwisata": "Dinas Kebudayaan, Kepemudaan dan Olah Raga serta Pariwisata",
    # Asisten -> Bagian
    "Asisten Pemerintahan dan Kesejahteraan Rakyat": "Bagian Pemerintahan dan Kesejahteraan Rakyat",
    "Asisten Perekonomian dan Pembangunan": "Bagian Pengadaan Barang/Jasa dan Administrasi Pembangunan",
    "Asisten Administrasi Umum": "Bagian Umum, Protokol dan Komunikasi Pimpinan",
    # Sekretariat Daerah
    "Sekretariat Daerah": "Bagian Umum, Protokol dan Komunikasi Pimpinan",
    # Kecamatan khusus (typo)
    "Kecamatan Karang Pilang": "Kec. Karangpilang",
}

# =====================================================================
# PETA KELURAHAN -> KECAMATAN PEMBINA (153 kelurahan Surabaya)
# =====================================================================
KEL_TO_KEC = {
    # Kec. Asemrowo
    "Kelurahan Asemrowo": "Kec. Asemrowo",
    "Kelurahan Genting Kalianak": "Kec. Asemrowo",
    "Kelurahan Tambak Sarioso": "Kec. Asemrowo",
    # Kec. Benowo
    "Kelurahan Benowo": "Kec. Benowo",
    "Kelurahan Kandangan": "Kec. Benowo",
    "Kelurahan Romokalisari": "Kec. Benowo",
    "Kelurahan Sememi": "Kec. Benowo",
    "Kelurahan Tambak Oso Wilangun": "Kec. Benowo",
    # Kec. Bubutan
    "Kelurahan Alun-Alun Contong": "Kec. Bubutan",
    "Kelurahan Bubutan": "Kec. Bubutan",
    "Kelurahan Gundih": "Kec. Bubutan",
    "Kelurahan Jepara": "Kec. Bubutan",
    "Kelurahan Tembok Dukuh": "Kec. Bubutan",
    # Kec. Bulak
    "Kelurahan Bulak": "Kec. Bulak",
    "Kelurahan Kedung Cowek": "Kec. Bulak",
    "Kelurahan Kenjeran": "Kec. Bulak",
    "Kelurahan Sukolilo Baru": "Kec. Bulak",
    # Kec. Dukuh Pakis
    "Kelurahan Dukuh Kupang": "Kec. Dukuh Pakis",
    "Kelurahan Dukuh Pakis": "Kec. Dukuh Pakis",
    "Kelurahan Gunung Sari": "Kec. Dukuh Pakis",
    "Kelurahan Pradah Kali Kendal": "Kec. Dukuh Pakis",
    # Kec. Gayungan
    "Kelurahan Dukuh Menanggal": "Kec. Gayungan",
    "Kelurahan Gayungan": "Kec. Gayungan",
    "Kelurahan Ketintang": "Kec. Gayungan",
    "Kelurahan Menanggal": "Kec. Gayungan",
    # Kec. Genteng
    "Kelurahan Embong Kaliasin": "Kec. Genteng",
    "Kelurahan Genteng": "Kec. Genteng",
    "Kelurahan Kapasari": "Kec. Genteng",
    "Kelurahan Kedungdoro": "Kec. Genteng",
    "Kelurahan Ketabang": "Kec. Genteng",
    "Kelurahan Peneleh": "Kec. Genteng",
    # Kec. Gubeng
    "Kelurahan Airlangga": "Kec. Gubeng",
    "Kelurahan Baratajaya": "Kec. Gubeng",
    "Kelurahan Gubeng": "Kec. Gubeng",
    "Kelurahan Kertajaya": "Kec. Gubeng",
    "Kelurahan Mojo": "Kec. Gubeng",
    "Kelurahan Pucang Sewu": "Kec. Gubeng",
    # Kec. Gunung Anyar
    "Kelurahan Gunung Anyar": "Kec. Gunung Anyar",
    "Kelurahan Gunung Anyar Tambak": "Kec. Gunung Anyar",
    "Kelurahan Rungkut Menanggal": "Kec. Gunung Anyar",
    "Kelurahan Rungkut Tengah": "Kec. Gunung Anyar",
    # Kec. Jambangan
    "Kelurahan Jambangan": "Kec. Jambangan",
    "Kelurahan Karah": "Kec. Jambangan",
    "Kelurahan Kebonsari": "Kec. Jambangan",
    "Kelurahan Pagesangan": "Kec. Jambangan",
    # Kec. Karangpilang
    "Kelurahan Karangpilang": "Kec. Karangpilang",
    "Kelurahan Kebraon": "Kec. Karangpilang",
    "Kelurahan Kedurus": "Kec. Karangpilang",
    "Kelurahan Waru Gunung": "Kec. Karangpilang",
    # Kec. Kenjeran
    "Kelurahan Bulak Banteng": "Kec. Kenjeran",
    "Kelurahan Sidotopo Wetan": "Kec. Kenjeran",
    "Kelurahan Tambak Wedi": "Kec. Kenjeran",
    "Kelurahan Tanah Kali Kedinding": "Kec. Kenjeran",
    # Kec. Krembangan
    "Kelurahan Dupak": "Kec. Krembangan",
    "Kelurahan Kemayoran": "Kec. Krembangan",
    "Kelurahan Krembangan Selatan": "Kec. Krembangan",
    "Kelurahan Krembangan Utara": "Kec. Krembangan",
    "Kelurahan Morokrembangan": "Kec. Krembangan",
    "Kelurahan Perak Barat": "Kec. Krembangan",
    # Kec. Lakarsantri
    "Kelurahan Bangkingan": "Kec. Lakarsantri",
    "Kelurahan Jeruk": "Kec. Lakarsantri",
    "Kelurahan Lakarsantri": "Kec. Lakarsantri",
    "Kelurahan Lidah Kulon": "Kec. Lakarsantri",
    "Kelurahan Lidah Wetan": "Kec. Lakarsantri",
    "Kelurahan Sumur Welut": "Kec. Lakarsantri",
    # Kec. Mulyorejo
    "Kelurahan Dukuh Sutorejo": "Kec. Mulyorejo",
    "Kelurahan Kalijudan": "Kec. Mulyorejo",
    "Kelurahan Kalisari": "Kec. Mulyorejo",
    "Kelurahan Kejawan Putih Tambak": "Kec. Mulyorejo",
    "Kelurahan Manyar Sabrangan": "Kec. Mulyorejo",
    "Kelurahan Mulyorejo": "Kec. Mulyorejo",
    # Kec. Pabean Cantian
    "Kelurahan Bongkaran": "Kec. Pabean Cantian",
    "Kelurahan Kapasan": "Kec. Pabean Cantian",
    "Kelurahan Nyamplungan": "Kec. Pabean Cantian",
    "Kelurahan Pegirian": "Kec. Pabean Cantian",
    "Kelurahan Tanjung Perak": "Kec. Pabean Cantian",
    # Kec. Pakal
    "Kelurahan Babat Jerawat": "Kec. Pakal",
    "Kelurahan Pakal": "Kec. Pakal",
    "Kelurahan Sumber Rejo": "Kec. Pakal",
    # Kec. Rungkut
    "Kelurahan Kalirungkut": "Kec. Rungkut",
    "Kelurahan Kedung Baruk": "Kec. Rungkut",
    "Kelurahan Medokan Ayu": "Kec. Rungkut",
    "Kelurahan Penjaringan Sari": "Kec. Rungkut",
    "Kelurahan Rungkut Kidul": "Kec. Rungkut",
    "Kelurahan Wonorejo - Rungkut": "Kec. Rungkut",
    # Kec. Sambikerep
    "Kelurahan Bringin": "Kec. Sambikerep",
    "Kelurahan Lontar": "Kec. Sambikerep",
    "Kelurahan Made": "Kec. Sambikerep",
    "Kelurahan Sambikerep": "Kec. Sambikerep",
    # Kec. Sawahan
    "Kelurahan Banyu Urip": "Kec. Sawahan",
    "Kelurahan Kupang Krajan": "Kec. Sawahan",
    "Kelurahan Pakis": "Kec. Sawahan",
    "Kelurahan Petemon": "Kec. Sawahan",
    "Kelurahan Putat Jaya": "Kec. Sawahan",
    "Kelurahan Sawahan": "Kec. Sawahan",
    # Kec. Semampir
    "Kelurahan Ampel": "Kec. Semampir",
    "Kelurahan Sidotopo": "Kec. Semampir",
    "Kelurahan Ujung": "Kec. Semampir",
    "Kelurahan Wonokusumo": "Kec. Semampir",
    # Kec. Simokerto
    "Kelurahan Kapas Madya Baru": "Kec. Simokerto",
    "Kelurahan Sidodadi": "Kec. Simokerto",
    "Kelurahan Simokerto": "Kec. Simokerto",
    "Kelurahan Simolawang": "Kec. Simokerto",
    "Kelurahan Tambak Rejo": "Kec. Simokerto",
    # Kec. Sukolilo
    "Kelurahan Gebang Putih": "Kec. Sukolilo",
    "Kelurahan Keputih": "Kec. Sukolilo",
    "Kelurahan Klampis Ngasem": "Kec. Sukolilo",
    "Kelurahan Medokan Semampir": "Kec. Sukolilo",
    "Kelurahan Menur Pumpungan": "Kec. Sukolilo",
    "Kelurahan Nginden Jangkungan": "Kec. Sukolilo",
    "Kelurahan Semolowaru": "Kec. Sukolilo",
    # Kec. Sukomanunggal
    "Kelurahan Putat Gede": "Kec. Sukomanunggal",
    "Kelurahan Simomulyo": "Kec. Sukomanunggal",
    "Kelurahan Simomulyo Baru": "Kec. Sukomanunggal",
    "Kelurahan Sonokwijenan": "Kec. Sukomanunggal",
    "Kelurahan Sukomanunggal": "Kec. Sukomanunggal",
    "Kelurahan Tanjung Sari": "Kec. Sukomanunggal",
    # Kec. Tambaksari
    "Kelurahan Dukuh Setro": "Kec. Tambaksari",
    "Kelurahan Gading": "Kec. Tambaksari",
    "Kelurahan Pacar Keling": "Kec. Tambaksari",
    "Kelurahan Pacar Kembang": "Kec. Tambaksari",
    "Kelurahan Ploso": "Kec. Tambaksari",
    "Kelurahan Rangkah": "Kec. Tambaksari",
    "Kelurahan Tambaksari": "Kec. Tambaksari",
    # Kec. Tandes
    "Kelurahan Balongsari": "Kec. Tandes",
    "Kelurahan Banjar Sugihan": "Kec. Tandes",
    "Kelurahan Karangpoh": "Kec. Tandes",
    "Kelurahan Manukan Kulon": "Kec. Tandes",
    "Kelurahan Manukan Wetan": "Kec. Tandes",
    "Kelurahan Tandes": "Kec. Tandes",
    # Kec. Tegalsari
    "Kelurahan dr. Soetomo": "Kec. Tegalsari",
    "Kelurahan Keputran": "Kec. Tegalsari",
    "Kelurahan Tegalsari": "Kec. Tegalsari",
    "Kelurahan Wonorejo-Tegalsari": "Kec. Tegalsari",
    # Kec. Tenggilis Mejoyo
    "Kelurahan Kendangsari": "Kec. Tenggilis Mejoyo",
    "Kelurahan Kutisari": "Kec. Tenggilis Mejoyo",
    "Kelurahan Panjang Jiwo": "Kec. Tenggilis Mejoyo",
    "Kelurahan Tenggilis Mejoyo": "Kec. Tenggilis Mejoyo",
    # Kec. Wiyung
    "Kelurahan Balas Klumprik": "Kec. Wiyung",
    "Kelurahan Babatan": "Kec. Wiyung",
    "Kelurahan Jajar Tunggal": "Kec. Wiyung",
    "Kelurahan Wiyung": "Kec. Wiyung",
    # Kec. Wonocolo
    "Kelurahan Bendul Merisi": "Kec. Wonocolo",
    "Kelurahan Jemur Wonosari": "Kec. Wonocolo",
    "Kelurahan Margorejo": "Kec. Wonocolo",
    "Kelurahan Sidosermo": "Kec. Wonocolo",
    "Kelurahan Siwalankerto": "Kec. Wonocolo",
    # Kec. Wonokromo
    "Kelurahan Darmo": "Kec. Wonokromo",
    "Kelurahan Jagir": "Kec. Wonokromo",
    "Kelurahan Ngagel": "Kec. Wonokromo",
    "Kelurahan Ngagel Rejo": "Kec. Wonokromo",
    "Kelurahan Sawunggaling": "Kec. Wonokromo",
    "Kelurahan Wonokromo": "Kec. Wonokromo",
}

# Gabung semua peta koreksi
ALL_CORRECTIONS = {}
ALL_CORRECTIONS.update(NAMA_KOREKSI)
ALL_CORRECTIONS.update(KEL_TO_KEC)

# Tambah: semua "Kecamatan X" -> "Kec. X" otomatis
KEC_NAMES = [
    "Asemrowo", "Benowo", "Bubutan", "Bulak", "Dukuh Pakis",
    "Gayungan", "Genteng", "Gubeng", "Gunung Anyar", "Jambangan",
    "Karangpilang", "Kenjeran", "Krembangan", "Lakarsantri", "Mulyorejo",
    "Pabean Cantian", "Pakal", "Rungkut", "Sambikerep", "Sawahan",
    "Semampir", "Simokerto", "Sukolilo", "Sukomanunggal", "Tambaksari",
    "Tandes", "Tegalsari", "Tenggilis Mejoyo", "Wiyung", "Wonocolo", "Wonokromo",
]
for kn in KEC_NAMES:
    ALL_CORRECTIONS[f"Kecamatan {kn}"] = f"Kec. {kn}"

# Entry rusak
GARBAGE = {"Sonokwijr", "mul", "nyampli"}

def clean_instansi(val):
    """Kembalikan (nama_baru, alasan) atau (None, None) jika sudah benar."""
    if not val or not isinstance(val, str):
        return None, None
    name = val.strip()
    if not name or name == "Nama":
        return None, None
    # Sudah benar
    if name in PD_SET:
        return None, None
    # Garbage
    if name in GARBAGE:
        return "", "Entry rusak dihapus"
    # Ada di peta koreksi
    if name in ALL_CORRECTIONS:
        return ALL_CORRECTIONS[name], f"'{name}' → '{ALL_CORRECTIONS[name]}'"
    # Kecamatan format umum yang belum di peta
    if name.startswith("Kecamatan "):
        kec = "Kec. " + name.replace("Kecamatan ", "")
        if kec in PD_SET:
            return kec, f"'{name}' → '{kec}'"
    # Kelurahan yang belum di peta
    if name.startswith("Kelurahan "):
        return None, f"⚠️ KELURAHAN TIDAK DIKENALI: '{name}'"
    return None, f"⚠️ NAMA TIDAK DIKENALI: '{name}'"


# =====================================================================
# PROSES 1: MEDIACENTER
# =====================================================================
print("=" * 80)
print("📋 PROSES 1: MEMBERSIHKAN mediacenter.instansi 2026.xlsx")
print("=" * 80)

# Restore from backup first (start from original)
shutil.copy2("mediacenter.instansi 2026_BACKUP.xlsx", "mediacenter.instansi 2026.xlsx")
print("✅ Restored dari backup (mulai dari data asli)")

wb_mc = openpyxl.load_workbook("mediacenter.instansi 2026.xlsx")
ws_mc = wb_mc[wb_mc.sheetnames[0]]

mc_changes = []
mc_warnings = []
for r in range(2, ws_mc.max_row + 1):
    cell = ws_mc.cell(row=r, column=1)
    new_val, reason = clean_instansi(cell.value)
    if new_val is not None:
        old = cell.value
        cell.value = new_val if new_val else None
        mc_changes.append((r, old, new_val))
    elif reason and "⚠️" in reason:
        mc_warnings.append((r, reason))

wb_mc.save("mediacenter.instansi 2026.xlsx")
wb_mc.close()

print(f"✅ Total perubahan: {len(mc_changes)}")
print(f"⚠️  Warning: {len(mc_warnings)}")
for r, old, new in mc_changes[:10]:
    print(f"   Row {r}: '{old}' → '{new}'")
if len(mc_changes) > 10:
    print(f"   ... dan {len(mc_changes)-10} perubahan lainnya")
for r, w in mc_warnings:
    print(f"   {w}")


# =====================================================================
# PROSES 2: RUMUS MONEV
# =====================================================================
print("\n" + "=" * 80)
print("📋 PROSES 2: MEMBERSIHKAN rumus monev apr-jun 26.xlsx")
print("=" * 80)

# Backup rumus monev
shutil.copy2("rumus monev apr-jun 26.xlsx", "rumus monev apr-jun 26_BACKUP.xlsx")
print("✅ Backup created: rumus monev apr-jun 26_BACKUP.xlsx")

wb_rm = openpyxl.load_workbook("rumus monev apr-jun 26.xlsx")
ws_rm = wb_rm[wb_rm.sheetnames[0]]

rm_changes = []
rm_warnings = []
# Kolom 12 = Instansi
for r in range(2, ws_rm.max_row + 1):
    cell = ws_rm.cell(row=r, column=12)
    new_val, reason = clean_instansi(cell.value)
    if new_val is not None:
        old = cell.value
        cell.value = new_val if new_val else None
        rm_changes.append((r, old, new_val))
    elif reason and "⚠️" in reason:
        rm_warnings.append((r, reason))

wb_rm.save("rumus monev apr-jun 26.xlsx")
wb_rm.close()

print(f"✅ Total perubahan: {len(rm_changes)}")
print(f"⚠️  Warning: {len(rm_warnings)}")
for r, old, new in rm_changes[:10]:
    print(f"   Row {r}: '{old}' → '{new}'")
if len(rm_changes) > 10:
    print(f"   ... dan {len(rm_changes)-10} perubahan lainnya")
for r, w in rm_warnings:
    print(f"   {w}")


# =====================================================================
# VALIDASI AKHIR KEDUA FILE
# =====================================================================
print("\n" + "=" * 80)
print("🔍 VALIDASI AKHIR")
print("=" * 80)

# Validasi mediacenter
wb_mc2 = openpyxl.load_workbook("mediacenter.instansi 2026.xlsx", data_only=True)
ws_mc2 = wb_mc2[wb_mc2.sheetnames[0]]
mc_issues = []
for r in range(2, ws_mc2.max_row + 1):
    v = ws_mc2.cell(row=r, column=1).value
    if v and isinstance(v, str) and v.strip() and v.strip() not in PD_SET:
        mc_issues.append(f"Row {r}: '{v.strip()}'")
wb_mc2.close()

print(f"\n📄 mediacenter.instansi 2026.xlsx:")
if mc_issues:
    print(f"   ❌ {len(mc_issues)} nama belum sesuai PD:")
    for issue in mc_issues:
        print(f"      {issue}")
else:
    print("   ✅ ZERO ERROR — Semua nama instansi sesuai PD Sheet 550!")

# Validasi rumus monev
wb_rm2 = openpyxl.load_workbook("rumus monev apr-jun 26.xlsx", data_only=True)
ws_rm2 = wb_rm2[wb_rm2.sheetnames[0]]
rm_issues = []
for r in range(2, ws_rm2.max_row + 1):
    v = ws_rm2.cell(row=r, column=12).value
    if v and isinstance(v, str) and v.strip() and v.strip() not in PD_SET:
        rm_issues.append(f"Row {r}: '{v.strip()}'")
wb_rm2.close()

print(f"\n📄 rumus monev apr-jun 26.xlsx:")
if rm_issues:
    print(f"   ❌ {len(rm_issues)} nama belum sesuai PD:")
    for issue in rm_issues[:20]:
        print(f"      {issue}")
    if len(rm_issues) > 20:
        print(f"      ... dan {len(rm_issues)-20} lainnya")
else:
    print("   ✅ ZERO ERROR — Semua nama instansi sesuai PD Sheet 550!")

print("\n" + "=" * 80)
print("✅ SELESAI! Kedua file sudah dirapikan.")
print("=" * 80)
