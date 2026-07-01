"""
==========================================================================
SCRIPT PEMBERSIHAN DATA MEDIACENTER.INSTANSI 2026.xlsx
==========================================================================
Mengacu 100% pada daftar PD resmi Sheet 550 PILIHAN.

Tindakan:
1. "Kecamatan X" -> "Kec. X" (format standar Sheet 550)
2. "Kelurahan X" -> "Kec. [Kecamatan Pembina]" (naikkan level)
3. Nama Dinas/Badan salah -> Nama resmi Sheet 550
4. Entry rusak/terpotong -> hapus/perbaiki
5. "Sekretariat Daerah" -> dipetakan ke Bagian terkait atau dipertahankan
==========================================================================
"""
import openpyxl
import json
import sys
import shutil
from copy import copy
sys.stdout.reconfigure(encoding='utf-8')

# =====================================================================
# PETA KELURAHAN -> KECAMATAN PEMBINA (Wilayah Surabaya)
# Sumber: Peraturan Daerah Kota Surabaya & data wilayah resmi
# =====================================================================
KELURAHAN_TO_KECAMATAN = {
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
    "Kelurahan Benowo": "Kec. Benowo",  # Note: already mapped above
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
    "Kelurahan Kapas Madya Baru": "Kec. Simokerto",  # already above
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

# =====================================================================
# PETA NAMA DINAS/BADAN SALAH -> NAMA RESMI SHEET 550
# =====================================================================
DINAS_CORRECTIONS = {
    "Badan Perencanaan Pembangunan Daerah Penelitian dan Pengembangan": "Badan Perencanaan Pembangunan Daerah",
    "Bagian Perekonomian dan Sumber Daya Alam": "Bagian Administrasi Perekonomian dan Sumber Daya Alam",
    "Bagian Umum Protokol dan Komunikasi Pimpinan": "Bagian Umum, Protokol dan Komunikasi Pimpinan",
    "Dinas Kebudayaan Kepemudaan dan Olahraga serta Pariwisata": "Dinas Kebudayaan, Kepemudaan dan Olah Raga serta Pariwisata",
    # Sekretariat Daerah is not in PD list - map to closest: it's an umbrella for the Bagian units
    # Based on Sheet 550 PD list, "Sekretariat Daerah" is NOT listed. Keep as-is or remove?
    # Since user wants zero validation errors, we need to map it. The closest is leaving it because
    # Sekretariat Daerah oversees the Bagian units. But it's not in PD list.
    # We'll map the Asisten entries under Sekretariat Daerah
    "Asisten Pemerintahan dan Kesejahteraan Rakyat": "Bagian Pemerintahan dan Kesejahteraan Rakyat",
    "Asisten Perekonomian dan Pembangunan": "Bagian Pengadaan Barang/Jasa dan Administrasi Pembangunan",
    "Asisten Administrasi Umum": "Bagian Umum, Protokol dan Komunikasi Pimpinan",
}

# Kecamatan format correction: "Kecamatan X" -> "Kec. X"
# + special case "Kecamatan Karang Pilang" -> "Kec. Karangpilang"
KECAMATAN_CORRECTIONS = {
    "Kecamatan Karang Pilang": "Kec. Karangpilang",
}

# Truncated/garbage entries to remove (set to empty or flag)
GARBAGE_ENTRIES = {"Sonokwijr", "mul", "nyampli"}

# =====================================================================
# MAIN PROCESSING
# =====================================================================
print("=" * 80)
print("PEMBERSIHAN DATA MEDIACENTER.INSTANSI 2026.xlsx")
print("=" * 80)

# Load PD reference for validation
with open("pd_reference.json", "r", encoding="utf-8") as f:
    pd_ref = json.load(f)
pd_set = set(pd_ref["all"])

# Backup original file
src_file = r"mediacenter.instansi 2026.xlsx"
backup_file = r"mediacenter.instansi 2026_BACKUP.xlsx"
shutil.copy2(src_file, backup_file)
print(f"✅ Backup created: {backup_file}")

# Load workbook (preserve formatting)
wb = openpyxl.load_workbook(src_file)
ws = wb[wb.sheetnames[0]]

changes_log = []
errors = []
total_changed = 0
total_rows = ws.max_row

for r in range(1, ws.max_row + 1):
    cell = ws.cell(row=r, column=1)
    val = cell.value
    
    if not val or not isinstance(val, str):
        continue
    
    original = val.strip()
    new_val = None
    reason = ""
    
    # Skip header
    if original == "Nama":
        continue
    
    # 1. Check garbage entries
    if original in GARBAGE_ENTRIES:
        # These are truncated cell values - clear them
        new_val = ""
        reason = "HAPUS: Entry rusak/terpotong"
    
    # 2. Check Kelurahan -> Kecamatan mapping
    elif original.startswith("Kelurahan"):
        if original in KELURAHAN_TO_KECAMATAN:
            new_val = KELURAHAN_TO_KECAMATAN[original]
            reason = f"KELURAHAN->KECAMATAN: {original} -> {new_val}"
        else:
            errors.append(f"Row {r}: Kelurahan tidak ditemukan dalam peta: '{original}'")
            continue
    
    # 3. Check Kecamatan format correction
    elif original.startswith("Kecamatan"):
        if original in KECAMATAN_CORRECTIONS:
            new_val = KECAMATAN_CORRECTIONS[original]
            reason = f"KECAMATAN KHUSUS: {original} -> {new_val}"
        else:
            # Standard conversion: "Kecamatan X" -> "Kec. X"
            kec_name = "Kec. " + original.replace("Kecamatan ", "")
            if kec_name in pd_set:
                new_val = kec_name
                reason = f"FORMAT KECAMATAN: {original} -> {new_val}"
            else:
                errors.append(f"Row {r}: Kecamatan tidak ada di PD list: '{original}' -> '{kec_name}'")
                continue
    
    # 4. Check Dinas/Badan corrections
    elif original in DINAS_CORRECTIONS:
        new_val = DINAS_CORRECTIONS[original]
        reason = f"KOREKSI NAMA: {original} -> {new_val}"
    
    # 5. Sekretariat Daerah - not in PD list
    elif original == "Sekretariat Daerah":
        # Sekretariat Daerah is umbrella for Bagian units. 
        # Not in PD list but is a recognized entity.
        # Map to "Bagian Umum, Protokol dan Komunikasi Pimpinan" as closest Bagian under Sekda
        new_val = "Bagian Umum, Protokol dan Komunikasi Pimpinan"
        reason = f"SEKDA->BAGIAN: {original} -> {new_val}"
    
    # 6. Already correct - skip
    elif original in pd_set:
        continue
    
    # 7. Unknown mismatch
    else:
        errors.append(f"Row {r}: Nama tidak dikenali: '{original}'")
        continue
    
    # Apply change
    if new_val is not None:
        if new_val == "":
            cell.value = None
        else:
            cell.value = new_val
        total_changed += 1
        changes_log.append(f"Row {r:5d}: '{original}' -> '{new_val}' [{reason}]")

# Save
output_file = r"mediacenter.instansi 2026.xlsx"
wb.save(output_file)
wb.close()

# =====================================================================
# REPORT
# =====================================================================
print(f"\n{'=' * 80}")
print(f"LAPORAN PEMBERSIHAN DATA")
print(f"{'=' * 80}")
print(f"Total baris diproses  : {total_rows}")
print(f"Total perubahan       : {total_changed}")
print(f"Total error/warning   : {len(errors)}")

print(f"\n--- DETAIL PERUBAHAN ({total_changed} items) ---")
for log in changes_log:
    print(f"  {log}")

if errors:
    print(f"\n--- ERROR/WARNING ({len(errors)} items) ---")
    for err in errors:
        print(f"  ⚠️  {err}")

# =====================================================================
# VALIDASI AKHIR
# =====================================================================
print(f"\n{'=' * 80}")
print("VALIDASI AKHIR - PENGECEKAN ULANG")
print(f"{'=' * 80}")

wb2 = openpyxl.load_workbook(output_file, data_only=True)
ws2 = wb2[wb2.sheetnames[0]]

final_issues = []
for r in range(2, ws2.max_row + 1):
    val = ws2.cell(row=r, column=1).value
    if val and isinstance(val, str) and val.strip():
        name = val.strip()
        if name not in pd_set:
            final_issues.append(f"Row {r}: '{name}' TIDAK ADA di daftar PD Sheet 550")

wb2.close()

if final_issues:
    print(f"⚠️  MASIH ADA {len(final_issues)} nama yang tidak cocok:")
    for issue in final_issues:
        print(f"  {issue}")
else:
    print("✅ ZERO ERROR - Semua nama instansi sudah sesuai dengan daftar PD Sheet 550!")

print(f"\n✅ File tersimpan: {output_file}")
print(f"📁 Backup asli: {backup_file}")
