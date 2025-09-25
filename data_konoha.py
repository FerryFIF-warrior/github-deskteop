import json
import pandas as pd

# Baca file JSON
with open("Ferry Iqbal Fuadi_V3925006.json", "r", encoding="utf-8") as f:
    data = json.load(f)

# Ambil isi database
db = data["Database_System_Partisipasi_Rakyat_Konoha"]

# Ubah masing-masing bagian jadi DataFrame
pejabat = pd.DataFrame(db["Sumber_Portal_Resmi_Regulasi_UU"])
bps = pd.DataFrame(db["Sumber_Badan_Pusat_Statistik_Konoha"])
penduduk = pd.DataFrame(db["sumber_Badan_Sensus_Penduduk_indonesia"])
kpk = pd.DataFrame(db["Sumber_Komisi_Pemberantasan_Korupsi"])

# Simpan ke file Excel dengan beberapa sheet
with pd.ExcelWriter("Data_Konoha.xlsx", engine="openpyxl") as writer:
    pejabat.to_excel(writer, sheet_name="Pejabat", index=False)
    bps.to_excel(writer, sheet_name="BPS_Kemiskinan", index=False)
    penduduk.to_excel(writer, sheet_name="Penduduk", index=False)
    kpk.to_excel(writer, sheet_name="Kasus_Korupsi", index=False)

print("✅ File Excel berhasil dibuat: Data_Konoha.xlsx")