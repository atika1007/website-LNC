# Peta Jaringan Pelabuhan KPNB - LNC 2027 (versi update tabel baru)

Website visualisasi yang datanya otomatis dibaca dari `Sheet_FIX_LNC.xlsx` (24 sheet).

## Struktur
| File | Fungsi |
|------|--------|
| `index.html` | Halaman utama |
| `css/style.css` | Tampilan |
| `js/app.js` | Logika peta, KPI, dan viewer sheet |
| `js/data.js` | **Dihasilkan otomatis** dari Excel (jangan diedit manual) |
| `build_data.py` | Membaca Excel -> menulis `js/data.js` |
| `Sheet_FIX_LNC.xlsx` | Sumber data |

## Cara menjalankan di VS Code
1. File > Open Folder > pilih folder ini.
2. Terminal (`Ctrl+``): `pip install openpyxl`
3. Terminal: `python build_data.py`  (menghasilkan `js/data.js`)
4. Klik kanan `index.html` > **Open with Live Server** (atau klik dua kali `index.html`).

## Kalau Excel diubah
Simpan Excel (Ctrl+S) -> timpa `Sheet_FIX_LNC.xlsx` di folder ini -> jalankan lagi `python build_data.py` -> refresh browser.
