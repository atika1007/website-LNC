"""
build_data.py  -  Membaca Sheet_FIX_LNC.xlsx dan menulis js/data.js untuk website.

Jalankan ulang setiap kali Excel berubah:
    python build_data.py
Lalu refresh index.html di browser.

Prinsipnya: website TIDAK memakai nomor baris tetap. Setiap tabel dicari
berdasarkan judul/kepala kolomnya, jadi kalau baris di Excel bergeser, website tetap benar.
"""
import html
import json
import re
import sys
from pathlib import Path

import openpyxl

BASE = Path(__file__).parent
XLSX = BASE / "Sheet_FIX_LNC.xlsx"
OUT = BASE / "js" / "data.js"

SHEET_KEYS = {"Hitung Baseline": "BASELINE", "Hitung A": "ALT_A", "Hitung B": "ALT_B", "Hitung C": "ALT_C"}


# ---------------------------------------------------------------- util baca sheet
def clean(v):
    if isinstance(v, float) and v.is_integer() and abs(v) < 1e15:
        return int(v)
    return v


def read_rows(ws):
    rows = []
    for r in ws.iter_rows(values_only=True):
        r = [clean(c) for c in r]
        while r and r[-1] is None:
            r.pop()
        rows.append(r)
    while rows and not rows[-1]:
        rows.pop()
    return rows


def blank(r):
    return not r or all(c in (None, "") for c in r)


def find(rows, pred, start=0):
    for i in range(start, len(rows)):
        if pred(rows[i]):
            return i
    return -1


def table_after(rows, header_idx):
    """Baris-baris data tepat setelah baris kepala sampai baris kosong."""
    out = []
    for r in rows[header_idx + 1:]:
        if blank(r):
            break
        out.append(r)
    return out


def cell(r, i):
    return r[i] if i < len(r) else None


# ---------------------------------------------------------------- penjelasan jawaban
def esc_point(t: str) -> str:
    t = html.escape(str(t))
    m = re.match(r"^([^:]{3,110}):\s+(.*)$", t, flags=re.S)
    if m:
        return f"<strong>{m.group(1)}:</strong> {m.group(2)}"
    return t


def split_explanation(rows):
    """Pisahkan blok 'Penjelasan jawaban: ...' dari isi tabel sheet."""
    i = find(rows, lambda r: r and isinstance(r[0], str) and r[0].startswith("Penjelasan jawaban"))
    if i < 0:
        return rows, None
    title = rows[i][0].split(":", 1)[1].strip()
    j = i + 1
    pts = []
    while j < len(rows) and not blank(rows[j]):
        pts.append(esc_point(rows[j][0]))
        j += 1
    rest = rows[:i] + rows[j:]
    while rest and blank(rest[-1]):
        rest.pop()
    while rest and blank(rest[-1]):
        rest.pop()
    return rest, {"title": title, "points": pts}


# ---------------------------------------------------------------- Data (D.1 - D.8)
def parse_data(rows):
    out = {}
    i = find(rows, lambda r: r and str(r[0]).startswith("D.2"))
    hdr = rows[i + 1]
    ports = [str(x) for x in hdr[1:10]]
    out["PORTS"] = ports

    def matrix(title_prefix, zero_null=False):
        k = find(rows, lambda r: r and str(r[0]).startswith(title_prefix))
        data = {}
        for r in table_after(rows, k + 1):
            data[r[0]] = [(None if (zero_null and v == 0) else v) for v in r[1:10]]
        return data

    out["DIST"] = matrix("D.2")
    out["DEMAND_BASE"] = matrix("D.3")
    tar = matrix("D.4")
    # tarif 0 = tidak ada permintaan -> null (sama seperti peta lama)
    out["TARIFF"] = {a: [None if v == 0 else v for v in vals] for a, vals in tar.items()}

    k = find(rows, lambda r: r and str(r[0]).startswith("D.1"))
    p = {r[0]: r[1:10] for r in table_after(rows, k + 1)}
    def row_like(prefix):
        for key, v in p.items():
            if key.startswith(prefix):
                return v
        return [None] * 9
    out["PORT_NUMS"] = {
        "bm": dict(zip(ports, row_like("Bongkar muat"))),
        "factor": dict(zip(ports, row_like("Faktor biaya singgah"))),
        "minCall": dict(zip(ports, row_like("Singgah minimum"))),
        "stdFul": dict(zip(ports, row_like("Standar pemenuhan"))),
        "tsLim": dict(zip(ports, [v if v else None for v in row_like("Batas lahan")])),
    }
    k = find(rows, lambda r: r and str(r[0]).startswith("D.6"))
    bt = {}
    for r in table_after(rows, k + 1):
        bt[r[0]] = [(v if v else None) for v in r[1:10]]
    out["BERTH_TIME"] = bt

    k = find(rows, lambda r: r and str(r[0]).startswith("D.8"))
    out["PARAMS"] = {r[0]: r[1] for r in table_after(rows, k + 1) if len(r) > 1}
    k = find(rows, lambda r: r and str(r[0]).startswith("Target KPI"))
    out["TARGETS_RAW"] = {r[0]: r[1] for r in table_after(rows, k + 1) if len(r) > 1}
    return out


def targets(raw):
    def g(prefix):
        for k, v in raw.items():
            if k.startswith(prefix):
                return v
        return None
    return {
        "biayaTeu": g("Biaya per TEU"), "totalBiaya": g("Total biaya"),
        "utilTotal": g("Utilisasi total"), "utilBalik": g("Utilisasi arah balik"),
        "pemenuhan": g("Pemenuhan total"), "emisi": g("Emisi CO2"),
        "intensitas": g("Intensitas"), "pelanggaran": g("Pelanggaran"),
        "totalDemand": g("Total permintaan"),
    }


# ---------------------------------------------------------------- sheet Hitung -> model peta
def parse_model(rows):
    # 1. rute aktif
    h = find(rows, lambda r: r and r[0] == "Rute" and cell(r, 1) == "Kapal")
    names = {
        "Kapal": "ship", "Kn": "kn", "Frek/mgg": "freq", "Jarak 1 arah nm": "dist1Way",
        "Jam sandar/putaran": "berthHrs", "T putaran (hari)": "tRound", "Jumlah kapal": "shipsCount",
        "Waktu tempuh 1 arah (hari)": "transitDays", "BBM ton/th": "fuelYear",
        "Singgah Rp jt/th": "callCostYear", "Cek waktu": "timeCheck", "Urutan pelabuhan": "seq",
    }
    routes = {}
    for r in table_after(rows, h):
        code = str(r[0]).split(" ")[0]
        d = {"code": code, "label": str(r[0])}
        for ci, hn in enumerate(rows[h]):
            if hn in names:
                d[names[hn]] = cell(r, ci)
        if isinstance(d.get("seq"), str):
            d["seq"] = d["seq"].split("-")
        routes[code] = d
    # 2. muatan per ruas
    h = find(rows, lambda r: r and r[0] == "Ruas" and cell(r, 1) == "Arah")
    legs = []
    for r in table_after(rows, h):
        parts = str(r[0]).split(" ")
        route = cell(r, 7) or parts[0]
        if cell(r, 8) and cell(r, 9):
            fr, to = r[8], r[9]
        else:
            fr, to = parts[1].split(">")
        cap = cell(r, 5) or 0
        legs.append({
            "route": route, "from": fr, "to": to, "dir": r[1], "dist": r[2], "load": r[3],
            "max95": r[4], "cap": cap, "util": (r[3] / cap if cap else 0), "check": cell(r, 6),
        })
    # 3. layanan per pelabuhan
    h = find(rows, lambda r: r and r[0] == "Pelabuhan" and str(cell(r, 1)).startswith("Permintaan"))
    ports = {}
    for r in table_after(rows, h):
        ports[r[0]] = {
            "demand": cell(r, 1), "carried": cell(r, 2), "fulfillment": cell(r, 3), "standard": cell(r, 4),
            "fulCheck": cell(r, 5), "calls": cell(r, 6), "minCalls": cell(r, 7), "callCheck": cell(r, 8),
            "transship": cell(r, 9), "tsLimit": cell(r, 10),
        }
    # 4. ringkasan KPI
    h = find(rows, lambda r: r and r[0] == "Indikator")
    kpi = {r[0]: cell(r, 1) for r in table_after(rows, h)}
    return {"activeRoutes": routes, "legs": legs, "portStats": ports, "kpi": kpi}


# ---------------------------------------------------------------- Catatan Rute
def parse_notes(rows):
    route_defs, notes, alts = {}, {}, {}
    # definisi rute (urutan pelabuhan) dari Hitung Seleksi Rute dilakukan terpisah
    h = find(rows, lambda r: r and r[0] == "Rute" and cell(r, 1) == "Jalur dan jarak")
    for r in table_after(rows, h):
        code, name = (str(r[0]).split(None, 1) + [""])[:2]
        notes.setdefault(code, {}).update(
            {"name": name, "jalur": cell(r, 1), "apa": cell(r, 2), "pertimbangan": cell(r, 3)})
    h = find(rows, lambda r: r and r[0] == "Rute" and cell(r, 1) == "Status pada Alt A")
    for r in table_after(rows, h):
        code = str(r[0]).split(None, 1)[0]
        notes.setdefault(code, {}).update(
            {"status": cell(r, 1), "fakta": cell(r, 2), "alasan": cell(r, 3)})
    h = find(rows, lambda r: r and r[0] == "Alternatif" and cell(r, 1) == "Rute aktif / struktur")
    for r in table_after(rows, h):
        m = re.match(r"Alt ([ABC])", str(r[0]))
        if m:
            alts["ALT_" + m.group(1)] = {
                "judul": r[0], "struktur": cell(r, 1), "mengapa": cell(r, 2), "hasil": cell(r, 3)}
    return notes, alts


def parse_route_defs(rows, notes):
    h = find(rows, lambda r: r and r[0] == "Rute" and cell(r, 1) == "Nama")
    defs = {}
    for r in table_after(rows, h):
        if not re.match(r"^R\d+$", str(r[0])):
            continue
        seq = [x for x in r[2:8] if isinstance(x, str) and re.match(r"^[A-Z]{3}$", x)]
        n = notes.get(r[0], {})
        defs[r[0]] = [r[1], seq, n.get("apa") or ""]
    return defs


# ---------------------------------------------------------------- main
def main():
    if not XLSX.exists():
        sys.exit(f"File tidak ditemukan: {XLSX}")
    wb = openpyxl.load_workbook(XLSX, data_only=True)
    raw = {ws.title: read_rows(ws) for ws in wb.worksheets}

    sheets, expl = {}, {}
    for name, rows in raw.items():
        body, ex = split_explanation(rows)
        sheets[name] = body
        if ex:
            expl[name] = ex

    d = parse_data(raw["Data"])
    models = {key: parse_model(raw[name]) for name, key in SHEET_KEYS.items()}

    notes, alts = parse_notes(raw["Catatan Rute"])
    route_defs = parse_route_defs(raw["Hitung Seleksi Rute"], notes)

    # jumlah KPI lulus: Alt A/B/C dari T4 KPI, baseline dari T1 (status 'Gagal')
    t4 = raw["T4 KPI"]
    i = find(t4, lambda r: r and str(r[0]).startswith("Jumlah KPI terpenuhi"))
    kpi_pass = {"ALT_A": t4[i][6], "ALT_B": t4[i][7], "ALT_C": t4[i][8]}
    gagal = sum(1 for r in raw["T1 Baseline"] if r and re.match(r"^\d ", str(r[0])) and cell(r, 3) == "Gagal")
    kpi_pass["BASELINE"] = 8 - gagal

    out = {
        "EXCEL_SHEETS": sheets,
        "SHEET_EXPLANATIONS": expl,
        "PORTS": d["PORTS"], "DIST": d["DIST"], "DEMAND_BASE": d["DEMAND_BASE"], "TARIFF": d["TARIFF"],
        "BERTH_TIME": d["BERTH_TIME"], "PORT_NUMS": d["PORT_NUMS"], "PARAMS": d["PARAMS"],
        "TARGETS": targets(d["TARGETS_RAW"]),
        "ROUTES_DEF": route_defs, "ROUTE_NOTES": notes, "ALT_NOTES": alts,
        "MODELS": models, "KPI_PASS": kpi_pass,
    }
    OUT.parent.mkdir(exist_ok=True)
    with OUT.open("w", encoding="utf-8") as f:
        f.write("// File ini DIHASILKAN otomatis oleh build_data.py dari Sheet_FIX_LNC.xlsx. Jangan diedit manual.\n")
        for k, v in out.items():
            f.write(f"const {k} = {json.dumps(v, ensure_ascii=False)};\n")
    print(f"Sheet dibaca   : {len(sheets)}  ({', '.join(list(sheets)[:3])}, ...)")
    print(f"Penjelasan     : {len(expl)} sheet")
    print(f"Rute kandidat  : {', '.join(route_defs)}")
    print(f"KPI lulus      : {kpi_pass}")
    for k, m in models.items():
        print(f"  {k:9} rute={list(m['activeRoutes'])}  ruas={len(m['legs'])}  pelabuhan={len(m['portStats'])}")
    print(f"Selesai -> {OUT}")


if __name__ == "__main__":
    main()
