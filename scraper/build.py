import json, glob, sys, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

RAW = sys.argv[1]
OUT = sys.argv[2]
TEMPLATE = sys.argv[3]
TARGETS = ["S-1 PSIKOLOGI", "S-1 MANAJEMEN", "S-2 MANAJEMEN"]

rows = []
for f in sorted(glob.glob(os.path.join(RAW, "*.json"))):
    for r in json.load(open(f))["data"]:
        toks = [t.strip() for t in (r.get("nama_pendidikan") or "").split("|")]
        hit = [t for t in TARGETS if t in toks]
        if not hit:
            continue
        syarat = [p["nama"].strip() for p in (r.get("persyaratan") or []) if p.get("nama")]
        rows.append({
            "jurusan": hit,
            "event": r.get("nama_event") or "",
            "instansi": r.get("instansi") or "",
            "pengadaan": r.get("jenis_pengadaan") or "",
            "jenis": r.get("jenis_formasi") or "",
            "jabatan": r.get("nama_jabatan") or "",
            "pendidikan": " | ".join(toks),
            "lokasi": r.get("lokasi_formasi") or "",
            "syarat": syarat,
            "gmin": r.get("penghasilan_min") or 0,
            "gmax": r.get("penghasilan_max") or 0,
            "jumlah": r.get("jumlah") or 0,
            "umin": r.get("usia_min"), "umax": r.get("usia_max"),
            "str": r.get("is_butuh_str") == "1",
            "jobdesc": (r.get("jobdesc") or "").strip(),
        })

order = {t: i for i, t in enumerate(TARGETS)}
rows.sort(key=lambda x: (order[x["jurusan"][0]], x["instansi"], x["jabatan"]))
for t in TARGETS:
    n = [x for x in rows if t in x["jurusan"]]
    print(t, len(n), "formasi,", sum(x["jumlah"] for x in n), "kebutuhan")
print("total unik", len(rows))

def rp(v):
    return f"Rp{v:,.0f}".replace(",", ".")

# ---------- Excel ----------
wb = Workbook()
headers = ["Jurusan Dicari", "Event", "Instansi", "Jenis Pengadaan", "Jenis Formasi", "Jabatan",
           "Kualifikasi Pendidikan", "Lokasi Penempatan", "Persyaratan Administrasi",
           "Gaji Min (Rp)", "Gaji Max (Rp)", "Kebutuhan", "Usia Min", "Usia Max", "Butuh STR", "Uraian Tugas"]
widths = [16, 26, 32, 12, 18, 32, 50, 50, 80, 14, 14, 10, 9, 9, 10, 60]

def sheet(ws, data):
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F3A5F")
        c.alignment = Alignment(vertical="center", wrap_text=True)
    for x in data:
        ws.append([", ".join(x["jurusan"]), x["event"], x["instansi"], x["pengadaan"], x["jenis"], x["jabatan"],
                   x["pendidikan"], x["lokasi"],
                   "\n".join(f"{i+1}. {s}" for i, s in enumerate(x["syarat"])),
                   x["gmin"], x["gmax"], x["jumlah"], x["umin"], x["umax"], "Ya" if x["str"] else "Tidak", x["jobdesc"]])
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(vertical="top", wrap_text=c.column in (7, 8, 9, 16))
        row[9].number_format = row[10].number_format = "#,##0"
    ws.freeze_panes = "D2"
    ws.auto_filter.ref = ws.dimensions

ws = wb.active
ws.title = "Semua"
sheet(ws, rows)
for t in TARGETS:
    sheet(wb.create_sheet(t), [x for x in rows if t in x["jurusan"]])
wb.save(os.path.join(OUT, "formasi_cpns_2026_psikologi_manajemen.xlsx"))

# ---------- HTML ----------
syarat_list, syarat_idx = [], {}
compact = []
for x in rows:
    ids = []
    for s in x["syarat"]:
        if s not in syarat_idx:
            syarat_idx[s] = len(syarat_list)
            syarat_list.append(s)
        ids.append(syarat_idx[s])
    y = dict(x); y["syarat"] = ids
    compact.append(y)
payload = json.dumps({"rows": compact, "syarat": syarat_list, "targets": TARGETS}, ensure_ascii=False, separators=(",", ":"))
html = open(TEMPLATE).read().replace("/*__DATA__*/null", payload.replace("</", "<\\/"))
open(os.path.join(OUT, "formasi_cpns_2026_psikologi_manajemen.html"), "w").write(html)
print("ok")
