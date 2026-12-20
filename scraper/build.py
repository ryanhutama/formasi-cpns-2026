"""Bangun index.html + Excel dari data mentah API SSCASN.

Pemakaian: python3 scraper/build.py <folder raw> <folder output> <template.html>
"""
import json, glob, sys, os, csv, collections, re
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

RAW, OUT, TEMPLATE = sys.argv[1], sys.argv[2], sys.argv[3]
FOKUS = ["S-1 PSIKOLOGI", "S-1 MANAJEMEN", "S-2 MANAJEMEN"]


CTRL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def clean(v):
    return CTRL.sub("", v).strip() if isinstance(v, str) else v


def jenjang(nama):
    w = nama.split(" ")[0].upper()
    if w in ("S-1", "S-2", "S-3", "D-III", "D-IV"):
        return w
    if w in ("SPESIALIS", "SPESIALIS-I", "SUBSPESIALIS"):
        return "Spesialis/Subspesialis"
    if w in ("PROFESI", "DOKTER", "NERS"):
        return "Profesi"
    if w == "AKADEMI":
        return "D-III"
    if not w:
        return "(tidak tercantum)"
    return "SLTA/Sederajat"


rows = []
for f in sorted(glob.glob(os.path.join(RAW, "*.json"))):
    for r in json.load(open(f))["data"]:
        r = {k: clean(v) for k, v in r.items()}
        toks = [t.strip() for t in (r.get("nama_pendidikan") or "").split("|") if t.strip()]
        rows.append({
            "event": r.get("nama_event") or "",
            "instansi": r.get("instansi") or "",
            "pengadaan": r.get("jenis_pengadaan") or "",
            "jenis": r.get("jenis_formasi") or "",
            "jabatan": (r.get("nama_jabatan") or "").strip(),
            "pend": toks,
            "lokasi": r.get("lokasi_formasi") or "",
            "syarat": [clean(p["nama"]) for p in (r.get("persyaratan") or []) if p.get("nama")],
            "gmin": r.get("penghasilan_min") or 0,
            "gmax": r.get("penghasilan_max") or 0,
            "jumlah": r.get("jumlah") or 0,
            "umin": r.get("usia_min"), "umax": r.get("usia_max"),
            "str": r.get("is_butuh_str") == "1",
            "jobdesc": (r.get("jobdesc") or "").strip(),
        })
rows.sort(key=lambda x: (x["instansi"], x["jabatan"], x["lokasi"]))

# Rekap per nama pendidikan
rekap = collections.defaultdict(lambda: {"formasi": 0, "kebutuhan": 0, "instansi": set()})
for x in rows:
    for p in x["pend"]:
        d = rekap[p]
        d["formasi"] += 1
        d["kebutuhan"] += x["jumlah"]
        d["instansi"].add(x["instansi"])
pend_names = sorted(rekap)
print(f"{len(rows)} formasi, {sum(x['jumlah'] for x in rows)} kebutuhan, "
      f"{len({x['instansi'] for x in rows})} instansi, {len(pend_names)} nama pendidikan")

# ---------- Excel ----------
HDR_FONT, HDR_FILL = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F3A5F")
FORMASI_HDR = ["Event", "Instansi", "Jenis Pengadaan", "Jenis Formasi", "Jabatan", "Kualifikasi Pendidikan",
               "Lokasi Penempatan", "Persyaratan Administrasi", "Gaji Min (Rp)", "Gaji Max (Rp)", "Kebutuhan",
               "Usia Min", "Usia Max", "Butuh STR", "Uraian Tugas"]
FORMASI_W = [26, 32, 12, 18, 32, 50, 50, 80, 14, 14, 10, 9, 9, 10, 60]


def header(ws, hdr, widths):
    ws.append(hdr)
    for c in ws[1]:
        c.font, c.fill = HDR_FONT, HDR_FILL
        c.alignment = Alignment(vertical="center", wrap_text=True)
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "C2"


def formasi_sheet(ws, data, extra=None):
    hdr, wid = FORMASI_HDR, FORMASI_W
    if extra:
        hdr, wid = [extra[0]] + hdr, [16] + wid
    header(ws, hdr, wid)
    for x in data:
        row = [x["event"], x["instansi"], x["pengadaan"], x["jenis"], x["jabatan"], " | ".join(x["pend"]),
               x["lokasi"], "\n".join(f"{i+1}. {s}" for i, s in enumerate(x["syarat"])),
               x["gmin"], x["gmax"], x["jumlah"], x["umin"], x["umax"], "Ya" if x["str"] else "Tidak", x["jobdesc"]]
        ws.append(([extra[1](x)] if extra else []) + row)
    off = 1 if extra else 0
    for c in ws[get_column_letter(9 + off)][1:] + ws[get_column_letter(10 + off)][1:]:
        c.number_format = "#,##0"
    ws.auto_filter.ref = ws.dimensions


def rekap_sheet(ws, names):
    header(ws, ["Nama Pendidikan", "Jenjang", "Jumlah Formasi", "Total Kebutuhan", "Jumlah Instansi", "Instansi"],
           [55, 22, 14, 14, 14, 100])
    for p in names:
        d = rekap[p]
        ws.append([p, jenjang(p), d["formasi"], d["kebutuhan"], len(d["instansi"]), "; ".join(sorted(d["instansi"]))])
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = ws.dimensions


wb = Workbook()
ws = wb.active
ws.title = "Daftar Nama Pendidikan"
rekap_sheet(ws, pend_names)
formasi_sheet(wb.create_sheet("Semua Formasi"), rows)
wb.save(os.path.join(OUT, "formasi_cpns_2026_semua.xlsx"))

fokus_rows = [x for x in rows if any(t in x["pend"] for t in FOKUS)]
wb = Workbook()
ws = wb.active
ws.title = "Semua"
cocok = lambda x: ", ".join(t for t in FOKUS if t in x["pend"])
formasi_sheet(ws, fokus_rows, ("Jurusan Dicari", cocok))
for t in FOKUS:
    formasi_sheet(wb.create_sheet(t), [x for x in fokus_rows if t in x["pend"]], ("Jurusan Dicari", cocok))
wb.save(os.path.join(OUT, "formasi_cpns_2026_psikologi_manajemen.xlsx"))

with open(os.path.join(OUT, "daftar_nama_pendidikan.csv"), "w", newline="", encoding="utf-8-sig") as fh:
    w = csv.writer(fh)
    w.writerow(["nama_pendidikan", "jenjang", "jumlah_formasi", "total_kebutuhan", "jumlah_instansi"])
    for p in pend_names:
        d = rekap[p]
        w.writerow([p, jenjang(p), d["formasi"], d["kebutuhan"], len(d["instansi"])])

# ---------- HTML (data dipadatkan dengan tabel lookup) ----------
class Pool:
    def __init__(self):
        self.items, self.idx = [], {}

    def __call__(self, v):
        if v not in self.idx:
            self.idx[v] = len(self.items)
            self.items.append(v)
        return self.idx[v]


P = Pool()
for p in pend_names:
    P(p)
S, J, E, I, K, F = Pool(), Pool(), Pool(), Pool(), Pool(), Pool()
compact = []
for x in rows:
    compact.append([E(x["event"]), I(x["instansi"]), K(x["pengadaan"]), F(x["jenis"]), x["jabatan"],
                    [P(p) for p in x["pend"]], x["lokasi"], [S(s) for s in x["syarat"]],
                    x["gmin"], x["gmax"], x["jumlah"], x["umin"], x["umax"], 1 if x["str"] else 0,
                    J(x["jobdesc"])])
payload = {
    "rows": compact, "pend": P.items, "jenjang": [jenjang(p) for p in P.items],
    "syarat": S.items, "jobdesc": J.items, "event": E.items, "instansi": I.items,
    "pengadaan": K.items, "jenis": F.items, "fokus": FOKUS,
}
data = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
html = open(TEMPLATE).read().replace("/*__DATA__*/null", data)
open(os.path.join(OUT, "index.html"), "w").write(html)

# Link lama tetap jalan: arahkan ke index dengan filter 3 jurusan
target = "index.html#pend=" + "|".join(FOKUS).replace(" ", "%20")
open(os.path.join(OUT, "formasi_cpns_2026_psikologi_manajemen.html"), "w").write(
    f'<!DOCTYPE html><meta charset="utf-8"><title>Formasi CASN 2026</title>'
    f'<meta http-equiv="refresh" content="0; url={target}"><a href="{target}">Buka daftar formasi</a>')
print("index.html", os.path.getsize(os.path.join(OUT, "index.html")) // 1024, "KB")
