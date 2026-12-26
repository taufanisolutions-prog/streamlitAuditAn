import io
from datetime import datetime
import pandas as pd

GL_WAJIB = ["glt_bukti", "glt_ket", "glt_tgl", "debet", "kredit"]
ACC_WAJIB = ["Tipe Transaksi", "No. Trans #", "Tanggal", "Debit", "Kredit"]


def baca(file, wajib):
    """Baca sheet pertama; baris header dicari otomatis (header judul di atas diabaikan)."""
    raw = pd.read_excel(file, header=None, dtype=object)
    for i in range(min(len(raw), 30)):
        judul = [str(v).strip() for v in raw.iloc[i]]
        if set(wajib) <= set(judul):
            df = raw.iloc[i + 1:].copy()
            df.columns = judul
            df = df.loc[:, ~df.columns.isin(["nan", "None", ""])]
            # buang baris kosong / baris total (tanpa nomor transaksi)
            kunci = wajib[0] if wajib is GL_WAJIB else "No. Trans #"
            isi = df[kunci].notna() & (df[kunci].astype(str).str.strip() != "")
            return df[isi].reset_index(drop=True)
    raise ValueError(f"{file.name}: kolom tidak lengkap. Wajib ada: {', '.join(wajib)}")


def tanggal(v):
    if isinstance(v, str):
        for f in ("%d-%b-%y", "%d/%m/%Y", "%Y-%m-%d"):
            try:
                return datetime.strptime(v.strip(), f)
            except ValueError:
                pass
        return pd.NaT
    return pd.to_datetime(v, errors="coerce")


def ringkas(df, nomor, tgl, debit, kredit, info, total_kredit, gabung_akhiran):
    d = df.copy()
    asli = d[nomor].astype(str).str.strip().str.upper()
    d["kunci"] = asli
    if gabung_akhiran:  # 048-A, 048_C, 070_, 160_JV -> nomor induk
        d["kunci"] = asli.str.replace(r"(?<=\d)[-_][A-Z]{0,2}$", "", regex=True)
    d["asli"] = asli
    d[tgl] = pd.to_datetime(d[tgl].map(tanggal))
    if d[tgl].isna().any():
        raise ValueError(f"Ada {d[tgl].isna().sum()} tanggal kosong/tidak terbaca di kolom {tgl}.")
    for k in (debit, kredit):
        angka = pd.to_numeric(d[k], errors="coerce")
        if (angka.isna() & d[k].notna()).any():
            raise ValueError(f"Ada isi bukan angka di kolom {k}.")
        d[k] = angka.fillna(0)
    d["tahun"] = d[tgl].dt.year  # nomor JV tidak memuat tahun

    aturan = {nomor: (nomor, "first")}
    for k in info + [tgl]:
        aturan[k] = (k, "first")
    aturan["total debit"] = (debit, "sum")
    aturan[total_kredit] = (kredit, "sum")
    if gabung_akhiran:
        aturan["nomor asli"] = ("asli", lambda s: ", ".join(s.unique()))
    return d.groupby(["kunci", "tahun"], sort=True).agg(**aturan).reset_index()


def cocokkan(gl, acc, gabung_akhiran=False, toleransi=1.0):
    g = ringkas(gl, "glt_bukti", "glt_tgl", "debet", "kredit", ["glt_ket"], "total kredit", gabung_akhiran)
    a = ringkas(acc, "No. Trans #", "Tanggal", "Debit", "Kredit", ["Tipe Transaksi"], "total credit", gabung_akhiran)
    m = g.merge(a, on=["kunci", "tahun"], how="outer", suffixes=(" GL", " Accurate"), indicator=True)

    pakai = lambda df, mask: df[mask].drop(columns=["kunci", "tahun", "_merge"], errors="ignore")
    idx = pd.MultiIndex.from_frame(m[["kunci", "tahun"]])
    hanya = lambda df, sisi: pakai(df, pd.MultiIndex.from_frame(df[["kunci", "tahun"]]).isin(idx[m["_merge"] == sisi]))

    dua = m["_merge"] == "both"
    sel_d = m["total debit GL"] - m["total debit Accurate"]
    sel_k = m["total kredit"] - m["total credit"]
    beda = dua & ((sel_d.abs() > toleransi) | (sel_k.abs() > toleransi))
    m["selisih debit"], m["selisih kredit"] = sel_d, sel_k
    return {
        "Hanya di GL": hanya(g, "left_only"),
        "Hanya di Accurate": hanya(a, "right_only"),
        "Selisih Nominal": pakai(m, beda),
        "Cocok": pakai(m, dua & ~beda),
    }


def ke_excel(sheets):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        for nama, df in sheets.items():
            df.to_excel(w, sheet_name=nama, index=False)
            ws = w.sheets[nama]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for kolom in ws.columns:
                ws.column_dimensions[kolom[0].column_letter].width = 22
                for c in kolom[1:]:
                    if isinstance(c.value, datetime):
                        c.number_format = "dd-mmm-yy"
                    elif isinstance(c.value, (int, float)):
                        c.number_format = "#,##0.00"
                    elif isinstance(c.value, str):
                        c.data_type = "s"  # teks berawalan "=" jangan jadi rumus
    return buf.getvalue()