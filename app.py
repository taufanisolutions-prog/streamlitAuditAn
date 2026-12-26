import hashlib
import pandas as pd
import streamlit as st
from proses import ACC_WAJIB, GL_WAJIB, baca, cocokkan, ke_excel, tanggal

st.set_page_config(page_title="Rekonsiliasi GL vs Accurate", layout="wide")
menu = st.sidebar.radio("Menu", ["Merge GL", "Pencocokan"])


def menu_merge():
    st.title("Merge File GL")
    files = st.file_uploader("Upload beberapa file GL", type="xlsx", accept_multiple_files=True)
    if not files:
        return
    data, info, sidik, periode = [], [], set(), {}
    for f in files:
        h = hashlib.md5(f.getvalue()).hexdigest()
        if h in sidik:
            st.warning(f"{f.name} isinya sama dengan file lain, dilewati.")
            continue
        sidik.add(h)
        df = baca(f, GL_WAJIB)
        df["glt_tgl"] = pd.to_datetime(df["glt_tgl"].map(tanggal))
        for p in df["glt_tgl"].dt.strftime("%Y-%m").dropna().unique():
            periode.setdefault(p, []).append(f.name)
        data.append(df)
        info.append({"file": f.name, "baris": len(df),
                     "total debit": pd.to_numeric(df["debet"]).sum(),
                     "total kredit": pd.to_numeric(df["kredit"]).sum()})
    for p, nama in periode.items():
        if len(nama) > 1:
            st.warning(f"Periode {p} ada di lebih dari satu file: {', '.join(nama)}. Cek agar tidak dobel.")
    hasil = pd.concat(data, ignore_index=True)
    st.dataframe(pd.DataFrame(info), hide_index=True)
    st.success(f"Gabungan: {len(hasil):,} baris")
    st.download_button("Download GL gabungan", ke_excel({"BBESAR": hasil}), "GL_gabungan.xlsx")


def menu_cocok():
    st.title("Pencocokan GL vs Accurate")
    k1, k2 = st.columns(2)
    f_gl = k1.file_uploader("File GL", type="xlsx")
    f_acc = k2.file_uploader("File Accurate", type="xlsx")
    akhiran = st.checkbox("Gabungkan nomor berakhiran (-A, _B, _JV) ke nomor induk", value=False)
    if not (f_gl and f_acc):
        return
    gl, acc = baca(f_gl, GL_WAJIB), baca(f_acc, ACC_WAJIB)
    hasil = cocokkan(gl, acc, akhiran)

    bln_gl = set(gl["glt_tgl"].map(tanggal).dropna().map(lambda t: t.strftime("%Y-%m")))
    bln_acc = set(acc["Tanggal"].map(tanggal).dropna().map(lambda t: t.strftime("%Y-%m")))
    if bln_gl != bln_acc:
        st.warning(f"Periode berbeda. GL: {sorted(bln_gl)} | Accurate: {sorted(bln_acc)}")

    for kolom, (nama, df) in zip(st.columns(4), hasil.items()):
        kolom.metric(nama, f"{len(df):,}")

    st.caption("Total file (sebelum diringkas)")
    st.dataframe(pd.DataFrame({
        "sumber": ["GL", "Accurate"],
        "total debit": [pd.to_numeric(gl["debet"]).sum(), pd.to_numeric(acc["Debit"]).sum()],
        "total kredit": [pd.to_numeric(gl["kredit"]).sum(), pd.to_numeric(acc["Kredit"]).sum()],
    }), hide_index=True)

    for tab, df in zip(st.tabs(list(hasil)), hasil.values()):
        tab.dataframe(df, hide_index=True)

    d1, d2 = st.columns(2)
    for kolom, nama, file in [(d1, "Hanya di GL", "ada_di_GL_tidak_di_Accurate.xlsx"),
                              (d2, "Hanya di Accurate", "ada_di_Accurate_tidak_di_GL.xlsx")]:
        isi = {nama: hasil[nama], "Selisih Nominal": hasil["Selisih Nominal"]}
        kolom.download_button(f"Download: {nama}", ke_excel(isi), file)


try:
    menu_merge() if menu == "Merge GL" else menu_cocok()
except ValueError as e:
    st.error(str(e))