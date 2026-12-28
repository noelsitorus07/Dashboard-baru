from pathlib import Path
import datetime as dt
import openpyxl
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(page_title="Dashboard Produksi Galvanis", page_icon=str(Path(__file__).parent / "assets" / "logo.png"), layout="wide")
BIRU, JINGGA, TOSKA = "#2a78d6", "#eb6834", "#1baa8a"
WARNA_LINE = {"Line 1": BIRU, "Line 2": JINGGA}
BULAN = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"]
KOLOM = {"material": 3, "produksi": 8, "ok_a": 11, "s1": 13, "s2": 15, "s3": 17,
         "waste_masuk": 22, "waste_keluar": 24}   # indeks kolom di Excel
GRADE = {"ok_a": "OK (A)", "s1": "S1 (B)", "s2": "S2 (D)", "s3": "S3 (C)"}


@st.cache_data
def muat_data():
    baris = []
    for berkas in sorted((Path(__file__).parent / "data").glob("*.xlsx")):
        tanggal, line = None, 0
        for r in openpyxl.load_workbook(berkas, data_only=True, read_only=True).active.iter_rows(values_only=True):
            if len(r) < 25 or r[1] != "GALVANIZED":   # lewati judul dan baris total
                continue
            if isinstance(r[0], dt.datetime):
                tanggal, line = r[0], 0
            line += 1
            d = {k: float(r[i] or 0) for k, i in KOLOM.items()}
            d.update(tanggal=tanggal, tahun=tanggal.year, bulan=tanggal.month, line=f"Line {line}")
            baris.append(d)
    return pd.DataFrame(baris)


def angka(x, desimal=0):
    return f"{x:,.{desimal}f}".replace(",", "#").replace(".", ",").replace("#", ".")


def ringkas(kg):
    if abs(kg) >= 1e9:
        return f"{angka(kg / 1e9, 2)} miliar kg"
    return f"{angka(kg / 1e6, 2)} juta kg" if abs(kg) >= 1e6 else f"{angka(kg)} kg"


def persen(a, b, desimal=2):
    return f"{angka(a / b * 100, desimal)}%" if b else "–"


def rapikan(fig, tinggi=360, judul_y=None):
    fig.update_layout(height=tinggi, margin=dict(l=110, r=20, t=40, b=50), separators=",.",
                      paper_bgcolor="#fcfcfb", plot_bgcolor="#fcfcfb",
                      legend=dict(orientation="h", y=1.12, x=0, title_text=""))
    fig.update_xaxes(showgrid=False, title_text=None, automargin=True)
    fig.update_yaxes(gridcolor="#e6e6e3", title_text=judul_y, automargin=True)
    if judul_y == "kg":
        fig.update_yaxes(tickformat=",.0f")
    return fig


def sumbu_waktu(fig, data):
    # sedikit data: label per bulan; banyak data: label per tahun agar terbaca
    if data.tanggal.nunique() <= 24:
        fig.update_xaxes(type="category")
    else:
        fig.update_xaxes(type="date", dtick="M12", tickformat="%Y")


def tampil(fig):
    st.plotly_chart(fig, width="stretch", theme=None, config={"displaylogo": False})


st.markdown('<style>[data-testid="stMetricValue"]{font-size:1.65rem}</style>', unsafe_allow_html=True)
df = muat_data()
if df.empty:
    st.error("Data tidak ditemukan. Letakkan file Excel produksi di folder `data/`.")
    st.stop()

with st.sidebar:
    st.image(str(Path(__file__).parent / "assets" / "logo.png"), width=170)
    st.caption("Dashboard Produksi Galvanis")
    halaman = st.radio("Halaman", ["Ringkasan", "Perbandingan Line", "Kualitas", "Material & Waste"])
    st.divider()
    semua_tahun = sorted(df.tahun.unique().tolist())
    tahun = st.multiselect("Tahun", semua_tahun, placeholder="Semua tahun")
    bulan = st.multiselect("Bulan", list(range(1, 13)), format_func=lambda b: BULAN[b - 1], placeholder="Semua bulan")
    line = st.multiselect("Line produksi", sorted(df.line.unique()), placeholder="Semua line")
    st.caption("Filter kosong berarti semua data ditampilkan.")

# filter kosong = semua
tahun_pilih = tahun or semua_tahun
dasar = df[df.line.isin(line or df.line.unique()) & df.bulan.isin(bulan or range(1, 13))]
f = dasar[dasar.tahun.isin(tahun_pilih)]

st.title("Produksi Galvanis")
if f.empty:
    st.warning("Tidak ada data untuk filter yang dipilih.")
    st.stop()
awal, akhir = f.tanggal.min(), f.tanggal.max()
st.caption(f"Data {BULAN[awal.month-1]} {awal.year} – {BULAN[akhir.month-1]} {akhir.year}")

# pembanding: tahun terakhir terpilih vs bulan yang sama tahun sebelumnya
th = max(f.tahun)
kini = f[f.tahun == th]
lalu = dasar[(dasar.tahun == th - 1) & dasar.bulan.isin(kini.bulan.unique())]

per_bulan = f.groupby(["tahun", "bulan", "tanggal"], as_index=False)[list(KOLOM)].sum().sort_values("tanggal")
per_bulan["periode"] = [f"{BULAN[b-1]} {t}" for t, b in zip(per_bulan.tahun, per_bulan.bulan)]
total = f[list(KOLOM)].sum()

if halaman == "Ringkasan":
    def delta(kolom):
        a, b = kini[kolom].sum(), lalu[kolom].sum()
        return f"{angka((a / b - 1) * 100, 1)}% ({th} vs {th-1})" if b else None
    k = st.columns(4)
    k[0].metric("Total produksi", ringkas(total.produksi), delta("produksi"), border=True, help=f"{angka(total.produksi)} kg")
    k[1].metric("Total material", ringkas(total.material), delta("material"), border=True, help=f"{angka(total.material)} kg")
    k[2].metric("Rata-rata per bulan", ringkas(per_bulan.produksi.mean()), border=True)
    k[3].metric("Produksi / material", persen(total.produksi, total.material), border=True,
                help="Bisa di atas 100%. Konfirmasikan penyebabnya ke bagian produksi.")

    st.subheader("Tren produksi bulanan")
    # batang: bulan yang tidak dipilih tidak tersambung seolah berurutan
    x = "periode" if per_bulan.tanggal.nunique() <= 24 else "tanggal"
    fig = px.bar(per_bulan, x=x, y="produksi", color_discrete_sequence=[BIRU], custom_data=["periode"])
    fig.update_traces(hovertemplate="%{customdata[0]}<br>%{y:,.0f} kg<extra></extra>")
    sumbu_waktu(fig, per_bulan)
    tampil(rapikan(fig, judul_y="kg"))

    tinggi = per_bulan.loc[per_bulan.produksi.idxmax()]
    rendah = per_bulan.loc[per_bulan.produksi.idxmin()]
    a, b = st.columns(2)
    a.info(f"**Tertinggi:** {tinggi.periode}, {ringkas(tinggi.produksi)}")
    b.info(f"**Terendah:** {rendah.periode}, {ringkas(rendah.produksi)}")

    st.subheader("Peta produksi (juta kg)")
    peta = per_bulan.pivot(index="tahun", columns="bulan", values="produksi") / 1e6
    fig = go.Figure(go.Heatmap(z=peta.values, x=[BULAN[b-1] for b in peta.columns], y=peta.index.astype(str),
                               colorscale=[[0, "#cde2fb"], [1, "#0d366b"]], xgap=2, ygap=2,
                               texttemplate="%{z:.1f}", hovertemplate="%{x} %{y}: %{z:,.2f} juta kg<extra></extra>"))
    fig.update_yaxes(autorange="reversed", type="category")
    tampil(rapikan(fig, 60 + 45 * len(peta)))

elif halaman == "Perbandingan Line":
    per_line = f.groupby("line")[list(KOLOM)].sum()
    for kol, (nama, r) in zip(st.columns(len(per_line)), per_line.iterrows()):
        kol.metric(nama, ringkas(r.produksi), f"{persen(r.produksi, total.produksi, 1)} dari total",
                   delta_color="off", delta_arrow="off", border=True)
    st.subheader("Tren per line")
    d = f.sort_values("tanggal").assign(periode=lambda x: [f"{BULAN[b-1]} {t}" for t, b in zip(x.tahun, x.bulan)])
    banyak = d.tanggal.nunique() > 24
    if banyak:
        fig = px.line(d, x="tanggal", y="produksi", color="line", color_discrete_map=WARNA_LINE, custom_data=["periode"])
    else:
        fig = px.bar(d, x="periode", y="produksi", color="line", barmode="group",
                     color_discrete_map=WARNA_LINE, custom_data=["periode"])
    fig.update_traces(hovertemplate="%{customdata[0]}<br>%{y:,.0f} kg")
    sumbu_waktu(fig, d)
    tampil(rapikan(fig, judul_y="kg"))

elif halaman == "Kualitas":
    for kol, (k, nama) in zip(st.columns(4), GRADE.items()):
        kol.metric(nama, persen(total[k], total.produksi), ringkas(total[k]), delta_color="off", delta_arrow="off", border=True)
    st.subheader("Porsi grade selain S1 per tahun")
    st.caption("S1 mendominasi, jadi ditampilkan di tabel agar grade lain tetap terbaca.")
    q = f.groupby("tahun")[["produksi", *GRADE]].sum()
    lain = pd.DataFrame({GRADE[k]: q[k] / q.produksi * 100 for k in ["ok_a", "s2", "s3"]})
    lain.index = lain.index.astype(str)
    fig = px.bar(lain, barmode="group", color_discrete_map={"OK (A)": BIRU, "S2 (D)": JINGGA, "S3 (C)": TOSKA})
    fig.update_traces(hovertemplate="%{x}: %{y:.2f}%")
    fig.update_xaxes(type="category")
    tampil(rapikan(fig, judul_y="% produksi"))
    tabel = pd.DataFrame({"Tahun": q.index.astype(str),
                          **{n: [persen(q.loc[t, k], q.loc[t, "produksi"]) for t in q.index] for k, n in GRADE.items()}})
    st.dataframe(tabel, hide_index=True, width="stretch")
    selisih = f[(f.produksi - f[list(GRADE)].sum(axis=1)).abs() > 1]
    if len(selisih):
        with st.expander(f"⚠️ Catatan data: {len(selisih)} baris jumlah gradenya tidak sama dengan produksi"):
            for r in selisih.itertuples():
                s = r.produksi - r.ok_a - r.s1 - r.s2 - r.s3
                st.write(f"{BULAN[r.bulan-1]} {r.tahun}, {r.line}: selisih {angka(s)} kg")

else:
    k = st.columns(3)
    k[0].metric("Material", ringkas(total.material), border=True)
    k[1].metric("Waste masuk", ringkas(total.waste_masuk), f"{persen(total.waste_masuk, total.material, 3)} material",
                delta_color="off", delta_arrow="off", border=True)
    k[2].metric("Waste keluar", ringkas(total.waste_keluar), f"{persen(total.waste_keluar, total.material, 3)} material",
                delta_color="off", delta_arrow="off", border=True)
    st.subheader("Waste bulanan")
    d = per_bulan.rename(columns={"waste_masuk": "Waste masuk", "waste_keluar": "Waste keluar"})
    x = "periode" if d.tanggal.nunique() <= 24 else "tanggal"
    fig = px.bar(d, x=x, y=["Waste masuk", "Waste keluar"],
                 color_discrete_map={"Waste masuk": BIRU, "Waste keluar": JINGGA})
    fig.update_traces(hovertemplate="%{y:,.0f} kg")
    sumbu_waktu(fig, d)
    tampil(rapikan(fig, judul_y="kg"))

with st.expander("Lihat dan unduh data"):
    unduh = per_bulan[["periode", *KOLOM]]
    st.dataframe(unduh, hide_index=True, width="stretch")
    st.download_button("Unduh CSV", unduh.to_csv(index=False).encode("utf-8-sig"), "produksi_galvanis.csv", "text/csv")
