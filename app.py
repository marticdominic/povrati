import io
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Analiza vrsta isporuke po kupcu",
    page_icon="🚚",
    layout="wide",
)

st.title("🚚 Analiza vrsta isporuke po kupcu")


def normaliziraj_vrstu_isporuke(naziv) -> str:
    if pd.isna(naziv) or str(naziv).strip() == "":
        return "Nije upisana vrsta isporuke"
    tekst = str(naziv).strip()
    tekst_lower = tekst.lower()

    # Sve Zone (DA(MMG) - Zona 1, 2, 3, 4, 5, 6, 8, 9, 11, 12...) spajaju se u PRIKUP - MMG Transport
    if (
        tekst_lower.startswith("da(mmg) - zona")
        or tekst_lower.startswith("zona")
        or tekst == "PRIKUP - MMG Transport"
    ):
        return "PRIKUP - MMG Transport"

    return tekst


def ucitaj_podatke(file) -> pd.DataFrame:
    df = pd.read_excel(file, header=0)
    df.columns = [str(c).strip() for c in df.columns]

    # Uklanjanje zbrojnog retka na dnu tablice (gdje je Datum prazan)
    df = df[df["Datum"].notna() & df["Broj"].notna()].copy()

    df["Datum"] = pd.to_datetime(df["Datum"], errors="coerce")
    df["Naziv kupca"] = (
        df["Naziv kupca"]
        .fillna("Nepoznat kupac (prazno)")
        .astype(str)
        .str.strip()
    )
    df["Vrsta isporuke (grupirano)"] = df["Naziv vrste isporuke"].apply(normaliziraj_vrstu_isporuke)

    return df


def pretvori_u_excel(df_dict: dict) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for naziv_lista, tablica in df_dict.items():
            tablica.to_excel(writer, sheet_name=naziv_lista[:31], index=False)
    return output.getvalue()


# --- BOČNA TRAKA ---
with st.sidebar:
    st.header("📂 Učitavanje tablice")
    uploaded_file = st.file_uploader(
        "Učitaj tablicu vrsta isporuke (.xlsx)",
        type=["xlsx", "xls"],
    )

if uploaded_file is None:
    st.info("👈 Učitaj Excel datoteku s vrstama isporuke u lijevom izborniku.")
    st.stop()

try:
    df_raw = ucitaj_podatke(uploaded_file)
except Exception as e:
    st.error(f"Greška pri učitavanju datoteke: {e}")
    st.stop()

min_datum = df_raw["Datum"].min().date()
max_datum = df_raw["Datum"].max().date()

with st.sidebar:
    st.subheader("📅 Razdoblje")
    datum_od, datum_do = st.date_input(
        "Datum dokumenta",
        value=(min_datum, max_datum),
        min_value=min_datum,
        max_value=max_datum,
    )

df = df_raw[
    (df_raw["Datum"].dt.date >= datum_od)
    & (df_raw["Datum"].dt.date <= datum_do)
].copy()

if df.empty:
    st.warning("Nema podataka za odabrano razdoblje.")
    st.stop()

# --- KPI METRIKE ---
c1, c2, c3 = st.columns(3)
c1.metric("Ukupno dokumenata", f"{df['Broj'].nunique():,}".replace(",", "."))
c2.metric("Broj kupaca", f"{df['Naziv kupca'].nunique():,}".replace(",", "."))
c3.metric("Vrsta isporuke (nakon spajanja zona)", f"{df['Vrsta isporuke (grupirano)'].nunique():,}".replace(",", "."))

st.divider()

# --- 1. SAŽETAK PO VRSTI ISPORUKE UKUPNO ---
st.subheader("📊 Ukupno po vrsti isporuke")
df_sazetak = (
    df.groupby("Vrsta isporuke (grupirano)", as_index=False)
    .agg(Broj_puta=("Broj", "nunique"))
    .sort_values(by="Broj_puta", ascending=False)
    .reset_index(drop=True)
)
df_sazetak["Udio (%)"] = df_sazetak["Broj_puta"] / df_sazetak["Broj_puta"].sum() * 100
df_sazetak.rename(
    columns={
        "Vrsta isporuke (grupirano)": "Vrsta isporuke",
        "Broj_puta": "Broj puta",
    },
    inplace=True,
)

st.dataframe(
    df_sazetak,
    use_container_width=True,
    hide_index=True,
    column_config={
        "Broj puta": st.column_config.NumberColumn("Broj puta", format="%d"),
        "Udio (%)": st.column_config.NumberColumn("Udio (%)", format="%.2f %%"),
    },
)

st.divider()

# --- 2. ANALIZA PO KUPCU I VRSTI ISPORUKE ---
st.subheader("🏢 Vrste isporuke po kupcu")

f1, f2 = st.columns(2)
with f1:
    pretraga_kupac = st.text_input("Pretraži kupca:")
with f2:
    sve_vrste = sorted(df["Vrsta isporuke (grupirano)"].unique().tolist())
    odabrane_vrste = st.multiselect(
        "Filtriraj po vrsti isporuke (opcionalno):",
        options=sve_vrste,
        default=[],
    )

df_filtrirano = df.copy()
if pretraga_kupac:
    df_filtrirano = df_filtrirano[
        df_filtrirano["Naziv kupca"].str.contains(pretraga_kupac, case=False, na=False)
    ]
if odabrane_vrste:
    df_filtrirano = df_filtrirano[
        df_filtrirano["Vrsta isporuke (grupirano)"].isin(odabrane_vrste)
    ]

# Popis: Kupac | Vrsta isporuke | Broj puta | Ukupno za kupca
df_kupac_vrsta = (
    df_filtrirano.groupby(["Naziv kupca", "Vrsta isporuke (grupirano)"], as_index=False)
    .agg(Broj_puta=("Broj", "nunique"))
)
ukupno_kupac = (
    df_filtrirano.groupby("Naziv kupca", as_index=False)
    .agg(Ukupno_kupac=("Broj", "nunique"))
)
df_kupac_vrsta = (
    df_kupac_vrsta.merge(ukupno_kupac, on="Naziv kupca", how="left")
    .sort_values(by=["Ukupno_kupac", "Naziv kupca", "Broj_puta"], ascending=[False, True, False])
    .reset_index(drop=True)
)
df_kupac_vrsta.rename(
    columns={
        "Naziv kupca": "Kupac",
        "Vrsta isporuke (grupirano)": "Vrsta isporuke",
        "Broj_puta": "Broj puta",
        "Ukupno_kupac": "Ukupno za kupca",
    },
    inplace=True,
)

# Matrica (pivot): Kupac u retku, vrste isporuke u stupcima
df_matrica = pd.pivot_table(
    df_filtrirano,
    index="Naziv kupca",
    columns="Vrsta isporuke (grupirano)",
    values="Broj",
    aggfunc="nunique",
    fill_value=0,
)
df_matrica["Ukupno"] = df_matrica.sum(axis=1)
df_matrica = df_matrica.sort_values(by="Ukupno", ascending=False).reset_index()
df_matrica.rename(columns={"Naziv kupca": "Kupac"}, inplace=True)

tab_popis, tab_matrica = st.tabs([
    "📋 Popis (Kupac + Vrsta isporuke + Broj puta)",
    "📊 Matrični pregled (Vrste isporuke u stupcima)",
])

with tab_popis:
    st.dataframe(
        df_kupac_vrsta,
        use_container_width=True,
        hide_index=True,
        column_config={
            "Broj puta": st.column_config.NumberColumn("Broj puta", format="%d"),
            "Ukupno za kupca": st.column_config.NumberColumn("Ukupno za kupca", format="%d"),
        },
    )

with tab_matrica:
    st.dataframe(
        df_matrica,
        use_container_width=True,
        hide_index=True,
    )

# --- IZVOZ U EXCEL ---
st.divider()
excel_izvoz = pretvori_u_excel(
    {
        "Ukupno_vrste": df_sazetak,
        "Kupac_vrsta_isporuke": df_kupac_vrsta,
        "Matrica_kupac_isporuke": df_matrica,
    }
)
st.download_button(
    label="📥 Preuzmi analizu u Excelu (.xlsx)",
    data=excel_izvoz,
    file_name="analiza_vrsta_isporuke.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)
