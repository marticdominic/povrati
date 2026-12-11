import io
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Analiza naloga povrata (NPO)",
    page_icon="📦",
    layout="wide",
)

st.title("📦 Analiza naloga povrata (NPO)")
st.markdown("Učitaj Excel izvoz naloga povrata za pregled po kupcima, artiklima i komercijalistima.")


def ucitaj_i_ocisti_podatke(file, iskljuci_stornirane: bool = True) -> pd.DataFrame:
    # Zaglavlje tablice nalazi se u drugom retku (header=1)
    df = pd.read_excel(file, header=1)
    df.columns = [str(c).strip() for c in df.columns]

    # Uklanjanje zbrojnog retka na dnu (gdje je NPO Datum prazan) i praznih NPO brojeva
    df = df[df["NPO Datum"].notna() & df["NPO Broj"].notna()].copy()

    # Filtriranje storniranih dokumenata ako je uključeno
    if iskljuci_stornirane and "Poruka" in df.columns:
        df = df[df["Poruka"].fillna("").str.strip() != "Dokument je storniran"].copy()

    # Čišćenje tekstualnih polja
    df["NPO Kupac partner naziv"] = (
        df["NPO Kupac partner naziv"]
        .fillna("Nepoznat kupac (prazno)")
        .astype(str)
        .str.strip()
    )
    df["NPO Kreirao"] = (
        df["NPO Kreirao"]
        .fillna("Nepoznato")
        .astype(str)
        .str.strip()
    )
    df["NPO Artikl"] = df["NPO Artikl"].fillna("").astype(str).str.strip()
    df["NPO Naziv artikla"] = df["NPO Naziv artikla"].fillna("").astype(str).str.strip()

    # Pretvorba datuma i numeričkih vrijednosti (apsolutne vrijednosti za lakše čitanje)
    df["NPO Datum"] = pd.to_datetime(df["NPO Datum"], errors="coerce")
    df["NPO Količina"] = pd.to_numeric(df["NPO Količina"], errors="coerce").fillna(0)
    df["NPO Iznos"] = pd.to_numeric(df["NPO Iznos"], errors="coerce").fillna(0)

    df["Količina"] = df["NPO Količina"].abs()
    df["Iznos (€)"] = df["NPO Iznos"].abs()

    return df


def pretvori_u_excel(df_dict: dict) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for naziv_lista, tablica in df_dict.items():
            tablica.to_excel(writer, sheet_name=naziv_lista[:31], index=False)
    return output.getvalue()


# --- BOČNA TRAKA (SIDEBAR) ---
with st.sidebar:
    st.header("⚙️ Postavke i filteri")
    uploaded_file = st.file_uploader("Učitaj Excel tablicu (.xlsx)", type=["xlsx", "xls"])
    iskljuci_stornirane = st.checkbox("Isključi stornirane dokumente", value=True)

if uploaded_file is None:
    st.info("👈 Učitaj Excel datoteku s nalozima povrata u lijevom izborniku.")
    st.stop()

try:
    df_raw = ucitaj_i_ocisti_podatke(uploaded_file, iskljuci_stornirane=iskljuci_stornirane)
except Exception as e:
    st.error(f"Greška pri učitavanju datoteke: {e}")
    st.stop()

# Filter razdoblja u sidebaru
min_datum = df_raw["NPO Datum"].min().date()
max_datum = df_raw["NPO Datum"].max().date()

with st.sidebar:
    datum_od, datum_do = st.date_input(
        "Razdoblje (NPO Datum)",
        value=(min_datum, max_datum),
        min_value=min_datum,
        max_value=max_datum,
    )

df = df_raw[
    (df_raw["NPO Datum"].dt.date >= datum_od)
    & (df_raw["NPO Datum"].dt.date <= datum_do)
].copy()

if df.empty:
    st.warning("Nema podataka za odabrano razdoblje.")
    st.stop()

# --- KLJUČNE METRIKE (KPI) ---
ukupno_dokumenata = df["NPO Broj"].nunique()
ukupno_stavki = len(df)
ukupno_kupaca = df["NPO Kupac partner naziv"].nunique()
ukupni_iznos = df["Iznos (€)"].sum()

col1, col2, col3, col4 = st.columns(4)
col1.metric("Ukupno naloga povrata (NPO)", f"{ukupno_dokumenata:,}".replace(",", "."))
col2.metric("Ukupno stavki artikala", f"{ukupno_stavki:,}".replace(",", "."))
col3.metric("Broj kupaca s povratom", f"{ukupno_kupaca:,}".replace(",", "."))
col4.metric("Ukupni iznos povrata", f"{ukupni_iznos:,.2f} €".replace(",", "X").replace(".", ",").replace("X", "."))

st.divider()

# --- IZRAČUN TABLICA ---

# 1. Kupci (broj jedinstvenih NPO naloga + ukupni iznos)
df_kupci = (
    df.groupby("NPO Kupac partner naziv", as_index=False)
    .agg(
        Broj_naloga_povrata=("NPO Broj", "nunique"),
        Broj_stavki=("NPO Broj", "count"),
        Ukupna_kolicina=("Količina", "sum"),
        Ukupni_iznos=("Iznos (€)", "sum"),
    )
    .sort_values(by=["Broj_naloga_povrata", "Ukupni_iznos"], ascending=[False, False])
    .reset_index(drop=True)
)
df_kupci.rename(columns={"NPO Kupac partner naziv": "Kupac"}, inplace=True)

# 2. Artikli (broj jedinstvenih NPO naloga na kojima se artikl pojavljuje)
df_artikli = (
    df.groupby(["NPO Artikl", "NPO Naziv artikla"], as_index=False)
    .agg(
        Broj_naloga_povrata=("NPO Broj", "nunique"),
        Broj_pojavljivanja=("NPO Broj", "count"),
        Ukupna_kolicina=("Količina", "sum"),
        Ukupni_iznos=("Iznos (€)", "sum"),
    )
    .sort_values(by=["Broj_naloga_povrata", "Ukupna_kolicina"], ascending=[False, False])
    .reset_index(drop=True)
)
df_artikli.rename(
    columns={
        "NPO Artikl": "Šifra artikla",
        "NPO Naziv artikla": "Naziv artikla",
    },
    inplace=True,
)

# 3. Komercijalisti (iz stupca "NPO Kreirao" - SAMO broj dokumenata i ukupni iznos)
df_komercijalisti = (
    df.groupby("NPO Kreirao", as_index=False)
    .agg(
        Broj_dokumenata=("NPO Broj", "nunique"),
        Ukupni_iznos=("Iznos (€)", "sum"),
    )
    .sort_values(by=["Broj_dokumenata", "Ukupni_iznos"], ascending=[False, False])
    .reset_index(drop=True)
)
df_komercijalisti.rename(
    columns={
        "NPO Kreirao": "Komercijalist (NPO Kreirao)",
        "Broj_dokumenata": "Broj dokumenata",
        "Ukupni_iznos": "Ukupni iznos (€)",
    },
    inplace=True,
)

# --- PRIKAZ PO TABOVIMA ---
tab1, tab2, tab3 = st.tabs([
    "🏢 Kupci (broj povrata i iznos)",
    "📦 Najviše vraćani artikli",
    "👤 Komercijalisti (NPO Kreirao)",
])

with tab1:
    st.subheader("Povrati po kupcu")
    pretraga_kupac = st.text_input("Pretraži kupca:", key="search_kupac")
    prikaz_kupci = df_kupci.copy()
    if pretraga_kupac:
        prikaz_kupci = prikaz_kupci[
            prikaz_kupci["Kupac"].str.contains(pretraga_kupac, case=False, na=False)
        ]

    st.dataframe(
        prikaz_kupci,
        use_container_width=True,
        hide_index=True,
        column_config={
            "Broj_naloga_povrata": st.column_config.NumberColumn("Broj naloga povrata (NPO)", format="%d"),
            "Broj_stavki": st.column_config.NumberColumn("Ukupno stavki", format="%d"),
            "Ukupna_kolicina": st.column_config.NumberColumn("Ukupna količina", format="%.2f"),
            "Ukupni_iznos": st.column_config.NumberColumn("Ukupni iznos (€)", format="%.2f €"),
        },
    )

with tab2:
    st.subheader("Najviše vraćani artikli")
    pretraga_artikl = st.text_input("Pretraži šifru ili naziv artikla:", key="search_artikl")
    prikaz_artikli = df_artikli.copy()
    if pretraga_artikl:
        prikaz_artikli = prikaz_artikli[
            prikaz_artikli["Šifra artikla"].str.contains(pretraga_artikl, case=False, na=False)
            | prikaz_artikli["Naziv artikla"].str.contains(pretraga_artikl, case=False, na=False)
        ]

    st.dataframe(
        prikaz_artikli,
        use_container_width=True,
        hide_index=True,
        column_config={
            "Broj_naloga_povrata": st.column_config.NumberColumn("Broj naloga povrata (NPO)", format="%d"),
            "Broj_pojavljivanja": st.column_config.NumberColumn("Broj redaka u tablici", format="%d"),
            "Ukupna_kolicina": st.column_config.NumberColumn("Ukupna vraćena količina", format="%.2f"),
            "Ukupni_iznos": st.column_config.NumberColumn("Ukupni iznos (€)", format="%.2f €"),
        },
    )

with tab3:
    st.subheader("Povrati po komercijalistu (iz stupca NPO Kreirao)")
    st.dataframe(
        df_komercijalisti,
        use_container_width=True,
        hide_index=True,
        column_config={
            "Broj dokumenata": st.column_config.NumberColumn("Broj dokumenata", format="%d"),
            "Ukupni iznos (€)": st.column_config.NumberColumn("Ukupni iznos (€)", format="%.2f €"),
        },
    )

# --- IZVOZ U EXCEL ---
st.divider()
excel_izvoz = pretvori_u_excel(
    {
        "Kupci": df_kupci,
        "Artikli": df_artikli,
        "Komercijalisti": df_komercijalisti,
    }
)
st.download_button(
    label="📥 Preuzmi sve izvještaje u Excelu (.xlsx)",
    data=excel_izvoz,
    file_name="analiza_povrata_izvjestaj.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)
