import io
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Analiza naloga povrata (NPO) i vrsta isporuke",
    page_icon="📦",
    layout="wide",
)

st.title("📦 Analiza naloga povrata (NPO) i vrsta isporuke")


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


def ucitaj_npo_stavke(file, iskljuci_stornirane: bool = True) -> pd.DataFrame:
    # Zaglavlje tablice nalazi se u drugom retku (header=1)
    df = pd.read_excel(file, header=1)
    df.columns = [str(c).strip() for c in df.columns]

    # Uklanjanje zbrojnog retka na dnu (gdje je NPO Datum prazan) i praznih NPO brojeva
    df = df[df["NPO Datum"].notna() & df["NPO Broj"].notna()].copy()

    # Filtriranje storniranih dokumenata ako je uključeno
    if iskljuci_stornirane and "Poruka" in df.columns:
        df = df[df["Poruka"].fillna("").str.strip() != "Dokument je storniran"].copy()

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

    df["NPO Datum"] = pd.to_datetime(df["NPO Datum"], errors="coerce")
    df["NPO Količina"] = pd.to_numeric(df["NPO Količina"], errors="coerce").fillna(0)
    df["NPO Iznos"] = pd.to_numeric(df["NPO Iznos"], errors="coerce").fillna(0)

    df["Količina"] = df["NPO Količina"].abs()
    df["Iznos (€)"] = df["NPO Iznos"].abs()

    return df


def ucitaj_vrste_isporuke(file) -> pd.DataFrame:
    # Zaglavlje je u prvom retku (header=0)
    df = pd.read_excel(file, header=0)
    df.columns = [str(c).strip() for c in df.columns]

    # Uklanjanje zbrojnog retka na dnu (gdje je Datum prazan)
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


# --- BOČNA TRAKA (SIDEBAR) ---
with st.sidebar:
    st.header("📂 Učitavanje tablica")
    file_npo = st.file_uploader(
        "1. Tablica povrata po stavkama (NPO)",
        type=["xlsx", "xls"],
        key="file_npo",
    )
    iskljuci_stornirane = st.checkbox("Isključi stornirane dokumente (NPO)", value=True)

    st.divider()

    file_isporuke = st.file_uploader(
        "2. Tablica vrsta isporuke",
        type=["xlsx", "xls"],
        key="file_isporuke",
    )

if file_npo is None and file_isporuke is None:
    st.info("👈 Učitaj jednu ili obje Excel tablice u lijevom izborniku.")
    st.stop()

excel_listovi_za_izvoz = {}

# --- GLAVNI TABOVI ---
tab1, tab2, tab3, tab4 = st.tabs([
    "🏢 Kupci (povrati i iznos)",
    "📦 Najviše vraćani artikli",
    "👤 Komercijalisti (NPO Kreirao)",
    "🚚 Vrste isporuke po kupcu",
])

# =====================================================================
# DIO 1: ANALIZA NPO STAVKI (TABOVI 1, 2, 3)
# =====================================================================
if file_npo is not None:
    try:
        df_npo_raw = ucitaj_npo_stavke(file_npo, iskljuci_stornirane=iskljuci_stornirane)
    except Exception as e:
        st.error(f"Greška pri učitavanju NPO tablice: {e}")
        st.stop()

    min_dat_npo = df_npo_raw["NPO Datum"].min().date()
    max_dat_npo = df_npo_raw["NPO Datum"].max().date()

    with st.sidebar:
        st.subheader("📅 Filter razdoblja (NPO)")
        npo_od, npo_do = st.date_input(
            "Razdoblje (NPO Datum)",
            value=(min_dat_npo, max_dat_npo),
            min_value=min_dat_npo,
            max_value=max_dat_npo,
            key="npo_dates",
        )

    df_npo = df_npo_raw[
        (df_npo_raw["NPO Datum"].dt.date >= npo_od)
        & (df_npo_raw["NPO Datum"].dt.date <= npo_do)
    ].copy()

    # 1. Kupci
    df_kupci = (
        df_npo.groupby("NPO Kupac partner naziv", as_index=False)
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

    # 2. Artikli
    df_artikli = (
        df_npo.groupby(["NPO Artikl", "NPO Naziv artikla"], as_index=False)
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
        columns={"NPO Artikl": "Šifra artikla", "NPO Naziv artikla": "Naziv artikla"},
        inplace=True,
    )

    # 3. Komercijalisti (iz stupca NPO Kreirao - samo broj dokumenata i ukupni iznos)
    df_komercijalisti = (
        df_npo.groupby("NPO Kreirao", as_index=False)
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

    excel_listovi_za_izvoz["Kupci_NPO"] = df_kupci
    excel_listovi_za_izvoz["Artikli_NPO"] = df_artikli
    excel_listovi_za_izvoz["Komercijalisti"] = df_komercijalisti

    with tab1:
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Ukupno naloga povrata", f"{df_npo['NPO Broj'].nunique():,}".replace(",", "."))
        c2.metric("Ukupno stavki", f"{len(df_npo):,}".replace(",", "."))
        c3.metric("Kupaca s povratom", f"{df_npo['NPO Kupac partner naziv'].nunique():,}".replace(",", "."))
        c4.metric("Ukupni iznos", f"{df_npo['Iznos (€)'].sum():,.2f} €".replace(",", "X").replace(".", ",").replace("X", "."))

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
else:
    for t in (tab1, tab2, tab3):
        with t:
            st.info("👈 Učitaj **1. Tablicu povrata po stavkama (NPO)** u lijevom izborniku za prikaz ovog izvještaja.")

# =====================================================================
# DIO 2: ANALIZA VRSTA ISPORUKE PO KUPCU (TAB 4 - ZONE SPOJENE U MMG)
# =====================================================================
with tab4:
    if file_isporuke is None:
        st.info("👈 Učitaj **2. Tablicu vrsta isporuke** u lijevom izborniku.")
    else:
        try:
            df_isp_raw = ucitaj_vrste_isporuke(file_isporuke)
        except Exception as e:
            st.error(f"Greška pri učitavanju tablice vrsta isporuke: {e}")
            st.stop()

        min_dat_isp = df_isp_raw["Datum"].min().date()
        max_dat_isp = df_isp_raw["Datum"].max().date()

        with st.sidebar:
            st.subheader("📅 Filter razdoblja (Vrste isporuke)")
            isp_od, isp_do = st.date_input(
                "Razdoblje (Datum)",
                value=(min_dat_isp, max_dat_isp),
                min_value=min_dat_isp,
                max_value=max_dat_isp,
                key="isp_dates",
            )

        df_isp = df_isp_raw[
            (df_isp_raw["Datum"].dt.date >= isp_od)
            & (df_isp_raw["Datum"].dt.date <= isp_do)
        ].copy()

        if df_isp.empty:
            st.warning("Nema podataka o vrstama isporuke za odabrano razdoblje.")
        else:
            k1, k2, k3 = st.columns(3)
            k1.metric("Ukupno dokumenata", f"{df_isp['Broj'].nunique():,}".replace(",", "."))
            k2.metric("Broj kupaca", f"{df_isp['Naziv kupca'].nunique():,}".replace(",", "."))
            k3.metric("Vrsta isporuke (zone spojene)", f"{df_isp['Vrsta isporuke (grupirano)'].nunique():,}".replace(",", "."))

            st.divider()

            # 1. Sažetak po vrsti isporuke ukupno
            st.subheader("📊 Ukupno po vrsti isporuke")
            df_sazetak_vrste = (
                df_isp.groupby("Vrsta isporuke (grupirano)", as_index=False)
                .agg(Broj_puta=("Broj", "nunique"))
                .sort_values(by="Broj_puta", ascending=False)
                .reset_index(drop=True)
            )
            df_sazetak_vrste["Udio (%)"] = (
                df_sazetak_vrste["Broj_puta"] / df_sazetak_vrste["Broj_puta"].sum() * 100
            )
            df_sazetak_vrste.rename(
                columns={
                    "Vrsta isporuke (grupirano)": "Vrsta isporuke",
                    "Broj_puta": "Broj puta",
                },
                inplace=True,
            )

            st.dataframe(
                df_sazetak_vrste,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "Broj puta": st.column_config.NumberColumn("Broj puta", format="%d"),
                    "Udio (%)": st.column_config.NumberColumn("Udio (%)", format="%.2f %%"),
                },
            )

            st.divider()

            # 2. Tablica po kupcu i vrsti isporuke
            st.subheader("🏢 Vrste isporuke po kupcu")

            f_col1, f_col2 = st.columns(2)
            with f_col1:
                filter_kupac_isp = st.text_input("Pretraži kupca:", key="filter_kupac_isp")
            with f_col2:
                sve_vrste = sorted(df_isp["Vrsta isporuke (grupirano)"].unique().tolist())
                odabrane_vrste = st.multiselect(
                    "Filtriraj po vrsti isporuke (opcionalno):",
                    options=sve_vrste,
                    default=[],
                )

            df_isp_filtrirano = df_isp.copy()
            if filter_kupac_isp:
                df_isp_filtrirano = df_isp_filtrirano[
                    df_isp_filtrirano["Naziv kupca"].str.contains(filter_kupac_isp, case=False, na=False)
                ]
            if odabrane_vrste:
                df_isp_filtrirano = df_isp_filtrirano[
                    df_isp_filtrirano["Vrsta isporuke (grupirano)"].isin(odabrane_vrste)
                ]

            # Popis: Kupac | Vrsta isporuke | Broj puta | Ukupno za kupca
            df_kupac_vrsta = (
                df_isp_filtrirano.groupby(["Naziv kupca", "Vrsta isporuke (grupirano)"], as_index=False)
                .agg(Broj_puta=("Broj", "nunique"))
            )
            ukupno_po_kupcu = (
                df_isp_filtrirano.groupby("Naziv kupca", as_index=False)
                .agg(Ukupno_kupac=("Broj", "nunique"))
            )
            df_kupac_vrsta = (
                df_kupac_vrsta.merge(ukupno_po_kupcu, on="Naziv kupca", how="left")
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

            # Matrični (pivot) pregled: Kupac u retku, vrste isporuke u stupcima
            df_matrica = pd.pivot_table(
                df_isp_filtrirano,
                index="Naziv kupca",
                columns="Vrsta isporuke (grupirano)",
                values="Broj",
                aggfunc="nunique",
                fill_value=0,
            )
            df_matrica["Ukupno"] = df_matrica.sum(axis=1)
            df_matrica = df_matrica.sort_values(by="Ukupno", ascending=False).reset_index()
            df_matrica.rename(columns={"Naziv kupca": "Kupac"}, inplace=True)

            podtab_lista, podtab_matrica = st.tabs([
                "📋 Popis (Kupac + Vrsta isporuke + Broj puta)",
                "📊 Matrični pregled (Vrste isporuke u stupcima)",
            ])

            with podtab_lista:
                st.dataframe(
                    df_kupac_vrsta,
                    use_container_width=True,
                    hide_index=True,
                    column_config={
                        "Broj puta": st.column_config.NumberColumn("Broj puta", format="%d"),
                        "Ukupno za kupca": st.column_config.NumberColumn("Ukupno za kupca", format="%d"),
                    },
                )

            with podtab_matrica:
                st.dataframe(
                    df_matrica,
                    use_container_width=True,
                    hide_index=True,
                )

            excel_listovi_za_izvoz["Vrste_isporuke_ukupno"] = df_sazetak_vrste
            excel_listovi_za_izvoz["Kupac_Vrsta_Isporuke"] = df_kupac_vrsta
            excel_listovi_za_izvoz["Matrica_Kupac_Isporuke"] = df_matrica

# --- ZAJEDNIČKI IZVOZ U EXCEL ---
if excel_listovi_za_izvoz:
    st.divider()
    excel_izvoz = pretvori_u_excel(excel_listovi_za_izvoz)
    st.download_button(
        label="📥 Preuzmi sve učitane izvještaje u Excelu (.xlsx)",
        data=excel_izvoz,
        file_name="analiza_povrata_i_isporuka.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
