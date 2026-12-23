"""Streamlit-app voor OMS-bestanden uitklappen en inklappen."""

import io
import itertools
from pathlib import Path

import pandas as pd
import streamlit as st


# ============================================================
# INSTELLINGEN
# ============================================================

SPLIT_COLUMNS = [
    "Bemonsteringspunten",
    "Artikelen",
    "Maanden",
    "Weken",
    "Exacte datums",
]

ORDER = [
    "Bemonsteringspunten",
    "Bemonsteringssoort",
    "Onderzoekssoort",
    "Artikelen",
    "Eigen monstername",
    "Opmerking eigen monstername",
    "Frequentie",
    "Maanden",
    "Weken",
    "Exacte datums",
    "Datum van",
    "Datum tot",
]


# ============================================================
# EXCEL-BESTAND MAKEN
# ============================================================

def excel_bytes(df):
    buffer = io.BytesIO()

    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(
            writer,
            index=False,
            sheet_name="aanvraagregels"
        )

    return buffer.getvalue()


# ============================================================
# OMS UITKLAPPEN
# ============================================================

def uitklappen(df):
    df = df.copy()

    if "Verkooppunten" in df.columns:
        df = df.drop(columns=["Verkooppunten"])

    missing = [
        c for c in SPLIT_COLUMNS
        if c not in df.columns
    ]

    if missing:
        raise ValueError(
            f"Ontbrekende kolommen: {', '.join(missing)}"
        )

    for col in SPLIT_COLUMNS:
        df[col] = df[col].apply(
            lambda x: str(x).split(";")
            if pd.notna(x)
            else [""]
        )

    rows = []

    for _, row in df.iterrows():

        base = row.drop(
            labels=SPLIT_COLUMNS
        ).to_dict()

        for combo in itertools.product(
            *(row[col] for col in SPLIT_COLUMNS)
        ):
            rows.append({
                **base,
                **dict(zip(SPLIT_COLUMNS, combo))
            })

    result = (
        pd.DataFrame(rows, columns=df.columns)
        .astype(object)
        .fillna("")
    )

    if "Bemonsteringssoort" in result.columns:
        result["Bemonsteringssoort"] = (
            result["Bemonsteringssoort"]
            .astype(str)
            .str.zfill(2)
        )

    return result


# ============================================================
# OMS INKLAPPEN
# ============================================================

def inklappen(df):
    df = df.copy()

    df.columns = (
        df.columns.astype(str)
        .str.replace("ï»¿", "", regex=False)
        .str.replace("\ufeff", "", regex=False)
        .str.strip()
    )

    required = [
        "Bemonsteringssoort",
        "Maanden",
        "Weken",
        "Exacte datums",
    ]

    missing = [
        c for c in required
        if c not in df.columns
    ]

    if missing:
        raise ValueError(
            f"Ontbrekende kolommen: {', '.join(missing)}"
        )

    df = df[
        ~(
            df["Bemonsteringssoort"].notna()
            & df.drop(
                columns=["Bemonsteringssoort"]
            ).isna().all(axis=1)
        )
    ].copy()

    df["Bemonsteringssoort"] = (
        df["Bemonsteringssoort"].apply(
            lambda x: f"{int(x):02}"
            if pd.notna(x)
            else x
        )
    )

    groups = [
        c for c in df.columns
        if c not in [
            "Maanden",
            "Weken",
            "Exacte datums",
        ]
    ]

    df1 = df.groupby(
        groups,
        dropna=False
    ).agg({
        "Maanden": lambda x: "; ".join(
            map(
                str,
                sorted(
                    set(
                        int(v)
                        for v in x.dropna()
                    )
                )
            )
        ),

        "Weken": lambda x: "; ".join(
            map(
                str,
                sorted(
                    set(
                        int(v)
                        for v in x.dropna()
                    )
                )
            )
        ),

        "Exacte datums": lambda x: "; ".join(
            map(
                str,
                sorted(
                    set(
                        str(v)
                        for v in x.dropna()
                    )
                )
            )
        ),
    }).reset_index()

    for column in [
        "Artikelen",
        "Bemonsteringspunten"
    ]:

        if column in df1.columns:

            other = [
                c for c in df1.columns
                if c != column
            ]

            df1 = (
                df1.groupby(
                    other,
                    dropna=False
                )[column]
                .agg("; ".join)
                .reset_index()
            )

    result = df1[
        [
            c for c in ORDER
            if c in df1.columns
        ]
    ].copy()

    if "Datum van" in result.columns:

        result.insert(
            result.columns.get_loc("Datum van"),
            "Verkooppunten",
            ""
        )

    return result


# ============================================================
# BESTAND VERWERKEN
# ============================================================

def tab_verwerken(label, key, function, sheet):

    uploaded = st.file_uploader(
        "Upload een Excel-bestand (.xlsx)",
        type=["xlsx"],
        key=key
    )

    if uploaded is None:
        st.info(
            "Upload een bestand om te beginnen."
        )
        return

    if st.button(
        label,
        key=f"run_{key}",
        type="primary"
    ):

        try:

            with st.spinner(
                "Bestand verwerken..."
            ):

                df = pd.read_excel(
                    uploaded,
                    sheet_name=sheet,
                    engine="openpyxl"
                )

                before = len(df)

                result = function(df)

                output = excel_bytes(result)

            st.session_state[
                f"result_{key}"
            ] = (
                uploaded.name,
                before,
                len(result),
                output
            )

        except Exception as exc:

            st.session_state.pop(
                f"result_{key}",
                None
            )

            st.error(
                f"Verwerking mislukt: {exc}"
            )

    saved = st.session_state.get(
        f"result_{key}"
    )

    if saved and saved[0] == uploaded.name:

        name, before, after, output = saved

        a, b = st.columns(2)

        a.metric(
            "Regels vóór",
            before
        )

        b.metric(
            "Regels na",
            after
        )

        suffix = (
            "_uitgeklapt"
            if key == "uit"
            else "_ingeklapt"
        )

        st.download_button(
            "Download verwerkt OMS-bestand",
            data=output,
            file_name=(
                f"{Path(name).stem}"
                f"{suffix}.xlsx"
            ),
            mime=(
                "application/vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
            ),
            key=f"download_{key}"
        )


# ============================================================
# STREAMLIT DASHBOARD
# ============================================================

st.set_page_config(
    page_title="OMS-bestanden verwerken",
    page_icon="📄",
    layout="wide"
)


# ============================================================
# TITEL EN ILLUSTRATIE
# ============================================================

col_title, col_image = st.columns(
    [3, 2],
    vertical_alignment="center"
)

with col_title:

    st.title(
        "OMS-bestanden verwerken"
    )

    st.write(
        "**OMS uitklappen:** Zet een exportbestand uit de onlilne OMS omgeving (Excel-tabel) om naar een Excel-bestand "
        "waarin per regel één combinatie staat van meetpunt, maand en stof. "
        "Dit is handig als je het OMS-bestand in Excel wilt aanpassen "
        "in plaats van online in oms.aquon.nl.\n\n"
        "**OMS inklappen:** Zet het regelgewijs opgebouwde bestand na bewerking "
        "in Excel weer terug naar het tabelformaat dat je in de online "
        "omgeving van OMS kunt importeren."
    )


with col_image:

    image_path = (
        Path(__file__).resolve().parent
        / "illustratie.png"
    )

    # Extra ruimte links van de afbeelding
    # Hierdoor komt de afbeelding verder naar rechts.

    ruimte_links, afbeelding = st.columns(
        [2.5, 1],
        vertical_alignment="center"
    )

    with afbeelding:

        if image_path.is_file():

            st.image(
                str(image_path),
                width="stretch"
            )

        else:

            st.warning(
                "Illustratie niet gevonden."
            )


# ============================================================
# TABS
# ============================================================

tab1, tab2 = st.tabs([
    "OMS uitklappen",
    "OMS inklappen"
])


# ============================================================
# TAB 1 - UITKLAPPEN
# ============================================================

with tab1:

    st.subheader(
        "OMS uitklappen"
    )

    st.caption(
        "Leest het werkblad 'aanvraagregels'. "
        "Maakt per invoerregel alle combinaties "
        "van de vijf velden."
    )

    tab_verwerken(
        "Uitklappen",
        "uit",
        uitklappen,
        "aanvraagregels"
    )


# ============================================================
# TAB 2 - INKLAPPEN
# ============================================================

with tab2:

    st.subheader(
        "OMS inklappen"
    )

    st.caption(
        "Leest het eerste werkblad en groepeert "
        "maanden, weken, datums, artikelen "
        "en bemonsteringspunten."
    )

    tab_verwerken(
        "Inklappen",
        "in",
        inklappen,
        0
    )
