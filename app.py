
import io
import re
import zipfile
import tempfile
from datetime import datetime, date
from pathlib import Path

import numpy as np
import pandas as pd
import streamlit as st
import matplotlib.pyplot as plt
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH


APP_NAME = "XPLUS FIT-O-FOLIO"
SLOGAN = "Mijn fysieke groei in beeld"

TESTS = [
    "Staande vertesprong (cm)",
    "Knie push-ups",
    "Zittend reiken (cm)",
    "Endurance shuttle run (min)",
    "Zijwaarts springen",
    "Oog-hand coördinatie",
    "Dynamisch evenwicht",
]

DOMAIN_MAP = {
    "KRACHT": ["Staande vertesprong (cm)", "Knie push-ups"],
    "LENIGHEID": ["Zittend reiken (cm)"],
    "UITHOUDING": ["Endurance shuttle run (min)"],
    "SNELHEID": ["Zijwaarts springen"],
    "COÖRDINATIE": ["Oog-hand coördinatie"],
    "EVENWICHT": ["Dynamisch evenwicht"],
}

DOMAIN_ICONS = {
    "KRACHT": "💪",
    "LENIGHEID": "🤸",
    "UITHOUDING": "🏃",
    "SNELHEID": "⚡",
    "COÖRDINATIE": "🎯",
    "EVENWICHT": "🧍",
}

COLUMN_ALIASES = {
    "Voornaam": ["voornaam", "first name", "firstname"],
    "Naam": ["naam", "familienaam", "achternaam", "last name", "lastname"],
    "Klas": ["klas", "class", "groep"],
    "Geslacht": ["geslacht", "gender", "sekse"],
    "Geboortedatum": ["geboortedatum", "geboorte datum", "birthdate", "geboorte"],
    "Testdatum": ["testdatum", "test datum", "datum", "afnamedatum"],
    "Schooljaar": ["schooljaar", "school year"],
    "Staande vertesprong (cm)": ["staande vertesprong", "vertesprong", "standing long jump"],
    "Knie push-ups": ["knie push", "push-up", "push ups", "pushups"],
    "Zittend reiken (cm)": ["zittend reiken", "sit and reach"],
    "Endurance shuttle run (min)": ["endurance", "shuttle", "esr"],
    "Zijwaarts springen": ["zijwaarts", "side jump"],
    "Oog-hand coördinatie": ["oog-hand", "oog hand", "coordinatie", "coördinatie"],
    "Dynamisch evenwicht": ["dynamisch evenwicht", "evenwicht", "balance"],
}

DEFAULT_SPORT_DNA = pd.DataFrame([
    ["Badminton", 2.50, 3.50, 3.50, 5.00, 4.75, 3.25, "Technisch-coördinatief"],
    ["Basketbal", 3.50, 3.00, 3.50, 4.50, 4.75, 3.25, "Allround teamsport"],
    ["Dansen", 2.75, 4.75, 3.50, 3.25, 5.00, 5.00, "Artistiek-motorisch"],
    ["Darts", 1.00, 1.00, 1.00, 1.00, 4.00, 2.00, "Technisch-coördinatief"],
    ["Golf", 2.25, 2.75, 1.75, 1.50, 4.00, 3.25, "Technisch-coördinatief"],
    ["Handbal", 4.00, 3.00, 4.00, 4.50, 4.00, 3.00, "Allround teamsport"],
    ["Hardlopen lange afstand", 2.00, 2.00, 5.00, 3.00, 2.00, 2.00, "Uithoudingsgericht"],
    ["Judo", 5.00, 4.00, 3.75, 3.00, 4.00, 4.25, "Contact- en krachtsport"],
    ["Rugby", 5.00, 2.75, 4.00, 4.25, 3.25, 3.00, "Contact- en krachtsport"],
    ["Snooker", 1.00, 1.25, 1.25, 1.00, 4.75, 3.25, "Technisch-coördinatief"],
    ["Tafeltennis", 1.50, 2.25, 2.25, 4.25, 5.00, 3.00, "Technisch-coördinatief"],
    ["Tennis", 3.25, 3.50, 3.75, 4.50, 4.75, 3.25, "Technisch-coördinatief"],
    ["Turnen", 4.75, 5.00, 2.75, 3.25, 5.00, 5.00, "Artistiek-motorisch"],
    ["Voetbal", 3.50, 3.00, 4.00, 4.50, 4.00, 3.00, "Allround teamsport"],
    ["Volleybal", 3.50, 3.50, 3.25, 4.00, 4.75, 3.25, "Allround teamsport"],
    ["Wielrennen weg", 3.75, 2.25, 5.00, 3.75, 2.75, 2.75, "Uithoudingsgericht"],
    ["Zwemmen", 3.50, 3.75, 5.00, 3.75, 3.75, 3.00, "Uithoudingsgericht"],
], columns=["Sport", "KRACHT", "LENIGHEID", "UITHOUDING", "SNELHEID", "COÖRDINATIE", "EVENWICHT", "Categorie"])


def clean_name(x):
    return re.sub(r"\s+", " ", str(x).strip())


def find_column(df, target):
    aliases = COLUMN_ALIASES.get(target, [target])
    cols = list(df.columns)
    norm_cols = {c: clean_name(c).lower() for c in cols}
    for alias in aliases:
        a = alias.lower()
        for c, nc in norm_cols.items():
            if a == nc or a in nc:
                return c
    return None


def normalize_results(df):
    df = df.copy()
    rename = {}
    for target in ["Voornaam", "Naam", "Klas", "Geslacht", "Geboortedatum", "Testdatum", "Schooljaar"] + TESTS:
        col = find_column(df, target)
        if col is not None:
            rename[col] = target
    df = df.rename(columns=rename)

    missing = [c for c in ["Voornaam", "Naam", "Geslacht", "Geboortedatum", "Testdatum"] + TESTS if c not in df.columns]
    if missing:
        raise ValueError("Ontbrekende kolommen: " + ", ".join(missing))

    for c in TESTS:
        df[c] = pd.to_numeric(df[c].astype(str).str.replace(",", ".", regex=False), errors="coerce")

    df["Geboortedatum"] = pd.to_datetime(df["Geboortedatum"], errors="coerce", dayfirst=True)
    df["Testdatum"] = pd.to_datetime(df["Testdatum"], errors="coerce", dayfirst=True)

    if "Klas" not in df.columns:
        df["Klas"] = ""
    if "Schooljaar" not in df.columns:
        df["Schooljaar"] = df["Testdatum"].dt.year.astype("Int64").astype(str)

    df["Geslacht_norm"] = df["Geslacht"].astype(str).str.lower().str.strip().replace({
        "m": "jongens", "man": "jongens", "jongen": "jongens", "jongens": "jongens",
        "v": "meisjes", "vrouw": "meisjes", "meisje": "meisjes", "meisjes": "meisjes",
    })

    df["Leeftijd"] = df.apply(lambda r: calculate_age(r["Geboortedatum"], r["Testdatum"]), axis=1)
    df["Leerling"] = df["Voornaam"].astype(str).str.strip() + " " + df["Naam"].astype(str).str.strip()
    return df


def calculate_age(birth, testdate):
    if pd.isna(birth) or pd.isna(testdate):
        return np.nan
    years = testdate.year - birth.year
    if (testdate.month, testdate.day) < (birth.month, birth.day):
        years -= 1
    return int(years)


def extract_norms_from_pdf(uploaded_file, gender):
    try:
        import pdfplumber
    except Exception:
        raise RuntimeError("pdfplumber ontbreekt. Installeer via requirements.txt.")

    text = ""
    with pdfplumber.open(uploaded_file) as pdf:
        for page in pdf.pages:
            text += "\n" + (page.extract_text() or "")

    rows = []
    test_pattern = "|".join(re.escape(t) for t in TESTS)
    line_re = re.compile(rf"^({test_pattern})\s+(.+)$", re.IGNORECASE)
    num_re = re.compile(r"-?\d+(?:[,.]\d+)?")

    raw_test_rows = []
    for line in text.splitlines():
        line = clean_name(line)
        m = line_re.match(line)
        if m:
            test_name = next((t for t in TESTS if t.lower() == m.group(1).lower()), m.group(1))
            nums = [float(x.replace(",", ".")) for x in num_re.findall(m.group(2))]
            if len(nums) >= 5:
                raw_test_rows.append((test_name, nums[:5]))

    if len(raw_test_rows) < 7:
        raise ValueError("Normtabel kon niet uit PDF gelezen worden. Controleer of de PDF tekstselecteerbaar is.")

    # De PDF bevat normaal 7 testen per leeftijd, voor leeftijden 11-17.
    ages = list(range(11, 18))
    for idx, (test, nums) in enumerate(raw_test_rows[:49]):
        age = ages[idx // 7]
        rows.append({
            "Geslacht": gender,
            "Leeftijd": age,
            "Test": test,
            "P10": nums[0],
            "P25": nums[1],
            "P50": nums[2],
            "P75": nums[3],
            "P90": nums[4],
        })
    return pd.DataFrame(rows)


def percentile_from_norm(score, norm_row):
    if pd.isna(score) or norm_row is None or norm_row.empty:
        return np.nan

    points = [(10, norm_row["P10"]), (25, norm_row["P25"]), (50, norm_row["P50"]), (75, norm_row["P75"]), (90, norm_row["P90"])]
    points = [(p, float(v)) for p, v in points if not pd.isna(v)]
    points = sorted(points, key=lambda x: x[1])

    if score <= points[0][1]:
        # Extrapolatie tussen 1 en P10
        p, v = points[0]
        ratio = score / v if v else 0
        return max(1, min(10, ratio * 10))

    for (p1, v1), (p2, v2) in zip(points[:-1], points[1:]):
        if v1 <= score <= v2:
            if v2 == v1:
                return float((p1 + p2) / 2)
            return float(p1 + (score - v1) / (v2 - v1) * (p2 - p1))

    # Boven P90: begrensd extrapoleren naar 99
    p_last, v_last = points[-1]
    p_prev, v_prev = points[-2]
    step = max(v_last - v_prev, 1e-9)
    extra = (score - v_last) / step * 9
    return float(min(99, p_last + extra))


def calculate_norm_percentiles(df, norms):
    out = df.copy()
    for test in TESTS:
        pcts = []
        for _, r in out.iterrows():
            n = norms[
                (norms["Geslacht"] == r["Geslacht_norm"]) &
                (norms["Leeftijd"] == r["Leeftijd"]) &
                (norms["Test"].str.lower() == test.lower())
            ]
            pcts.append(percentile_from_norm(r[test], n.iloc[0] if len(n) else None))
        out[f"{test} - Vlaams percentiel"] = pcts
    return out


def calculate_school_percentiles(df):
    out = df.copy()
    for test in TESTS:
        col = f"{test} - Schoolpercentiel"
        out[col] = np.nan
        for _, group_idx in out.groupby(["Leeftijd", "Geslacht_norm"]).groups.items():
            vals = out.loc[group_idx, test]
            if vals.notna().sum() >= 5:
                out.loc[group_idx, col] = vals.rank(method="average", pct=True) * 100
    return out


def calculate_domains(df):
    out = df.copy()
    for domain, tests in DOMAIN_MAP.items():
        pct_cols = [f"{t} - Vlaams percentiel" for t in tests]
        out[domain] = out[pct_cols].mean(axis=1)
    out["Bewegingsindex"] = out[list(DOMAIN_MAP.keys())].mean(axis=1)
    out["Sterktes"] = out[list(DOMAIN_MAP.keys())].apply(lambda r: ", ".join(r.sort_values(ascending=False).index[:3]), axis=1)
    out["Groeikansen"] = out[list(DOMAIN_MAP.keys())].apply(lambda r: ", ".join(r.sort_values(ascending=True).index[:2]), axis=1)
    return out


def label_score(x):
    if pd.isna(x):
        return "geen score"
    if x < 40:
        return "groeikans"
    if x < 70:
        return "ontwikkeld"
    if x < 85:
        return "sterkte"
    return "uitgesproken sterkte"


def feedback_text(row):
    domains = list(DOMAIN_MAP.keys())
    strengths = row[domains].sort_values(ascending=False).index[:2].tolist()
    growth = row[domains].sort_values(ascending=True).index[0]
    return (
        f"Je Bewegingsprofiel toont sterke kwaliteiten op vlak van "
        f"{strengths[0].lower()} en {strengths[1].lower()}. "
        f"{growth.capitalize()} biedt momenteel een interessante groeikans. "
        f"Een mogelijke volgende stap is om hier gericht aan te werken, zodat je profiel nog evenwichtiger wordt."
    )


def load_sport_dna(uploaded_file=None):
    if uploaded_file is None:
        return DEFAULT_SPORT_DNA.copy()

    try:
        xls = pd.ExcelFile(uploaded_file)
        sheet = "Totaal" if "Totaal" in xls.sheet_names else xls.sheet_names[0]
        df = pd.read_excel(uploaded_file, sheet_name=sheet)
        # Zoek kolommen
        cols_lower = {str(c).lower().strip(): c for c in df.columns}
        sport_col = next((c for c in df.columns if str(c).lower().strip() in ["sport", "sporten", "sporttak"]), df.columns[0])
        mapping = {}
        for d in DOMAIN_MAP.keys():
            first = d[0].lower()
            found = None
            for c in df.columns:
                cl = str(c).lower().strip()
                if cl == first or cl == d.lower() or d.lower() in cl:
                    found = c
                    break
            if found is None:
                raise ValueError(f"Kolom voor {d} niet gevonden.")
            mapping[found] = d
        out = df[[sport_col] + list(mapping.keys())].rename(columns={sport_col: "Sport", **mapping})
        out["Categorie"] = "SportDNA"
        for d in DOMAIN_MAP.keys():
            out[d] = pd.to_numeric(out[d], errors="coerce")
        out = out.dropna(subset=["Sport"])
        return out
    except Exception as e:
        st.warning(f"SportDNA-bestand kon niet worden gelezen. Standaardbibliotheek wordt gebruikt. Detail: {e}")
        return DEFAULT_SPORT_DNA.copy()


def sport_matches(row, sport_dna, top_n=5):
    domains = list(DOMAIN_MAP.keys())
    student_scale = {}
    for d in domains:
        x = row[d]
        if pd.isna(x):
            student_scale[d] = np.nan
        elif x <= 20:
            student_scale[d] = 1
        elif x <= 40:
            student_scale[d] = 2
        elif x <= 60:
            student_scale[d] = 3
        elif x <= 80:
            student_scale[d] = 4
        else:
            student_scale[d] = 5

    matches = []
    for _, s in sport_dna.iterrows():
        diffs = [abs(student_scale[d] - s[d]) for d in domains if not pd.isna(student_scale[d]) and not pd.isna(s[d])]
        if not diffs:
            score = np.nan
        else:
            score = max(0, 100 - np.mean(diffs) * 25)
        important = sorted(domains, key=lambda d: s[d], reverse=True)[:2]
        matches.append({
            "Sport": s["Sport"],
            "Match": round(score, 1),
            "Waarom": f"Sluit vooral aan bij {important[0].lower()} en {important[1].lower()}."
        })
    return pd.DataFrame(matches).sort_values("Match", ascending=False).head(top_n)


def plot_radar(row, outpath):
    domains = list(DOMAIN_MAP.keys())
    values = [float(row[d]) if not pd.isna(row[d]) else 0 for d in domains]
    angles = np.linspace(0, 2 * np.pi, len(domains), endpoint=False).tolist()
    values += values[:1]
    angles += angles[:1]

    fig = plt.figure(figsize=(5, 5))
    ax = plt.subplot(111, polar=True)
    ax.plot(angles, values, linewidth=2)
    ax.fill(angles, values, alpha=0.15)
    ax.set_xticks(angles[:-1])
    ax.set_xticklabels(domains, fontsize=8)
    ax.set_yticks([20, 40, 60, 80, 100])
    ax.set_ylim(0, 100)
    plt.tight_layout()
    fig.savefig(outpath, dpi=180, bbox_inches="tight")
    plt.close(fig)


def create_student_report(row, sport_dna, outdir):
    safe_name = re.sub(r"[^A-Za-z0-9_-]+", "_", row["Leerling"]).strip("_")
    docx_path = Path(outdir) / f"FIT-O-FOLIO_Bewegingsrapport_{safe_name}.docx"
    radar_path = Path(outdir) / f"radar_{safe_name}.png"
    plot_radar(row, radar_path)

    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.6)
    section.bottom_margin = Inches(0.6)
    section.left_margin = Inches(0.65)
    section.right_margin = Inches(0.65)

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run(APP_NAME)
    run.bold = True
    run.font.size = Pt(20)

    sub = doc.add_paragraph(SLOGAN)
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_heading("Bewegingsrapport", level=1)
    doc.add_paragraph(f"Leerling: {row['Leerling']}")
    doc.add_paragraph(f"Klas: {row.get('Klas', '')}")
    doc.add_paragraph(f"Schooljaar: {row.get('Schooljaar', '')}")
    doc.add_paragraph(f"Leeftijd op testdatum: {row.get('Leeftijd', '')}")

    doc.add_heading("Mijn Bewegingsprofiel", level=2)
    doc.add_picture(str(radar_path), width=Inches(4.8))

    doc.add_heading("Domeinscores", level=2)
    table = doc.add_table(rows=1, cols=3)
    table.style = "Table Grid"
    hdr = table.rows[0].cells
    hdr[0].text = "Domein"
    hdr[1].text = "Score"
    hdr[2].text = "Interpretatie"
    for d in DOMAIN_MAP.keys():
        cells = table.add_row().cells
        cells[0].text = f"{DOMAIN_ICONS[d]} {d.capitalize()}"
        cells[1].text = f"{row[d]:.1f}" if not pd.isna(row[d]) else "-"
        cells[2].text = label_score(row[d])

    doc.add_paragraph(f"Bewegingsindex: {row['Bewegingsindex']:.1f}")
    doc.add_paragraph(f"Sterktes: {row['Sterktes']}")
    doc.add_paragraph(f"Groeikansen: {row['Groeikansen']}")

    doc.add_heading("Mijn verhaal", level=2)
    doc.add_paragraph(feedback_text(row))

    doc.add_heading("SportDNA: mogelijke sportmatches", level=2)
    matches = sport_matches(row, sport_dna)
    for _, m in matches.iterrows():
        doc.add_paragraph(f"{m['Sport']} — {m['Match']}%: {m['Waarom']}")

    doc.add_heading("Reflectie", level=2)
    doc.add_paragraph("Welke sport uit jouw SportDNA-top 5 spreekt jou het meest aan? Leg uit met minstens twee sterktes uit je Bewegingsprofiel.")

    doc.save(docx_path)
    try:
        radar_path.unlink()
    except Exception:
        pass
    return docx_path


def create_overview_doc(processed, outdir):
    path = Path(outdir) / "FIT-O-FOLIO_Klasoverzicht.docx"
    doc = Document()
    doc.add_heading(f"{APP_NAME} — Klasoverzicht", 0)
    doc.add_paragraph(SLOGAN)

    doc.add_heading("Gemiddelde domeinscores", level=1)
    by_class = processed.groupby("Klas")[list(DOMAIN_MAP.keys()) + ["Bewegingsindex"]].mean().round(1).reset_index()
    table = doc.add_table(rows=1, cols=len(by_class.columns))
    table.style = "Table Grid"
    for i, c in enumerate(by_class.columns):
        table.rows[0].cells[i].text = str(c)
    for _, r in by_class.iterrows():
        cells = table.add_row().cells
        for i, c in enumerate(by_class.columns):
            cells[i].text = str(r[c])

    doc.add_heading("Opvallende klassterktes", level=1)
    for klas, g in processed.groupby("Klas"):
        avg = g[list(DOMAIN_MAP.keys())].mean().sort_values(ascending=False)
        doc.add_paragraph(f"{klas}: sterkste domein = {avg.index[0]} ({avg.iloc[0]:.1f})")

    doc.add_heading("Opvallende groeikansen", level=1)
    for klas, g in processed.groupby("Klas"):
        avg = g[list(DOMAIN_MAP.keys())].mean().sort_values(ascending=True)
        doc.add_paragraph(f"{klas}: grootste groeikans = {avg.index[0]} ({avg.iloc[0]:.1f})")

    doc.save(path)
    return path


def create_excel(processed, norms, sport_dna, outdir):
    path = Path(outdir) / "FIT-O-FOLIO_tool.xlsx"
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        processed.to_excel(writer, sheet_name="Data verrijkt", index=False)
        norms.to_excel(writer, sheet_name="Normtabellen", index=False)
        sport_dna.to_excel(writer, sheet_name="SportDNA", index=False)
        processed.groupby("Klas")[list(DOMAIN_MAP.keys()) + ["Bewegingsindex"]].mean().round(1).to_excel(writer, sheet_name="Klasdashboard")
        processed[["Leerling", "Klas", "Bewegingsindex", "Sterktes", "Groeikansen"]].to_excel(writer, sheet_name="Leerlingdashboard", index=False)
    return path


def generate_all(processed, norms, sport_dna):
    tmp = tempfile.mkdtemp(prefix="fitofolio_")
    tmp_path = Path(tmp)
    reports_dir = tmp_path / "leerlingrapporten"
    reports_dir.mkdir()

    excel_path = create_excel(processed, norms, sport_dna, tmp_path)
    overview_path = create_overview_doc(processed, tmp_path)

    report_paths = []
    for _, row in processed.iterrows():
        report_paths.append(create_student_report(row, sport_dna, reports_dir))

    reports_zip = tmp_path / "FIT-O-FOLIO_leerlingrapporten.zip"
    with zipfile.ZipFile(reports_zip, "w", compression=zipfile.ZIP_DEFLATED) as z:
        for p in report_paths:
            z.write(p, arcname=p.name)

    bundle = tmp_path / "FIT-O-FOLIO_output.zip"
    with zipfile.ZipFile(bundle, "w", compression=zipfile.ZIP_DEFLATED) as z:
        z.write(excel_path, arcname=excel_path.name)
        z.write(overview_path, arcname=overview_path.name)
        z.write(reports_zip, arcname=reports_zip.name)

    return excel_path, overview_path, reports_zip, bundle


st.set_page_config(page_title=APP_NAME, page_icon="📈", layout="wide")

st.title(APP_NAME)
st.caption(SLOGAN)

with st.sidebar:
    st.header("1. Upload bestanden")
    results_file = st.file_uploader("Excel met testresultaten", type=["xlsx"])
    boys_pdf = st.file_uploader("Normtabellen jongens (PDF)", type=["pdf"])
    girls_pdf = st.file_uploader("Normtabellen meisjes (PDF)", type=["pdf"])
    sportdna_file = st.file_uploader("SportDNA-matrix (optioneel)", type=["xlsx"])
    st.divider()
    st.write("MVP 1.0: testverwerking, bewegingsprofiel, SportDNA-preview en rapporten.")

if not results_file:
    st.info("Upload eerst een Excelbestand met Sportkompas-testresultaten.")
    st.stop()

try:
    raw = pd.read_excel(results_file)
    results = normalize_results(raw)
except Exception as e:
    st.error(f"Testresultaten konden niet gelezen worden: {e}")
    st.stop()

norm_frames = []
if boys_pdf:
    try:
        norm_frames.append(extract_norms_from_pdf(boys_pdf, "jongens"))
    except Exception as e:
        st.error(f"Jongensnormen konden niet gelezen worden: {e}")
if girls_pdf:
    try:
        norm_frames.append(extract_norms_from_pdf(girls_pdf, "meisjes"))
    except Exception as e:
        st.error(f"Meisjesnormen konden niet gelezen worden: {e}")

if len(norm_frames) < 2:
    st.warning("Upload beide normtabellen om alle percentielen te berekenen.")
    st.dataframe(results.head())
    st.stop()

norms = pd.concat(norm_frames, ignore_index=True)
sport_dna = load_sport_dna(sportdna_file)

try:
    processed = calculate_norm_percentiles(results, norms)
    processed = calculate_school_percentiles(processed)
    processed = calculate_domains(processed)
except Exception as e:
    st.error(f"Berekening mislukt: {e}")
    st.stop()

tab1, tab2, tab3, tab4 = st.tabs(["Dashboard", "Leerlingen", "Normtabellen", "SportDNA"])

with tab1:
    c1, c2, c3 = st.columns(3)
    c1.metric("Leerlingen", len(processed))
    c2.metric("Gemiddelde Bewegingsindex", f"{processed['Bewegingsindex'].mean():.1f}")
    c3.metric("Klassen", processed["Klas"].nunique())

    st.subheader("Gemiddelde domeinscores per klas")
    dash = processed.groupby("Klas")[list(DOMAIN_MAP.keys()) + ["Bewegingsindex"]].mean().round(1)
    st.dataframe(dash, use_container_width=True)

with tab2:
    st.subheader("Verrijkte leerlingdata")
    st.dataframe(processed[["Leerling", "Klas", "Leeftijd", "Bewegingsindex", "Sterktes", "Groeikansen"] + list(DOMAIN_MAP.keys())], use_container_width=True)

    selected = st.selectbox("Bekijk SportDNA-preview voor leerling", processed["Leerling"].tolist())
    row = processed[processed["Leerling"] == selected].iloc[0]
    st.write(feedback_text(row))
    st.dataframe(sport_matches(row, sport_dna), use_container_width=True)

with tab3:
    st.dataframe(norms, use_container_width=True)

with tab4:
    st.dataframe(sport_dna, use_container_width=True)

st.divider()
if st.button("Genereer Excel + Wordrapporten + overzicht", type="primary"):
    with st.spinner("Bestanden worden gegenereerd..."):
        excel_path, overview_path, reports_zip, bundle = generate_all(processed, norms, sport_dna)

    st.success("Klaar.")
    st.download_button("Download volledige ZIP", data=bundle.read_bytes(), file_name="FIT-O-FOLIO_output.zip")
    st.download_button("Download Excel-tool", data=excel_path.read_bytes(), file_name="FIT-O-FOLIO_tool.xlsx")
    st.download_button("Download leerlingrapporten ZIP", data=reports_zip.read_bytes(), file_name="FIT-O-FOLIO_leerlingrapporten.zip")
    st.download_button("Download klasoverzicht Word", data=overview_path.read_bytes(), file_name="FIT-O-FOLIO_Klasoverzicht.docx")
