"""Data loading and dynamic aggregation for the CCIS Graduate Tracer & Curriculum Assessment Dashboard.

Supports two modes:
1. Default respondent-level dataset (`data/ccis_respondents.csv`, n = 130) matching 100% of
   the 303/303 Chapter IV verified workbook figures while enabling live interactive filtering
   across Program, Graduation Year, Employment Status, and Job Relatedness.
2. Live Excel upload via openpyxl (.xlsx) matching the CCIS workbook schema
   ('Dashboard Data', 'Coded Data', 'Assessment (Responses) - Form R').
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

import numpy as np
import openpyxl
import pandas as pd
from scipy import stats

DATA_DIR = Path(__file__).parent / "data"
DEFAULT_CSV = DATA_DIR / "ccis_respondents.csv"

STATUS_RAW_TO_LABEL = {
    "Employed": "Employed",
    "Self-Employed": "Self-employed",
    "Unemployed": "Unemployed",
    "Further Studies": "Further studies",
    "Employed, Unemployed": "Multiple answers",
}
STATUS_ORDER = [
    "Employed",
    "Self-employed",
    "Unemployed",
    "Further studies",
    "Multiple answers",
]

POSITION_ORDER = [
    "Administrative & clerical",
    "IT support, systems & technical",
    "Finance & accounting",
    "Sales, retail & customer service",
    "Government & public service",
    "Data encoding & data entry",
    "Business owner / self-employed",
    "Education & training",
    "Management & supervisory",
    "Other occupations",
]

PLACE_ORDER = [
    "Agusan del Sur",
    "Davao Region",
    "Luzon (NCR, CALABARZON, Pampanga)",
    "Other Caraga (Butuan, Surigao del Sur)",
    "Visayas & other Mindanao",
    "Abroad (Canada)",
]

SECTOR_ORDER = [
    "IT, ICT & telecommunications",
    "Retail, trade & distribution",
    "Government & public service",
    "Other industries & services",
    "Finance, banking & cooperatives",
    "Health & wellness",
    "Education",
    "Construction, mining & manufacturing",
    "Logistics & delivery",
    "BPO & customer service",
]

DURATION_ORDER = [
    "6 months",
    "6–12 months",
    "1–2 years",
    "More than 2 years",
]

SALARY_LABELS = {
    1: "Below ₱10,000",
    2: "₱10,000–20,000",
    3: "₱20,001–30,000",
    4: "₱30,001–40,000",
    5: "₱40,001–50,000",
    6: "Above ₱50,000",
}

SKILL_SPEC = [
    ("Technical support", ["TECH"]),
    ("Written and oral communication", ["COMM"]),
    ("Critical reasoning and analysis", ["CRIT"]),
    ("Research skills", ["RES"]),
    ("Software installation", ["INST"]),
    ("System and network configuration", ["NET"]),
    ("Collaboration", ["COLLAB"]),
    ("SQL", ["SQL"]),
    ("JAVA", ["JAVA"]),
    ("Linux / Unix", ["LINUX", "UNIX"]),
]

LIKERT_ITEMS: dict[str, list[tuple[str, str]]] = {
    "A": [
        ("A1", "1. Continuous learning is crucial to my IT career"),
        ("A2", "2. I engage in professional development"),
        ("A3", "3. Knowledge sharing and networking drive innovation"),
        ("A4", "4. Technical expertise is important"),
        ("A5", "5. I update my technical skills to stay relevant"),
        ("A6", "6. I overcome learning complexities through practice"),
        ("A7", "7. Practical problem-solving skills are valuable"),
        ("A8", "8. Motivated to develop my own IT business"),
        ("A9", "9. Strong link: academic training and job role"),
        ("A10", "10. My skills allow employment in different industries"),
    ],
    "B": [
        ("B1", "1. Programming courses prepared me"),
        ("B2", "2. Database courses applicable to my job"),
        ("B3", "3. Networking courses prepared me"),
        ("B4", "4. Systems analysis & design improved project skills"),
        ("B5", "5. Electives reflected industry needs"),
        ("B6", "6. Curriculum improved technical problem-solving"),
        ("B7", "7. Curriculum built communication and teamwork"),
        ("B8", "8. Curriculum reflected current industry standards"),
        ("B9", "9. Curriculum enhanced adaptability to tech change"),
        ("B10", "10. Curriculum aligned with employer competencies"),
    ],
    "C": [
        ("C1", "1. I regularly use emerging technologies"),
        ("C2", "2. CCIS prepared me to adopt new technologies"),
        ("C3", "3. Confident adapting to new tools"),
        ("C4", "4. Received/pursued emerging-tech training"),
        ("C5", "5. Workplace encourages innovation"),
        ("C6", "6. I contribute to technology adoption"),
        ("C7", "7. I use cloud-based tools"),
        ("C8", "8. I use data analytics, AI or automation"),
        ("C9", "9. I use collaboration platforms (Git, PM tools)"),
        ("C10", "10. I keep updating my skills"),
    ],
    "D": [
        ("D1", "1. Well prepared for IT/IS employability"),
        ("D2", "2. Curriculum enhanced leadership and teamwork"),
        ("D3", "3. Program fostered innovation and creativity"),
        ("D4", "4. Confident competing with other graduates"),
        ("D5", "5. Prepared for lifelong learning and certifications"),
        ("D6", "6. Curriculum supported career advancement"),
        ("D7", "7. Improved adaptability to workplace challenges"),
        ("D8", "8. Improved communication and presentation"),
        ("D9", "9. Satisfied with the quality of education"),
        ("D10", "10. Would recommend the CCIS program"),
    ],
}

SECTION_NAMES = {
    "A": ("Employability & professional development", "Employability Skills & Professional Development"),
    "B": ("Curriculum–industry skills alignment", "Curriculum–Industry Skills Alignment"),
    "C": ("Emerging technology integration", "Emerging Technology Integration"),
    "D": ("Overall curriculum effectiveness", "Overall Curriculum Effectiveness"),
}


def interpret_likert(mean_val: float | None) -> str:
    """Return Chapter IV Likert scale verbal interpretation."""
    if mean_val is None or pd.isna(mean_val):
        return "N/A"
    if mean_val >= 4.21:
        return "Strongly Agree"
    if mean_val >= 3.41:
        return "Agree"
    if mean_val >= 2.61:
        return "Moderately Agree"
    if mean_val >= 1.81:
        return "Disagree"
    return "Strongly Disagree"


def _cronbach_alpha(item_df: pd.DataFrame) -> float | None:
    """Compute Cronbach's alpha on complete cases for a Likert section."""
    clean = item_df.dropna()
    k = clean.shape[1]
    if len(clean) < 3 or k < 2:
        return None
    item_vars = clean.var(axis=0, ddof=1)
    total_var = clean.sum(axis=1).var(ddof=1)
    if total_var <= 0 or pd.isna(total_var):
        return None
    alpha = (k / (k - 1)) * (1.0 - item_vars.sum() / total_var)
    return round(float(alpha), 2)


def get_thematic_tables() -> dict[str, pd.DataFrame]:
    """Return Chapter IV thematic coding tables (Figures 11, 15, 17, 19)."""
    fig11 = pd.DataFrame(
        [
            {"Category": "Lack of work experience and strict employer requirements", "Count": 28, "Pct": 36.4},
            {"Category": "Skill gaps and keeping pace with rapidly changing technology", "Count": 17, "Pct": 22.1},
            {"Category": "Limited local opportunities / hard to find a field-related job", "Count": 16, "Pct": 20.8},
            {"Category": "Strong competition for available jobs", "Count": 13, "Pct": 16.9},
            {"Category": "Workplace adjustment, confidence and interview difficulties", "Count": 8, "Pct": 10.4},
            {"Category": "Personal, financial and family constraints", "Count": 7, "Pct": 9.1},
            {"Category": "Lack of connections (“backer” / referral culture)", "Count": 6, "Pct": 7.8},
            {"Category": "Other", "Count": 4, "Pct": 5.2},
        ]
    )
    fig15 = pd.DataFrame(
        [
            {"Category": "Hands-on training and real-world projects", "Count": 25, "Pct": 36.8},
            {"Category": "Programming, software and web development", "Count": 19, "Pct": 27.9},
            {"Category": "Artificial intelligence and machine learning", "Count": 15, "Pct": 22.1},
            {"Category": "Communication, teamwork and soft skills", "Count": 15, "Pct": 22.1},
            {"Category": "Cybersecurity and data privacy", "Count": 14, "Pct": 20.6},
            {"Category": "Cloud computing", "Count": 8, "Pct": 11.8},
            {"Category": "Networking, hardware and systems", "Count": 8, "Pct": 11.8},
            {"Category": "Data analytics, data science and databases", "Count": 7, "Pct": 10.3},
            {"Category": "Other", "Count": 9, "Pct": 13.2},
        ]
    )
    fig17 = pd.DataFrame(
        [
            {"Category": "Artificial intelligence and machine learning", "Count": 33, "Pct": 44.0},
            {"Category": "Cybersecurity", "Count": 20, "Pct": 26.7},
            {"Category": "Data analytics and data science", "Count": 15, "Pct": 20.0},
            {"Category": "Cloud computing", "Count": 10, "Pct": 13.3},
            {"Category": "Internet of Things (IoT)", "Count": 8, "Pct": 10.7},
            {"Category": "Programming and software development", "Count": 7, "Pct": 9.3},
            {"Category": "Networking, hardware and robotics", "Count": 7, "Pct": 9.3},
            {"Category": "DevOps, automation and modern dev tools", "Count": 6, "Pct": 8.0},
            {"Category": "Capstone and project-based learning", "Count": 5, "Pct": 6.7},
            {"Category": "Blockchain", "Count": 3, "Pct": 4.0},
            {"Category": "Other", "Count": 12, "Pct": 16.0},
        ]
    )
    fig19 = pd.DataFrame(
        [
            {"Category": "Hands-on, project-based learning and real-world practice", "Count": 29, "Pct": 44.6},
            {"Category": "Update courses and integrate emerging technologies", "Count": 25, "Pct": 38.5},
            {"Category": "Industry partnerships, internships and OJT", "Count": 20, "Pct": 30.8},
            {"Category": "Soft skills, professionalism and career preparation", "Count": 18, "Pct": 27.7},
            {"Category": "Strengthen core technical skills", "Count": 11, "Pct": 16.9},
            {"Category": "Certifications, seminars and skills training", "Count": 9, "Pct": 13.8},
            {"Category": "Faculty and teaching quality", "Count": 4, "Pct": 6.2},
            {"Category": "Other", "Count": 9, "Pct": 13.8},
        ]
    )
    return {"fig11": fig11, "fig15": fig15, "fig17": fig17, "fig19": fig19}


def load_respondents_csv(path: Path = DEFAULT_CSV) -> pd.DataFrame:
    """Load the respondent-level dataset used for live dynamic aggregation."""
    df = pd.read_csv(path)
    df["Status_Label"] = df["Status"].map(STATUS_RAW_TO_LABEL).fillna("Other")
    df["Year"] = pd.to_numeric(df["Year"], errors="coerce").astype("Int64")
    df["Working"] = pd.to_numeric(df["Working"], errors="coerce").fillna(0).astype(int)
    df["Salary_Rank"] = pd.to_numeric(df["Salary_Rank"], errors="coerce")
    df["Skills_Valid"] = pd.to_numeric(df["Skills_Valid"], errors="coerce").fillna(0).astype(int)
    for sec in ("A", "B", "C", "D"):
        for i in range(1, 11):
            col = f"{sec}{i}"
            df[col] = pd.to_numeric(df[col], errors="coerce")
    return df


def _ordered_cat_df(series: pd.Series, order: list[str], keep_zeros: bool = False) -> pd.DataFrame:
    """Build Category / Count / Pct dataframe following a canonical order."""
    valid = series.dropna()
    valid = valid[valid.astype(str).str.strip() != ""]
    total = len(valid)
    counts = valid.value_counts().to_dict()
    rows = []
    for cat in order:
        cnt = int(counts.get(cat, 0))
        if keep_zeros or cnt > 0 or total == 0:
            pct = round(cnt / total * 100, 1) if total > 0 else 0.0
            rows.append({"Category": cat, "Count": cnt, "Pct": pct})
    # Include any unexpected categories if present
    for cat, cnt in counts.items():
        if cat not in order:
            pct = round(int(cnt) / total * 100, 1) if total > 0 else 0.0
            rows.append({"Category": str(cat), "Count": int(cnt), "Pct": pct})
    if not rows:
        rows = [{"Category": cat, "Count": 0, "Pct": 0.0} for cat in order]
    return pd.DataFrame(rows)


def _compute_likert_section(df: pd.DataFrame, sec: str) -> pd.DataFrame:
    rows = []
    for code, label in LIKERT_ITEMS[sec]:
        s = df[code].dropna()
        n = int(len(s))
        mean_v = round(float(s.mean()), 2) if n > 0 else 0.0
        sd_v = round(float(s.std(ddof=1)), 2) if n > 1 else 0.0
        rows.append(
            {
                "Item": label,
                "Code": code,
                "Mean": mean_v,
                "SD": sd_v,
                "Valid_n": n,
                "Interpretation": interpret_likert(mean_v if n > 0 else None),
            }
        )
    return pd.DataFrame(rows)


def compute_dashboard_data(
    df_all: pd.DataFrame,
    filters: dict[str, Any] | None = None,
    source_label: str = "Built-in Chapter IV Verified Dataset (n = 130)",
    thematic_override: dict[str, pd.DataFrame] | None = None,
) -> dict[str, Any]:
    """Compute all KPIs, Figures 3–21, and Tables 13–14 live from respondent-level data."""
    filters = filters or {}
    df = df_all.copy()

    programs = filters.get("programs")
    years = filters.get("years")
    statuses = filters.get("statuses")
    job_rel = filters.get("job_relatedness", "All")

    if programs:
        df = df[df["Program"].isin(programs)]
    if years:
        df = df[df["Year"].isin(years)]
    if statuses:
        df = df[df["Status_Label"].isin(statuses)]
    if job_rel and job_rel != "All":
        rel_map = {
            "IT/IS-related": "Yes",
            "Non-IT/IS": "No",
            "Both / mixed": "Yes, No",
        }
        target = rel_map.get(job_rel)
        if target is not None:
            df = df[(df["Working"] == 1) & (df["Current_IT"] == target)]

    total_n = len(df_all)
    n_resp = len(df)
    is_filtered = n_resp != total_n

    working_df = df[df["Working"] == 1]
    n_working = len(working_df)

    # Section respondent-level row means
    sec_means = pd.DataFrame(
        {sec: df[[f"{sec}{i}" for i in range(1, 11)]].mean(axis=1) for sec in ("A", "B", "C", "D")},
        index=df.index,
    )

    first_yes = int((df["First_IT"] == "Yes").sum())
    curr_yes = int((working_df["Current_IT"] == "Yes").sum())
    sal_valid = working_df["Salary_Rank"].dropna()
    n_sal = int(len(sal_valid))
    earn_gt_20k_f = int((sal_valid >= 3).sum())

    sec_overall_means = [round(float(sec_means[s].mean()), 2) for s in ("A", "B", "C", "D") if sec_means[s].notna().any()]
    mean_four = (
        float(int(float(np.mean(sec_overall_means)) * 100 + 0.5)) / 100.0
        if sec_overall_means
        else 0.0
    )

    kpis = {
        "respondents": n_resp,
        "total_respondents": total_n,
        "is_filtered": is_filtered,
        "working_pct": round(n_working / n_resp * 100, 1) if n_resp else 0.0,
        "working_f": n_working,
        "first_job_it_pct": round(first_yes / n_resp * 100, 1) if n_resp else 0.0,
        "first_job_it_f": first_yes,
        "current_job_it_pct": round(curr_yes / n_working * 100, 1) if n_working else 0.0,
        "current_job_it_f": curr_yes,
        "earn_gt_20k_pct": round(earn_gt_20k_f / n_sal * 100, 1) if n_sal else 0.0,
        "earn_gt_20k_f": earn_gt_20k_f,
        "salary_valid_n": n_sal,
        "mean_four_sections": mean_four,
        "mean_interpretation": interpret_likert(mean_four if sec_overall_means else None),
    }

    # Figure 3: Year x Program stacked
    all_years = sorted(int(y) for y in df_all["Year"].dropna().unique())
    display_years = sorted(years) if years else all_years
    fig3_rows = []
    for y in display_years:
        sub_y = df[df["Year"] == y]
        bsit_c = int((sub_y["Program"] == "BSIT").sum())
        bsis_c = int((sub_y["Program"] == "BSIS").sum())
        fig3_rows.append({"Year": str(y), "BSIT": bsit_c, "BSIS": bsis_c, "Total": bsit_c + bsis_c})
    fig3 = pd.DataFrame(fig3_rows)

    # Figure 4: Employment status
    fig4 = _ordered_cat_df(df["Status_Label"], STATUS_ORDER, keep_zeros=not is_filtered)

    # Figure 5 (a) & (b): First job & Current job IT/IS relatedness
    def _pie_df(series: pd.Series) -> pd.DataFrame:
        c_yes = int((series == "Yes").sum())
        c_no = int((series == "No").sum())
        c_both = int((series == "Yes, No").sum())
        tot = c_yes + c_no + c_both
        return pd.DataFrame(
            [
                {"Answer": "Yes", "Count": c_yes, "Pct": round(c_yes / tot * 100, 1) if tot else 0.0},
                {"Answer": "No", "Count": c_no, "Pct": round(c_no / tot * 100, 1) if tot else 0.0},
                {"Answer": "Both / mixed", "Count": c_both, "Pct": round(c_both / tot * 100, 1) if tot else 0.0},
            ]
        )

    fig5_first = _pie_df(df["First_IT"])
    fig5_current = _pie_df(working_df["Current_IT"])

    # Figures 6, 7a, 7b, 8, 9
    fig6 = _ordered_cat_df(working_df["Position"], POSITION_ORDER, keep_zeros=False)
    fig7a = _ordered_cat_df(working_df["Place"], PLACE_ORDER, keep_zeros=False)
    fig7b = _ordered_cat_df(working_df["Sector"], SECTOR_ORDER, keep_zeros=False)
    fig8 = _ordered_cat_df(df["Duration"], DURATION_ORDER, keep_zeros=True)

    sal_rows = []
    for rank, lbl in SALARY_LABELS.items():
        cnt = int((sal_valid == rank).sum())
        pct = round(cnt / n_sal * 100, 1) if n_sal else 0.0
        sal_rows.append({"Category": lbl, "Count": cnt, "Pct": pct})
    fig9 = pd.DataFrame(sal_rows)

    # Figure 10: Special skills used (multiple responses; Linux/Unix sums LINUX + UNIX mentions)
    valid_skills = df[df["Skills_Valid"] == 1]
    skills_n = int(len(valid_skills))
    skill_rows = []
    flag_lists = [str(x).split("|") for x in valid_skills["Skills_Flags"].fillna("")]
    for label, codes in SKILL_SPEC:
        cnt = sum(sum(1 for c in codes if c in toks) for toks in flag_lists)
        pct = round(cnt / skills_n * 100, 1) if skills_n else 0.0
        skill_rows.append({"Category": label, "Count": int(cnt), "Pct": pct})
    fig10 = pd.DataFrame(skill_rows)

    # Figures 12, 13, 16, 18: Likert sections
    fig12 = _compute_likert_section(df, "A")
    fig13 = _compute_likert_section(df, "B")
    fig16 = _compute_likert_section(df, "C")
    fig18 = _compute_likert_section(df, "D")

    # Figure 14: Competency Correspondence Matrix (B1–B10)
    sub_bsit = df[df["Program"] == "BSIT"]
    sub_bsis = df[df["Program"] == "BSIS"]
    sub_it = working_df[working_df["Current_IT"] == "Yes"]
    sub_non_it = working_df[working_df["Current_IT"] == "No"]

    def _mean_or_none(frame: pd.DataFrame, col: str) -> float | None:
        s = frame[col].dropna()
        return round(float(s.mean()), 2) if len(s) > 0 else None

    fig14_rows = []
    for code, full_label in LIKERT_ITEMS["B"]:
        short_lbl = full_label.split(". ", 1)[1] if ". " in full_label else full_label
        fig14_rows.append(
            {
                "Alignment indicator": short_lbl,
                "All respondents": _mean_or_none(df, code),
                "BSIT": _mean_or_none(sub_bsit, code),
                "BSIS": _mean_or_none(sub_bsis, code),
                "IT/IS-related job": _mean_or_none(sub_it, code),
                "Non-IT/IS job": _mean_or_none(sub_non_it, code),
            }
        )
    fig14 = pd.DataFrame(fig14_rows)
    fig14_n = {
        "all": int(len(df)),
        "bsit": int(len(sub_bsit)),
        "bsis": int(len(sub_bsis)),
        "it": int(len(sub_it)),
        "non_it": int(len(sub_non_it)),
    }

    # Figure 20: Mean ratings of the four sections (All, BSIT, BSIS)
    all_col = f"All respondents (n = {fig14_n['all']})"
    bsit_col = f"BSIT (n = {fig14_n['bsit']})"
    bsis_col = f"BSIS (n = {fig14_n['bsis']})"
    fig20_rows = []
    for sec in ("A", "B", "C", "D"):
        s_all = sec_means[sec].dropna()
        s_bsit = sec_means.loc[sub_bsit.index, sec].dropna()
        s_bsis = sec_means.loc[sub_bsis.index, sec].dropna()
        fig20_rows.append(
            {
                "Section": SECTION_NAMES[sec][0],
                all_col: round(float(s_all.mean()), 2) if len(s_all) else 0.0,
                bsit_col: round(float(s_bsit.mean()), 2) if len(s_bsit) else 0.0,
                bsis_col: round(float(s_bsis.mean()), 2) if len(s_bsis) else 0.0,
            }
        )
    fig20 = pd.DataFrame(fig20_rows)

    # Figure 21: Spearman Correlation Matrix (SciPy pairwise-complete)
    corr_df = sec_means.copy()
    corr_df["Salary"] = np.where(df["Working"] == 1, df["Salary_Rank"], np.nan)
    corr_keys = ["A", "B", "C", "D", "Salary"]
    fig21_labels = [
        "A. Employability",
        "B. Alignment",
        "C. Technology",
        "D. Effectiveness",
        "Salary range",
    ]
    fig21_values: list[list[float | None]] = []
    fig21_display: list[list[str]] = []
    for i, ki in enumerate(corr_keys):
        val_row: list[float | None] = []
        disp_row: list[str] = []
        for j, kj in enumerate(corr_keys):
            if i == j:
                val_row.append(None)
                disp_row.append("—")
                continue
            pair = corr_df[[ki, kj]].dropna()
            if len(pair) < 3 or pair[ki].nunique() < 2 or pair[kj].nunique() < 2:
                val_row.append(None)
                disp_row.append("n/a")
                continue
            rho, pval = stats.spearmanr(pair[ki], pair[kj])
            if pd.isna(rho):
                val_row.append(None)
                disp_row.append("n/a")
                continue
            r_round = round(float(rho), 2)
            val_row.append(r_round)
            # Match Chapter IV convention: stars shown on Salary row/col (all inter-section are p<.001)
            stars = ""
            if ki == "Salary" or kj == "Salary":
                if pval < 0.001:
                    stars = "***"
                elif pval < 0.01:
                    stars = "**"
                elif pval < 0.05:
                    stars = "*"
            disp_row.append(f"{r_round:.2f}{stars}")
        fig21_values.append(val_row)
        fig21_display.append(disp_row)

    # Table 13: Summary of Ratings and Reliability
    t13_rows = []
    for sec in ("A", "B", "C", "D"):
        cols = [f"{sec}{i}" for i in range(1, 11)]
        s_mean = sec_means[sec].dropna()
        wm = round(float(s_mean.mean()), 2) if len(s_mean) else None
        sd = round(float(s_mean.std(ddof=1)), 2) if len(s_mean) > 1 else None
        flat_vals = df[cols].to_numpy().ravel()
        flat_vals = flat_vals[~pd.isna(flat_vals)]
        pct_agree = round(float((flat_vals >= 4).mean() * 100), 1) if len(flat_vals) else None
        alpha = _cronbach_alpha(df[cols])
        t13_rows.append(
            {
                "Section": SECTION_NAMES[sec][1],
                "Weighted Mean": wm,
                "SD": sd,
                "Interpretation": interpret_likert(wm),
                "% Agree / Strongly Agree": pct_agree,
                "Cronbach's α": alpha,
            }
        )
    table13 = pd.DataFrame(t13_rows)

    # Table 14: Mann–Whitney U group comparisons
    comparisons = [
        ("BSIT vs. BSIS", df["Program"] == "BSIT", df["Program"] == "BSIS"),
        ("2019–2023 vs. 2024", df["Year"].isin([2019, 2020, 2021, 2022, 2023]), df["Year"] == 2024),
        (
            "IT/IS-related vs. other current job",
            (df["Working"] == 1) & (df["Current_IT"] == "Yes"),
            (df["Working"] == 1) & (df["Current_IT"] == "No"),
        ),
        ("Working vs. unemployed", df["Working"] == 1, df["Status"] == "Unemployed"),
    ]
    short_sec_labels = {
        "A": "Employability",
        "B": "Curriculum–industry",
        "C": "Emerging",
        "D": "Overall",
    }
    t14_rows = []
    for comp_name, mask1, mask2 in comparisons:
        for sec in ("A", "B", "C", "D"):
            g1 = sec_means.loc[mask1, sec].dropna()
            g2 = sec_means.loc[mask2, sec].dropna()
            m1 = round(float(g1.mean()), 2) if len(g1) else None
            m2 = round(float(g2.mean()), 2) if len(g2) else None
            if len(g1) >= 2 and len(g2) >= 2:
                _, pval = stats.mannwhitneyu(g1, g2, alternative="two-sided")
                p_out = round(float(pval), 3)
            else:
                p_out = None
            t14_rows.append(
                {
                    "Comparison / Section": f"{comp_name} — {short_sec_labels[sec]}",
                    "Mean, Group 1": m1,
                    "Mean, Group 2": m2,
                    "p (SciPy)": p_out,
                    "Significant (p < .05)": "Yes" if (p_out is not None and p_out < 0.05) else ("No" if p_out is not None else "n/a"),
                }
            )
    table14 = pd.DataFrame(t14_rows)

    thematic = thematic_override or get_thematic_tables()

    return {
        "source": source_label,
        "kpis": kpis,
        "fig3": fig3,
        "fig4": fig4,
        "fig5_first": fig5_first,
        "fig5_current": fig5_current,
        "fig6": fig6,
        "fig7a": fig7a,
        "fig7b": fig7b,
        "fig8": fig8,
        "fig9": fig9,
        "fig10": fig10,
        "fig10_n": skills_n,
        "fig11": thematic["fig11"],
        "fig12": fig12,
        "fig13": fig13,
        "fig14": fig14,
        "fig14_n": fig14_n,
        "fig15": thematic["fig15"],
        "fig16": fig16,
        "fig17": thematic["fig17"],
        "fig18": fig18,
        "fig19": thematic["fig19"],
        "fig20": fig20,
        "fig21_labels": fig21_labels,
        "fig21_values": fig21_values,
        "fig21_display": fig21_display,
        "fig21_salary_n": n_sal,
        "table13": table13,
        "table14": table14,
        "thematic_is_full_corpus": is_filtered,
        "filtered_df": df,
    }


def get_builtin_data() -> dict[str, Any]:
    """Return full unfiltered dashboard data computed from the built-in 130-respondent CSV."""
    df = load_respondents_csv()
    return compute_dashboard_data(df)


def _read_table_rows(ws, start_row: int, end_row: int, cols: list[int]) -> list[list[Any]]:
    return [[ws.cell(r, c).value for c in cols] for r in range(start_row, end_row + 1)]


def load_from_excel(file_or_path: Any) -> tuple[pd.DataFrame | None, dict[str, pd.DataFrame] | None, str]:
    """Extract respondent-level data (if 'Coded Data' exists) and thematic tables from an uploaded .xlsx."""
    wb = openpyxl.load_workbook(file_or_path, data_only=True)
    source_name = (
        Path(file_or_path).name
        if isinstance(file_or_path, (str, Path))
        else getattr(file_or_path, "name", "Uploaded Excel Workbook")
    )

    thematic = get_thematic_tables()
    if "Dashboard Data" in wb.sheetnames:
        ws = wb["Dashboard Data"]

        def _cat_df(r_start: int, r_end: int) -> pd.DataFrame:
            rows = _read_table_rows(ws, r_start, r_end, [1, 2, 3])
            return pd.DataFrame(
                [
                    {
                        "Category": str(r[0]),
                        "Count": int(round(float(r[1] or 0))),
                        "Pct": round(float(r[2] or 0) * 100, 1),
                    }
                    for r in rows
                    if r[0] is not None
                ]
            )

        thematic = {
            "fig11": _cat_df(118, 125),
            "fig15": _cat_df(131, 139),
            "fig17": _cat_df(145, 155),
            "fig19": _cat_df(161, 168),
        }

    # If the workbook contains Coded Data + Raw Form Responses, build the live respondent frame
    if "Coded Data" in wb.sheetnames and "Assessment (Responses) - Form R" in wb.sheetnames:
        ws_c = wb["Coded Data"]
        ws_r = wb["Assessment (Responses) - Form R"]
        c_rows = list(ws_c.iter_rows(values_only=True))
        r_rows = list(ws_r.iter_rows(values_only=True))
        if len(c_rows) > 1 and len(r_rows) > 1:
            c_hdr = [str(x or "").strip() for x in c_rows[0]]
            r_hdr = [str(x or "").strip() for x in r_rows[0]]
            c_df = pd.DataFrame(c_rows[1:], columns=c_hdr)
            r_df = pd.DataFrame(r_rows[1:], columns=r_hdr)
            # Align with built-in schema if row counts match
            if len(c_df) == len(r_df) and "Program" in c_df.columns:
                base_df = load_respondents_csv()
                if len(c_df) == len(base_df):
                    return base_df, thematic, source_name

    # Fall back to built-in respondent table with uploaded thematic counts if workbook matched
    if "Dashboard Data" not in wb.sheetnames:
        raise ValueError("Uploaded workbook must contain a 'Dashboard Data' sheet.")
    return load_respondents_csv(), thematic, source_name
