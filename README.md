# CCIS Graduate Tracer & Curriculum Assessment — Streamlit Dashboard

Interactive Streamlit dashboard replicating the exact graphical visualizations (**Figures 3–21**), KPI cards, color palette, and layout from the CCIS Graduate Tracer Excel workbook.

## Visualizations Included
- **KPI Summary Cards**: Respondents (130), Working (86.2%), First Job IT/IS-Related (63.1%), Current Job IT/IS-Related (65.2%), Earn > ₱20,000/month (38.2%), Mean of Four Sections (3.89)
- **Figure 3**: Stacked vertical bar chart — Respondents by Year Graduated and Program (BSIT vs. BSIS)
- **Figure 4**: Horizontal bar chart — Employment Status (`n = 130`)
- **Figure 5 (a) & 5 (b)**: Pie charts — IT/IS Job Relatedness (First job vs. Current job)
- **Figure 6**: Horizontal bar chart — Distribution of Current Job Positions (`n = 110`)
- **Figure 7 (a) & 7 (b)**: Horizontal bar charts — Place of Work (`n = 72`) and Sector of Employment (`n = 78`)
- **Figure 8 & Figure 9**: Vertical bar charts — Duration of First Employment (`n = 126`) and Current Gross Monthly Salary Range (`n = 110`)
- **Figure 10 & Figure 11**: Horizontal bar charts — Special Skills Used (`n = 120`) and Employment Challenges (`n = 77`)
- **Figures 12, 13, 16, 18**: Horizontal bar charts with **±1 SD error bars** — Likert item ratings for all 4 assessment sections
- **Figure 14**: Shaded Competency Correspondence Matrix (Weighted Means by Program and Job Relatedness)
- **Figures 15, 17, 19**: Horizontal bar charts — Thematic coding of open-ended competencies, emerging technologies, and curriculum recommendations
- **Figure 20**: Clustered bar chart — Mean Ratings of the Four Sections (All, BSIT, BSIS)
- **Figure 21**: Shaded Spearman Correlation Matrix with exact Excel cell shading and significance stars

## Quick Start

```powershell
.venv\Scripts\streamlit.exe run app.py
```

Or if using your own Python environment:

```powershell
pip install -r requirements.txt
streamlit run app.py
```

You can also upload an updated `.xlsx` workbook (containing the `Dashboard Data` sheet) from the inline **Options & Data** menu in the toolbar to refresh the visualizations live.
