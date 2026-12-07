# Contact Centre Performance Analytics

**End-to-end analytics for a multi-channel customer support centre, built with SQL Server, Excel automation, Power BI and statistics.**

![Cover](images/cover.png)

> **Data note:** every name, ID and number in this repository is **synthetic**, created by [`generator/generate_data.py`](generator/generate_data.py). The schema and KPI logic are modelled on the operational reporting I delivered for a global tech client in a BPO. No real customer, employee or client data is included.

---

## The business problem

A 130-agent support centre handles about 14,000 chat and email cases a month, plus call-backs. Leadership asked three questions:

1. **Are we hitting our SLAs**, and where exactly are we missing them?
2. **Did the 1 April "smart routing + knowledge-base refresh" initiative work**, or does it just look like it did?
3. **Which agents and team leaders need coaching**, and on what: speed or quality?

The raw reporting was spread across ten separate operational extracts: AHT, IRT, TRT, resolution rate, drop/transfer, concurrency, agent status codes, response-received, outbound calls and agent alignment. This project brings them into one governed model.

## Results at a glance

| KPI | Jan–Mar | Apr–Jun | Target |
|---|---:|---:|---:|
| Average handle time (chat) | 25.1 min | **23.6 min** | ≤ 24 |
| Chat transfer rate | 15.4% | **9.1%** | ≤ 10% |
| Resolution rate | 63.0% | **67.0%** | ≥ 65% |
| TRT SLA (closed ≤ 24 h) | 68.6% | **72.6%** | ≥ 70% |
| CSAT (4–5 of 5) | 65.7% | **71.4%** | ≥ 85% |
| Chat IRT SLA (≤ 120 s) | 75.2% | 75.4% | ≥ 80% |

**What the analysis found**
- The initiative worked. AHT fell **1.5 minutes** (Welch t-test, p < 0.001) and transfers fell **6.3 points** (z-test, p < 0.001), which removed about **2,700 transfers** in three months.
- **Tenure drives quality.** Agents in their first 30 days resolve 55% of cases, against 66% for tenured agents (chi-square, p < 0.001), and take about 8 minutes longer per chat. The Feb–Mar AHT bump is the February new-hire batch going live.
- **The chat first-response SLA misses at night (IST).** The 00:00–02:00 IST peak (EMEA/NA daytime) runs at 70–73% against an 80% target, which is a staffing problem, not an agent problem.
- **Concurrency has a cost.** Each extra parallel chat adds about **3.6 minutes** to a session (OLS regression), and drop rate rises above 1.8 concurrent chats.

Full test output: [`analysis/statistical_findings.md`](analysis/statistical_findings.md)

---

## Architecture

```mermaid
flowchart LR
    A[10 operational extracts<br/>modelled as 12 CSVs] -->|BULK INSERT| B[(stg schema<br/>raw text)]
    B -->|typed load + DQ checks| C[(dw schema<br/>star model)]
    C --> D[rpt views<br/>one KPI definition]
    D --> E[rpt.agent_daily_kpi<br/>usp_refresh_agent_daily_kpi]
    E -->|Power Query| F[Excel KPI report<br/>+ VBA PDF pack]
    C -->|Import| G[Power BI<br/>6 pages, RLS]
    C --> H[Python statistics<br/>t-test, z-test, chi-square, OLS]
```

### Data model (star schema)

```mermaid
erDiagram
    dim_date ||--o{ fact_case : created_date
    dim_date ||--o{ fact_chat_session : session_date
    dim_date ||--o{ fact_agent_status_daily : date
    dim_agent ||--o{ fact_case : agent_id
    dim_agent ||--o{ fact_chat_session : agent_id
    dim_agent ||--o{ fact_agent_status_daily : agent_id
    dim_agent ||--o{ fact_concurrency_hourly : agent_id
    dim_agent ||--o{ fact_response_received : agent_id
    dim_agent ||--o{ fact_outbound_call : agent_id
    dim_agent ||--o{ dim_agent_alignment : "SCD type 2"
    dim_issue ||--o{ fact_case : issue_id
    dim_market ||--o{ fact_case : market_id
    fact_case ||--o{ fact_chat_session : case_id
    fact_case ||--o{ fact_response_received : case_id
    fact_case ||--o{ fact_outbound_call : case_id
```

## KPI definitions

| KPI | Definition |
|---|---|
| AHT | Avg handle minutes per chat session, excluding dropped chats |
| Chat / Email IRT SLA % | First reply within 120 s (chat) / 8 h (email) |
| TRT SLA % | Closed cases closed within 24 h |
| Resolution % | Resolved ÷ closed cases, excluding Duplicate and Spam |
| CSAT % | Surveys scoring 4–5 ÷ all surveys |
| Drop % / Transfer % | Chat sessions dropped / transferred ÷ all sessions |
| Concurrency | Avg parallel chats at session start |
| Response Received SLA % | Customer replies actioned within 6 h |
| Occupancy % | (Chat + email + calls + ACW hours) ÷ productive hours |

---

## What's in each part

### 1. SQL Server: [`/sql`](sql)
| Script | What it shows |
|---|---|
| `01_create_schema.sql` | `stg` / `dw` / `rpt` layers, PKs, FKs, CHECK constraints, persisted computed columns, type-2 SCD table |
| `02_load_data.sql` | Dynamic `BULK INSERT` loader procedure, typed load in a transaction, data-quality checks |
| `03_kpi_views.sql` | One definition per KPI; agent-day scorecard with an **as-of join** to the alignment history; KPI-vs-target view using `CROSS APPLY (VALUES …)` to unpivot |
| `04_analysis_queries.sql` | 14 business questions: `LAG`, `RANK`, `PERCENT_RANK`, `NTILE`, running totals, 7-day moving averages, `PERCENTILE_CONT`, Pearson r in pure SQL |
| `05_usp_refresh_agent_daily_kpi.sql` | Incremental refresh procedure: `TRY/CATCH`, `XACT_ABORT`, `THROW`, ETL run log |
| `06_performance_tuning.sql` | Before/after pairs: non-sargable → sargable, covering and filtered indexes, columnstore, correlated subquery → set-based |

### 2. Excel: [`/excel`](excel)
`Contact_Centre_KPI_Report.xlsx`: a dashboard built on 1,200+ live formulas (`SUMIFS`, `RANK`, `INDEX`).
- Choose a month, a comparison month and a team leader from drop-downs, and everything recalculates: an 11-KPI scorecard with on/off-target status, a 6-month trend, 3 charts and a team-leader table.
- An agent scorecard with AHT rank and automatic coaching flags.
- Targets are editable on their own sheet.
- `PowerQuery_AgentDaily.m` loads the data from the CSV or straight from SQL Server.
- `RefreshAndExport.bas` refreshes every query and exports **one PDF per team leader** in a single click.

![Excel dashboard](images/excel_dashboard.png)

### 3. Power BI: [`/powerbi`](powerbi)
- `measures.dax`: 55+ measures in display folders. Includes target-driven conditional colours, `RANKX` agent ranking, pre/post initiative impact, and a time-comparison calculation group.
- `POWERBI_BUILD_GUIDE.md`: model, relationships, theme, a 6-page layout, row-level security by team leader, and a performance-tuning checklist (target: every visual under 1.5 s).

### 4. Statistics: [`/analysis`](analysis)
`stats_analysis.py` runs:
- a Welch t-test on AHT
- a two-proportion z-test on transfer rate
- a chi-square test of tenure × resolution
- a multiple OLS regression of handle time on concurrency, tenure, issue type and the initiative

---

## How to run it

1. **Data:** already in `/data`. To regenerate: `python generator/generate_data.py` (needs pandas and numpy).
2. **SQL Server (2017+):** run `sql/01` → `02` (set the `@folder` path first) → `03` → `05` → `06`. Then use `04` for analysis.
3. **Excel:** open `excel/Contact_Centre_KPI_Report.xlsx` and change the yellow cells. For automation, import the `.bas` file and save as `.xlsm`.
4. **Power BI:** follow `powerbi/POWERBI_BUILD_GUIDE.md`.
5. **Statistics:** `python analysis/stats_analysis.py` (needs pandas, numpy and scipy).

## Repository structure
```
contact-centre-analytics/
├── data/          12 CSVs + security table + derived agent-day KPI, DATA_DICTIONARY.md
├── sql/           01–06 T-SQL scripts
├── excel/         KPI report .xlsx, VBA module, Power Query script
├── powerbi/       measures.dax, POWERBI_BUILD_GUIDE.md
├── analysis/      stats_analysis.py, statistical_findings.md
├── generator/     generate_data.py, build_excel.py
└── images/        cover and dashboard screenshots
```

---

**Author:** Nabajyoti Nath, Data & BI Engineer · [Portfolio](https://nabajyotinath9.github.io) · [LinkedIn](https://www.linkedin.com/in/nabajyoti-nath-p)
