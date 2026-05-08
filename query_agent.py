"""
╔══════════════════════════════════════════════════════════════════╗
║       NexGen Sales Analyst  —  Multi-Chart Edition              ║
║  Excel → n8n → Azure OpenAI → Plotly Dashboard                  ║
╚══════════════════════════════════════════════════════════════════╝
"""

import os, sys, webbrowser, tempfile
from datetime import datetime
from math import ceil

import pandas as pd
import requests
import plotly.graph_objects as go
from plotly.subplots import make_subplots

# ── Config ────────────────────────────────────────────────────────────────────
N8N_WEBHOOK_URL = "http://localhost:5678/webhook/excel-agent"
EXCEL_FILE      = "NexGen_Sales_2024.xlsx"
DEFAULT_SHEET   = "Sales_Data"
REQUEST_TIMEOUT = 60

COLORS = [
    "#1F4E79","#ED7D31","#70AD47","#FFC000",
    "#5BA3D9","#FF6B6B","#A9D18E","#9DC3E6",
    "#7030A0","#00B0F0","#FF0000","#92D050",
]

# ── Excel loader ──────────────────────────────────────────────────────────────
def load_excel(filepath, sheet):
    if not os.path.exists(filepath):
        alt = os.path.join(os.path.dirname(os.path.abspath(__file__)), filepath)
        filepath = alt if os.path.exists(alt) else sys.exit(f"[ERROR] {filepath} not found.")
    df = pd.read_excel(filepath, sheet_name=sheet)
    df = df.where(pd.notnull(df), None)
    print(f"  ✓ Loaded '{sheet}' — {len(df)} rows × {len(df.columns)} columns")
    return df, list(df.columns)

# ── n8n caller ────────────────────────────────────────────────────────────────
def query_n8n(query, df, columns, sheet):
    payload = {
        "query":      query,
        "sheet":      sheet,
        "columns":    columns,
        "excel_data": df.to_dict(orient="records"),
    }
    try:
        resp = requests.post(N8N_WEBHOOK_URL, json=payload, timeout=REQUEST_TIMEOUT)
        resp.raise_for_status()
    except requests.exceptions.ConnectionError:
        sys.exit("[ERROR] Cannot reach n8n.\n  → Is n8n running?  → Is workflow Published?")
    except requests.exceptions.Timeout:
        sys.exit("[ERROR] Request timed out. Try again.")
    except requests.exceptions.HTTPError as e:
        sys.exit(f"[ERROR] n8n HTTP {resp.status_code}: {e}")
    try:
        return resp.json()
    except Exception:
        sys.exit(f"[ERROR] Non-JSON from n8n:\n{resp.text[:400]}")

# ── Add traces for one chart into a subplot cell ──────────────────────────────
def build_trace(fig, chart, row, col):
    ctype   = chart.get("chart_type", "bar").lower()
    labels  = chart.get("labels", [])
    datasets = chart.get("datasets", [])

    for i, ds in enumerate(datasets):
        color  = COLORS[i % len(COLORS)]
        values = [float(v or 0) for v in ds.get("values", [])]
        name   = ds.get("name", f"Series {i+1}")

        if ctype == "bar":
            fig.add_trace(go.Bar(
                name=name, x=labels, y=values,
                marker_color=color,
                text=[f"{v:,.0f}" for v in values],
                textposition="outside",
            ), row=row, col=col)

        elif ctype == "line":
            fig.add_trace(go.Scatter(
                name=name, x=labels, y=values,
                mode="lines+markers",
                line=dict(color=color, width=2),
                marker=dict(size=6),
            ), row=row, col=col)

        elif ctype == "pie":
            fig.add_trace(go.Pie(
                labels=labels, values=values,
                marker_colors=COLORS[:len(labels)],
                textinfo="label+percent",
                name=name,
                showlegend=True,
            ), row=row, col=col)

        elif ctype == "scatter":
            fig.add_trace(go.Scatter(
                name=name, x=labels, y=values,
                mode="markers",
                marker=dict(color=color, size=8),
            ), row=row, col=col)

# ── Main dashboard renderer ───────────────────────────────────────────────────
def render_dashboard(result):
    charts          = result.get("charts", [])
    dashboard_title = result.get("dashboard_title", "NexGen Sales Dashboard")

    if not charts:
        print("  [WARN] No charts in response.")
        return

    n = len(charts)
    print(f"  ✓ Rendering {n} chart{'s' if n > 1 else ''}")

    # Grid dimensions
    if n == 1:
        ncols, nrows = 1, 1
    elif n == 2:
        ncols, nrows = 2, 1
    elif n <= 4:
        ncols, nrows = 2, 2
    elif n <= 6:
        ncols, nrows = 3, 2
    else:
        ncols = 2
        nrows = ceil(n / ncols)

    # specs matrix — pie needs "domain", everything else "xy"
    specs = []
    for r in range(nrows):
        row_specs = []
        for c in range(ncols):
            idx = r * ncols + c
            is_pie = idx < n and charts[idx].get("chart_type","bar").lower() == "pie"
            row_specs.append({"type": "domain" if is_pie else "xy"})
        specs.append(row_specs)

    # Subplot titles (padded to fill grid)
    titles = [c.get("title", f"Chart {i+1}") for i, c in enumerate(charts)]
    while len(titles) < nrows * ncols:
        titles.append("")

    fig = make_subplots(
        rows=nrows, cols=ncols,
        subplot_titles=titles,
        specs=specs,
        vertical_spacing=0.14,
        horizontal_spacing=0.08,
    )

    # Populate each cell
    for idx, chart in enumerate(charts):
        r = idx // ncols + 1
        c = idx %  ncols + 1
        build_trace(fig, chart, r, c)

        # Axis labels for non-pie charts
        if chart.get("chart_type", "bar").lower() != "pie":
            xkey = "xaxis" if idx == 0 else f"xaxis{idx+1}"
            ykey = "yaxis" if idx == 0 else f"yaxis{idx+1}"
            fig.update_layout(**{
                xkey: dict(title=chart.get("x_label",""), tickangle=-30, gridcolor="#EEE"),
                ykey: dict(title=chart.get("y_label",""), gridcolor="#EEE"),
            })

    # Global layout
    fig.update_layout(
        title=dict(
            text=f"<b>{dashboard_title}</b>",
            font=dict(size=22, color="#1F4E79"), x=0.5,
        ),
        height=400 * nrows + 140,
        plot_bgcolor="white",
        paper_bgcolor="#F8FAFC",
        barmode="group",
        legend=dict(
            orientation="h", yanchor="bottom", y=-0.06,
            bgcolor="rgba(255,255,255,0.9)",
            bordercolor="#CCC", borderwidth=1,
        ),
        font=dict(family="Arial", size=11),
        margin=dict(t=110, b=100, l=60, r=40),
    )

    # Save & open
    ts   = datetime.now().strftime("%H%M%S")
    safe = "".join(c if c.isalnum() else "_" for c in dashboard_title[:40])
    path = os.path.join(tempfile.gettempdir(), f"nexgen_{safe}_{ts}.html")
    fig.write_html(path, include_plotlyjs="cdn")
    webbrowser.open(f"file://{path}")
    print(f"  ✓ Dashboard → {path}")

    # Print insights
    print("\n  ── Insights ──────────────────────────────────────────")
    for i, c in enumerate(charts, 1):
        ins = c.get("insight", "")
        if ins:
            print(f"  {i}. {c.get('title','')}: {ins}")

# ── Sheet picker ──────────────────────────────────────────────────────────────
def pick_sheet(excel_file):
    sheets = pd.ExcelFile(excel_file).sheet_names
    print("\n  Available sheets:")
    for i, s in enumerate(sheets, 1):
        print(f"    [{i}] {s}")
    choice = input("  Select sheet number (default=1): ").strip()
    return sheets[int(choice)-1] if choice.isdigit() and 1 <= int(choice) <= len(sheets) else DEFAULT_SHEET

# ── REPL ──────────────────────────────────────────────────────────────────────
def main():
    print("=" * 65)
    print("  NexGen Sales Analyst  |  Multi-Chart Dashboard Edition")
    print("  Powered by n8n + Azure OpenAI + Plotly")
    print("=" * 65)

    excel_path = EXCEL_FILE
    if not os.path.exists(excel_path):
        excel_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), EXCEL_FILE)

    sheet       = pick_sheet(excel_path)
    df, columns = load_excel(excel_path, sheet)

    print(f"\n  Columns: {', '.join(columns)}")
    print("\n  Sample queries (try these):")
    print("    • Show monthly revenue trend as a line chart")
    print("    • Compare revenue by region as a bar chart")
    print("    • Show all 4 products separately with revenue and profit by region")
    print("    • Compare quarterly revenue vs target for each region")
    print("    • Dashboard: satisfaction, returns and achievement% by region")
    print("\n  Type 'exit' to quit  |  'sheet' to switch sheet\n")

    while True:
        try:
            query = input("  Your query ▶ ").strip()
        except (KeyboardInterrupt, EOFError):
            print("\n  Goodbye!"); break

        if not query:               continue
        if query.lower() == "exit": print("  Goodbye!"); break
        if query.lower() == "sheet":
            sheet       = pick_sheet(excel_path)
            df, columns = load_excel(excel_path, sheet)
            continue

        print(f"\n  Querying n8n agent... ", end="", flush=True)
        result = query_n8n(query, df, columns, sheet)

        if result.get("status") == "error":
            print(f"\n  [ERROR] {result.get('message','Unknown error')}")
            continue

        # Backward-compat: old single-chart format wraps into new format
        if "chart" in result and "charts" not in result:
            result = {
                "multi_chart":     False,
                "dashboard_title": result["chart"].get("title", "Chart"),
                "charts":          [result["chart"]],
            }

        tokens = result.get("tokens_used", {})
        print("done ✓")
        if tokens.get("total"):
            print(f"  Tokens used: {tokens['total']}")

        render_dashboard(result)
        print()

if __name__ == "__main__":
    main()