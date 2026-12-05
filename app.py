"""
Grocery Order Fulfilment — Financial Planning App
=================================================
Dynamic cost / P&L planner mirroring the Excel model.
Run locally:  streamlit run app.py
Deploy:       push this folder to GitHub, import in Streamlit Community Cloud.
"""

import io
import os

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(page_title="Fulfilment Financial Planner", page_icon="🛒", layout="wide")

XLSX_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                         "grocery_fulfilment_financials.xlsx")

# ---------------------------------------------------------------- params ----
DEFAULTS = dict(
    orders=400, aov=75.0, growth=0.05, months=12,
    labour=3.50, packaging=1.25, delivery=7.00,
    payproc=0.029, cogs=0.75, wastage=0.03,
    rent=2500, equip=400, salaries=6000, software=300,
    insurance=250, marketing=500, utilities=300,
    contingency=0.10, corp_pct=0.05, interest=200.0,
)


def load_params_from_excel(path=XLSX_PATH):
    """Read the yellow input cells (cached values) from the Excel workbook."""
    try:
        import openpyxl
        wb = openpyxl.load_workbook(path, data_only=True)
        ws = wb["Inputs"]
        g = lambda r: ws.cell(row=r, column=2).value
        return dict(
            orders=g(5), aov=g(6), growth=g(7), months=int(g(8)),
            labour=g(11), packaging=g(12), delivery=g(13),
            payproc=g(14), cogs=g(15), wastage=g(16),
            rent=g(19), equip=g(20), salaries=g(21), software=g(22),
            insurance=g(23), marketing=g(24), utilities=g(25),
            contingency=g(26), corp_pct=g(29), interest=g(30),
        )
    except Exception:
        return None


def compute(p):
    """Return (monthly DataFrame, summary dict)."""
    var_fixed = p["labour"] + p["packaging"] + p["delivery"]
    var_pct = p["payproc"] + p["cogs"] + p["wastage"]
    var_per_order = var_fixed + var_pct * p["aov"]
    fixed_items = sum(p[k] for k in
                      ("rent", "equip", "salaries", "software",
                       "insurance", "marketing", "utilities"))
    fixed_total = fixed_items * (1 + p["contingency"])
    contribution = p["aov"] * (1 - p["corp_pct"]) - var_per_order

    rows = []
    cum = 0.0
    for m in range(1, int(p["months"]) + 1):
        orders = p["orders"] * (1 + p["growth"]) ** (m - 1)
        revenue = orders * p["aov"]
        cogs_ = revenue * p["cogs"]
        picking = orders * p["labour"]
        pack = orders * p["packaging"]
        deliv = orders * p["delivery"]
        pay = revenue * p["payproc"]
        waste = revenue * p["wastage"]
        var_cost = cogs_ + picking + pack + deliv + pay + waste
        gross = revenue - var_cost
        corp = revenue * p["corp_pct"]
        interest = p["interest"]
        net = gross - fixed_total - corp - interest
        cum += net
        rows.append(dict(
            month=m, orders=orders, aov=p["aov"], revenue=revenue,
            cogs=cogs_, picking=picking, packaging=pack, delivery=deliv,
            payproc=pay, wastage=waste, var_cost=var_cost, gross=gross,
            fixed=fixed_total, corp=corp, interest=interest,
            total_cost=var_cost + fixed_total + corp + interest,
            net=net, cum=cum,
            cost_per_order=(var_cost + fixed_total + corp + interest) / orders,
        ))
    df = pd.DataFrame(rows)
    df["net_margin"] = df["net"] / df["revenue"]
    summary = dict(
        var_per_order=var_per_order, var_pct=var_pct, fixed_total=fixed_total,
        contribution=contribution,
        breakeven=(fixed_total + p["interest"]) / contribution if contribution > 0 else np.inf,
        monthly_net=df["net"].iloc[0], annual_net=df["net"].sum(),
        cost_per_order=df["cost_per_order"].iloc[0],
        total_cost=df["total_cost"].iloc[0], revenue=df["revenue"].iloc[0],
    )
    return df, summary


# ------------------------------------------------------------ sidebar UI ----
st.sidebar.title("⚙️ Model Inputs")

params = DEFAULTS.copy()
excel_params = load_params_from_excel()
if excel_params and st.sidebar.button("📥 Load inputs from Excel workbook"):
    params = excel_params
    st.sidebar.success("Loaded from Excel — adjust below if needed.")
    st.rerun()

with st.sidebar.expander("Order assumptions", expanded=True):
    params["orders"] = st.number_input("Orders / month", 1, 100000, int(params["orders"]))
    params["aov"] = st.number_input("Avg order value (CAD)", 1.0, 1000.0, float(params["aov"]), 5.0)
    params["growth"] = st.slider("Monthly growth", 0.0, 0.30, float(params["growth"]), 0.01, format="%.0f%%")
    params["months"] = st.number_input("Forecast months", 1, 36, int(params["months"]))

with st.sidebar.expander("Variable costs", expanded=True):
    st.caption("Per order")
    params["labour"] = st.number_input("Picking & packing labour ($)", 0.0, 50.0, float(params["labour"]), 0.25)
    params["packaging"] = st.number_input("Packaging ($)", 0.0, 50.0, float(params["packaging"]), 0.25)
    params["delivery"] = st.number_input("Delivery per drop ($)", 0.0, 100.0, float(params["delivery"]), 0.5)
    st.caption("% of order value")
    params["payproc"] = st.number_input("Payment processing (%)", 0.0, 20.0, float(params["payproc"] * 100), 0.1) / 100
    params["cogs"] = st.number_input("Procurement / COGS (%)", 0.0, 100.0, float(params["cogs"] * 100), 1.0) / 100
    params["wastage"] = st.number_input("Refunds / wastage (%)", 0.0, 50.0, float(params["wastage"] * 100), 0.5) / 100

with st.sidebar.expander("Fixed costs (monthly CAD)", expanded=False):
    for key, label in [("rent", "Rent"), ("equip", "Equipment"), ("salaries", "Salaries"),
                       ("software", "Software"), ("insurance", "Insurance"),
                       ("marketing", "Marketing"), ("utilities", "Utilities")]:
        params[key] = st.number_input(label, 0.0, 500000.0, float(params[key]), 50.0)
    params["contingency"] = st.number_input("Contingency (%)", 0.0, 100.0, float(params["contingency"] * 100), 1.0) / 100

with st.sidebar.expander("Overheads", expanded=False):
    params["corp_pct"] = st.number_input("Corporate overhead (% of revenue)", 0.0, 50.0, float(params["corp_pct"] * 100), 0.5) / 100
    params["interest"] = st.number_input("Interest / loan ($ / month)", 0.0, 100000.0, float(params["interest"]), 25.0)

st.sidebar.caption("All figures pre-tax (CAD). GST/HST is a pass-through.")

# ---------------------------------------------------------------- compute ----
df, s = compute(params)

# ---------------------------------------------------------------- header ----
st.title("🛒 Grocery Fulfilment — Financial Planner")
st.caption("Dynamic planner · all figures CAD, pre-tax · mirrors the Excel model")

# ---------------------------------------------------------------- KPIs ------
c1, c2, c3, c4, c5 = st.columns(5)
c1.metric("Month-1 Revenue", f"${s['revenue']:,.0f}")
c2.metric("Total Fulfilment Cost", f"${s['total_cost']:,.0f}")
c3.metric("Net Profit (Month 1)", f"${s['monthly_net']:,.0f}",
          delta="profit" if s["monthly_net"] >= 0 else "loss")
c4.metric("Break-even orders/mo", f"{s['breakeven']:,.0f}" if np.isfinite(s["breakeven"]) else "∞")
c5.metric("Cost per order", f"${s['cost_per_order']:.2f}")

# ---------------------------------------------------------------- tabs ------
tab1, tab2, tab3, tab4 = st.tabs(["Forecast", "Cost Breakdown", "Sensitivity", "P&L Table"])

with tab1:
    fig = go.Figure()
    fig.add_bar(x=df["month"], y=df["revenue"], name="Revenue", marker_color="#4C9BE8")
    fig.add_bar(x=df["month"], y=df["total_cost"], name="Total cost", marker_color="#E8834C")
    fig.add_scatter(x=df["month"], y=df["net"], name="Net profit", mode="lines+markers",
                    line=dict(color="#2E9E5B", width=3))
    fig.add_hline(y=0, line_dash="dash", line_color="grey")
    fig.update_layout(barmode="group", height=420, xaxis_title="Month",
                      yaxis_title="CAD", legend=dict(orientation="h", y=1.1),
                      title="Revenue vs Fulfilment Cost vs Net Profit")
    st.plotly_chart(fig, width="stretch")

    fig2 = go.Figure()
    fig2.add_scatter(x=df["month"], y=df["cost_per_order"], name="Cost / order",
                     mode="lines+markers", line=dict(color="#7A5195"))
    fig2.add_hline(y=params["aov"], line_dash="dash", line_color="#2E9E5B",
                   annotation_text="Avg order value")
    fig2.update_layout(height=320, xaxis_title="Month", yaxis_title="CAD / order",
                       title="Fully-loaded cost per order vs basket size")
    st.plotly_chart(fig2, width="stretch")

with tab2:
    m = st.slider("Month to break down", 1, int(params["months"]), 1)
    row = df.iloc[m - 1]
    comp = {
        "Procurement / COGS": row["cogs"], "Picking & packing": row["picking"],
        "Packaging": row["packaging"], "Delivery": row["delivery"],
        "Payment processing": row["payproc"], "Refunds / wastage": row["wastage"],
        "Fixed costs": row["fixed"], "Overheads": row["corp"] + row["interest"],
    }
    c1, c2 = st.columns(2)
    with c1:
        fig3 = px.pie(names=list(comp), values=list(comp.values()), hole=0.45,
                      title=f"Cost mix — Month {m}")
        fig3.update_layout(height=400)
        st.plotly_chart(fig3, width="stretch")
    with c2:
        fig4 = px.bar(x=list(comp.values()), y=list(comp.keys()), orientation="h",
                      text=[f"${v:,.0f}" for v in comp.values()],
                      color=list(comp.values()), color_continuous_scale="Blues",
                      title=f"Cost breakdown — Month {m}")
        fig4.update_layout(height=400, showlegend=False, xaxis_title="CAD")
        st.plotly_chart(fig4, width="stretch")

with tab3:
    st.caption("Monthly net profit across order volumes and basket sizes (current cost assumptions)")
    vols = np.arange(50, max(params["orders"] * 2, 600) + 50, 50)
    aovs = np.array([50, 75, 100, 150, 200], dtype=float)
    grid = np.zeros((len(vols), len(aovs)))
    for i, v in enumerate(vols):
        for j, a in enumerate(aovs):
            q = params.copy(); q["orders"] = v; q["aov"] = a
            _, sq = compute(q)
            grid[i, j] = sq["monthly_net"]
    fig5 = px.imshow(grid, x=[f"${a:.0f}" for a in aovs], y=vols.astype(str),
                     color_continuous_scale="RdYlGn", aspect="auto",
                     labels=dict(x="Avg order value", y="Orders / month", color="Net profit"))
    fig5.update_layout(height=420, title="Monthly net profit heatmap")
    st.plotly_chart(fig5, width="stretch")

with tab4:
    show = df[["month", "orders", "revenue", "var_cost", "fixed", "corp",
               "interest", "total_cost", "net", "cum", "net_margin",
               "cost_per_order"]].copy()
    show.columns = ["Month", "Orders", "Revenue", "Variable cost", "Fixed",
                    "Overhead (corp)", "Interest", "Total cost", "Net profit",
                    "Cumulative", "Net margin", "Cost/order"]
    for c in ["Revenue", "Variable cost", "Fixed", "Overhead (corp)", "Interest",
              "Total cost", "Net profit", "Cumulative"]:
        show[c] = show[c].map(lambda v: f"${v:,.0f}")
    show["Net margin"] = show["Net margin"].map(lambda v: f"{v:.1%}")
    show["Cost/order"] = show["Cost/order"].map(lambda v: f"${v:.2f}")
    show["Orders"] = show["Orders"].map(lambda v: f"{v:,.0f}")
    st.dataframe(show, width="stretch", hide_index=True)

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Forecast")
        pd.DataFrame([{"Metric": k, "Value": v} for k, v in s.items()]).to_excel(
            writer, index=False, sheet_name="Summary")
    st.download_button("⬇️ Download forecast as Excel", buf.getvalue(),
                       "fulfilment_forecast.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ---------------------------------------------------------------- footer ----
st.divider()
st.caption("Pre-tax figures in CAD. GST/HST (5% GST or 13–15% HST by province) is collected at checkout and remitted — not included in margins.")
