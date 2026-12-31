"""Stock aging report using FIFO."""
from datetime import date

import pandas as pd
import streamlit as st

BUCKETS = ["0-30 days", "31-60 days", "61-90 days", "91-180 days", "181+ days"]


def bucket_of(days):
    # Aaj aaya hua maal (0 din) bhi pehle bucket mein
    for limit, name in zip((30, 60, 90, 180), BUCKETS):
        if days <= limit:
            return name
    return BUCKETS[-1]


def aging_layers(lots, receipts, today=None):
    """Har lot ki bachi hui quantity ko newest receipts se match karta hai (FIFO)."""
    today = today or date.today()
    by_lot = {}
    for r in receipts.itertuples(index=False):          # newest pehle
        by_lot.setdefault(int(r.lot_id), []).append((str(r.tx_date)[:10], float(r.quantity)))

    rows = []
    for lot in lots[lots["qty"] > 0].to_dict("records"):
        left = float(lot["qty"])
        for day, qty in by_lot.get(int(lot["lot_id"]), []):
            take = min(left, qty)
            if take <= 0:
                break
            left -= take
            received = date.fromisoformat(day)
            age = max((today - received).days, 0)
            rows.append({
                "Product": lot["product"], "SKU": str(lot["sku"]), "Type": lot["type"],
                "Warehouse": lot["warehouse"], "Variant": str(lot["variant"]), "Lot": str(lot["lot"]),
                "Received Date": received.strftime("%d-%b-%Y"), "Days": age,
                "Aging": bucket_of(age), "Quantity": take, "Unit": lot["unit"],
                "Value (PKR)": round(take * float(lot["unit_cost"])),
            })
    cols = ["Product", "SKU", "Type", "Warehouse", "Variant", "Lot", "Received Date",
            "Days", "Aging", "Quantity", "Unit", "Value (PKR)"]
    return pd.DataFrame(rows, columns=cols)


def render(role, lot_stock, cquery, report_downloads):
    st.subheader("⏳ Stock Aging")
    st.caption("Receipt dates, inventory age and remaining quantities by lot.")

    lots = lot_stock(None)                               # warehouse user ko sirf apna warehouse
    receipts = cquery("SELECT lot_id, tx_date, quantity FROM stock_transactions "
                      "WHERE tx_type='IN' AND lot_id IS NOT NULL ORDER BY tx_date DESC, id DESC")
    df = aging_layers(lots, receipts)
    if df.empty:
        st.info("No stock available. Record a receipt to view inventory aging.")
        return

    with st.container(border=True):
        c = st.columns(4)
        f_age = c[0].selectbox("Aging", ["All"] + BUCKETS, key="ag_bucket")
        if role == "Admin":
            f_wh = c[1].selectbox("Warehouse", ["All"] + sorted(df["Warehouse"].unique()), key="ag_wh")
        else:
            f_wh = "All"
            c[1].text_input("Warehouse", df["Warehouse"].iloc[0], disabled=True, key="ag_wh_locked")
        f_type = c[2].selectbox("Product Type", ["All"] + sorted(df["Type"].unique()), key="ag_type")
        search = c[3].text_input("Search", placeholder="Product, SKU, variant, lot", key="ag_search")

    if f_wh != "All":
        df = df[df["Warehouse"] == f_wh]
    if f_type != "All":
        df = df[df["Type"] == f_type]
    if search.strip():
        hay = df["Product"] + " " + df["SKU"] + " " + df["Variant"] + " " + df["Lot"]
        df = df[hay.str.contains(search.strip(), case=False, regex=False)]

    # Summary bucket filter se pehle, taake paanchon buckets ka total dikhe
    for col, name in zip(st.columns(5), BUCKETS):
        part = df[df["Aging"] == name]
        col.metric(name, f"{part['Quantity'].sum():,.0f}")
        col.caption(f"PKR {part['Value (PKR)'].sum():,.0f}")

    if f_age != "All":
        df = df[df["Aging"] == f_age]
    if df.empty:
        st.info("No stock matches these filters.")
        return

    detail_tab, summary_tab = st.tabs(["Detail (date-wise)", "Product-wise summary"])
    with detail_tab:
        detail = df.sort_values("Days", ascending=False)
        st.dataframe(detail, hide_index=True, use_container_width=True,
                     column_config={"Quantity": st.column_config.NumberColumn(format="%.2f")})
        report_downloads(detail, "stock_aging_detail", "ag_detail")
    with summary_tab:
        index = ["Product", "SKU", "Unit"]
        summary = df.groupby(index, sort=True).size().to_frame().drop(columns=0)
        for bucket in BUCKETS:
            part = df[df["Aging"] == bucket].groupby(index)[["Quantity", "Value (PKR)"]].sum()
            for metric in ["Quantity", "Value (PKR)"]:
                summary[f"{bucket} | {metric}"] = part[metric].reindex(summary.index, fill_value=0)
        totals = df.groupby(index)[["Quantity", "Value (PKR)"]].sum()
        summary["Total Quantity"] = totals["Quantity"]
        summary["Total Value (PKR)"] = totals["Value (PKR)"]
        summary = summary.reset_index()
        st.dataframe(summary, hide_index=True, use_container_width=True)
        report_downloads(summary, "stock_aging_summary", "ag_summary")
