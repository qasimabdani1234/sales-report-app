import re
import datetime
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import streamlit as st
from groq import Groq
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import cm
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from reportlab.platypus import (SimpleDocTemplate, Paragraph, Spacer, Table,
                                TableStyle, Image, PageBreak)
import os

# Page Configuration
st.set_page_config(page_title="AI Sales Report Generator", page_icon="📈", layout="centered")

NAVY, TEAL, LIGHT = colors.HexColor("#1F3A5F"), colors.HexColor("#2A9D8F"), colors.HexColor("#F1F5F9")

# Streamlit Title & UI
st.title("📈 Live AI Sales Report Generator")
st.write("Apni Excel ya CSV file upload karein aur professional PDF & Excel report download karein.")

GROQ_KEY = os.environ.get("GROQ_API_KEY", "")
if not GROQ_KEY:
    GROQ_KEY = ""

lang_choice = st.radio("Report ki zubaan select karein:", ("Roman Urdu", "English"))
LANG = "English" if lang_choice == "English" else "Roman Urdu (Urdu written in English letters)"

uploaded_file = st.file_uploader("Apni Excel/CSV file select karo:", type=["xlsx", "xls", "csv"])

if uploaded_file is not None:
    try:
        if uploaded_file.name.lower().endswith(("xlsx", "xls")):
            df = pd.read_excel(uploaded_file)
        else:
            df = pd.read_csv(uploaded_file)
        
        st.success(f"File upload ho gayi: {uploaded_file.name} ({len(df)} rows)")

        def find_col(options):
            for c in df.columns:
                if str(c).strip().lower() in options:
                    return c
            return None

        c_date = find_col(["date", "tarikh", "تاریخ"])
        c_prod = find_col(["product", "item", "item name", "product name", "maal"])
        c_qty  = find_col(["quantity", "qty", "qty.", "miqdar"])
        c_pri  = find_col(["price", "rate", "unit price", "qeemat"])
        c_cust = find_col(["customer", "client", "party", "customer name", "name"])
        c_amt  = find_col(["amount", "total", "sale", "total amount"])

        if c_date is None or c_prod is None or (c_amt is None and (c_qty is None or c_pri is None)):
            st.error(f"Zaroori columns nahi mile! Columns list: {list(df.columns)}")
            st.stop()

        df = df.rename(columns={c_date: "Date", c_prod: "Product"})
        df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
        df["Quantity"] = pd.to_numeric(df[c_qty], errors="coerce").fillna(1) if c_qty else 1
        df["Customer"] = df[c_cust].fillna("Unknown") if c_cust else "Unknown"
        if c_amt:
            df["Amount"] = pd.to_numeric(df[c_amt], errors="coerce")
        else:
            df["Amount"] = df["Quantity"] * pd.to_numeric(df[c_pri], errors="coerce")
        df = df.dropna(subset=["Date", "Product", "Amount"]).copy()
        df["Month"] = df["Date"].dt.to_period("M").astype(str)
        df["Weekday"] = df["Date"].dt.day_name()

        by_prod = (df.groupby("Product")
                    .agg(Qty=("Quantity", "sum"), Orders=("Amount", "count"), Revenue=("Amount", "sum"))
                    .sort_values("Revenue", ascending=False))
        by_prod["Share_%"] = (by_prod["Revenue"] / by_prod["Revenue"].sum() * 100).round(1)
        monthly  = df.groupby("Month")["Amount"].sum()
        weekday  = df.groupby("Weekday")["Amount"].sum().reindex(
            ["Monday","Tuesday","Wednesday","Thursday","Friday","Saturday","Sunday"]).dropna()
        customer = df.groupby("Customer")["Amount"].sum().sort_values(ascending=False)

        total_sale = df["Amount"].sum()
        avg_order  = df["Amount"].mean()
        best_rev, best_qty = by_prod.index[0], by_prod["Qty"].idxmax()
        worst = by_prod.index[-1]
        best_m, worst_m = monthly.idxmax(), monthly.idxmin()
        best_day = weekday.idxmax()
        top5_share = customer.head(5).sum() / customer.sum() * 100
        period = f"{df["Date"].min():%d %b %Y} to {df["Date"].max():%d %b %Y}"

        def save_chart(fig, fname):
            fig.tight_layout()
            fig.savefig(fname, dpi=160)
            plt.close(fig)
            return fname

        def new_fig(title):
            fig, ax = plt.subplots(figsize=(10, 4.6))
            ax.set_title(title, fontsize=13, fontweight="bold", color="#1F3A5F", loc="left")
            for s in ("top", "right"): ax.spines[s].set_visible(False)
            return fig, ax

        fig, ax = new_fig("Product ke hisaab se Sale (Rs)")
        ax.bar(by_prod.index, by_prod["Revenue"], color="#2A9D8F")
        plt.xticks(rotation=30, ha="right")
        ch1 = save_chart(fig, "c1.png")

        fig, ax = new_fig("Mahine ke hisaab se Sale (Rs)")
        ax.plot(monthly.index, monthly.values, marker="o", color="#1F3A5F", linewidth=2)
        ax.fill_between(monthly.index, monthly.values, alpha=0.12, color="#1F3A5F")
        plt.xticks(rotation=45, ha="right")
        ch2 = save_chart(fig, "c2.png")

        fig, ax = new_fig("Top 10 Customers (Rs)")
        top10 = customer.head(10)[::-1]
        ax.barh(top10.index, top10.values, color="#E9A23B")
        ch3 = save_chart(fig, "c3.png")

        fig, ax = new_fig("Din ke hisaab se Sale (Rs)")
        ax.bar(weekday.index, weekday.values, color="#6C8EBF")
        plt.xticks(rotation=20)
        ch4 = save_chart(fig, "c4.png")

        facts = f"""PERIOD: {period}
TOTAL SALE: Rs {total_sale:,.0f} | ENTRIES: {len(df)} | AVG ORDER VALUE: Rs {avg_order:,.0f}
BEST SELLER (revenue): {best_rev} | MOST QUANTITY: {best_qty} | WEAKEST: {worst}
BEST MONTH: {best_m} | WEAKEST MONTH: {worst_m} | BEST WEEKDAY: {best_day}
TOP 5 CUSTOMERS SHARE: {top5_share:.0f}% of sale

PRODUCTS (Qty, Orders, Revenue, Share_%):
{by_prod.to_string()}

MONTHLY SALE:
{monthly.round(0).to_string()}

WEEKDAY SALE:
{weekday.round(0).to_string()}

TOP 10 CUSTOMERS:
{customer.head(10).round(0).to_string()}"""

        system_msg = (f"You are a senior retail sales analyst. Write the report in {LANG}. "
                      "Use ONLY the numbers given in the data, never invent numbers. Be specific and practical "
                      "for a small shop owner. Use this exact structure with '## ' headings: "
                      "## Executive Summary, ## Best Seller Analysis, ## Kamzor Products, ## Monthly Trend, "
                      "## Customers, ## Sale Barhane ka Action Plan (5 numbered, concrete steps). "
                      "Keep it under 600 words. Use '- ' for bullet points.")

        ai_report = ""
        st.write("AI Report generate ho rahi hai...")
        try:
            client = Groq(api_key=GROQ_KEY)
            models = [m.id for m in client.models.list().data]
            skip = ("whisper", "guard", "tts", "orpheus", "playai", "embed")
            chat_models = [i for i in models if not any(s in i.lower() for s in skip)]
            prefs = ["llama-3.3", "llama-3.1", "qwen", "llama"]
            ordered = sorted(chat_models, key=lambda i: next((k for k, p in enumerate(prefs) if p in i.lower()), 99))

            resp = client.chat.completions.create(
                model=ordered[0],
                temperature=0.4,
                max_tokens=1800,
                messages=[{"role": "system", "content": system_msg}, {"role": "user", "content": "Is data ki report likho:\n\n" + facts}]
            )
            ai_report = resp.choices[0].message.content
        except Exception as e:
            ai_report = f"""## Executive Summary
- Total sale Rs {total_sale:,.0f}, {len(df)} entries ({period}).
- Best seller: {best_rev}. Sabse zyada quantity: {best_qty}. Sabse kamzor: {worst}.
- Best mahina: {best_m}, kamzor mahina: {worst_m}. Best din: {best_day}.
- Top 5 customers sale ka {top5_share:.0f}% dete hain."""

        st.markdown(ai_report)

        ss = getSampleStyleSheet()
        H1   = ParagraphStyle("H1", parent=ss["Heading2"], textColor=NAVY, fontSize=14, spaceBefore=12, spaceAfter=5)
        BODY = ParagraphStyle("B", parent=ss["BodyText"], fontSize=10, leading=14.5, spaceAfter=4)
        BUL  = ParagraphStyle("BL", parent=BODY, leftIndent=14, bulletIndent=3)

        def fmt(t):
            t = t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            return re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", t)

        def md_to_flow(md):
            out = []
            for line in md.splitlines():
                s = line.strip()
                if not s: continue
                if s.startswith("#"):
                    out.append(Paragraph(fmt(s.lstrip("# ").strip()), H1))
                elif s.startswith(("- ", "* ", "• ")):
                    out.append(Paragraph(fmt(s[2:]), BUL, bulletText="•"))
                elif re.match(r"^\d+[.)]\s", s):
                    n, rest = re.split(r"[.)]\s", s, 1)
                    out.append(Paragraph(fmt(rest), BUL, bulletText=n + "."))
                else:
                    out.append(Paragraph(fmt(s), BODY))
            return out

        def kpi_card(value, label):
            return [Paragraph(f"<font size=15 color='#1F3A5F'><b>{value}</b></font>",
                              ParagraphStyle("k", alignment=TA_CENTER, leading=20)),
                    Paragraph(f"<font size=8 color='#555555'>{label}</font>",
                              ParagraphStyle("kl", alignment=TA_CENTER))]

        def pretty_table(data, widths):
            t = Table(data, colWidths=widths, repeatRows=1)
            t.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), NAVY), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"), ("FONTSIZE", (0, 0), (-1, -1), 9),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, LIGHT]),
                ("ALIGN", (1, 0), (-1, -1), "RIGHT"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("TOPPADDING", (0, 0), (-1, -1), 5), ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                ("LINEBELOW", (0, 0), (-1, -1), 0.25, colors.HexColor("#D0D7DE"))]))
            return t

        def footer(canvas, doc):
            canvas.saveState(); canvas.setFont("Helvetica", 8); canvas.setFillColor(colors.grey)
            canvas.drawString(1.8 * cm, 1.1 * cm, "Sales Report | AI generated")
            canvas.drawRightString(A4[0] - 1.8 * cm, 1.1 * cm, f"Page {doc.page}")
            canvas.restoreState()

        def chart_img(path): return Image(path, width=17.2 * cm, height=17.2 * cm * 4.6 / 10)

        story = []
        title = Table([[Paragraph("<font size=22 color='white'><b>Yearly Sales Report</b></font><br/>" 
                                  f"<font size=10 color='#CFE3F5'>{period} | Generated {datetime.date.today():%d %b %Y}</font>",
                                  ParagraphStyle("t", leading=26))]], colWidths=[17.4 * cm])
        title.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), NAVY),
                                   ("LEFTPADDING", (0, 0), (-1, -1), 16), ("TOPPADDING", (0, 0), (-1, -1), 16),
                                   ("BOTTOMPADDING", (0, 0), (-1, -1), 16)]))
        story += [title, Spacer(1, 12)]

        cards = Table([[kpi_card(f"Rs {total_sale:,.0f}", "TOTAL SALE"), kpi_card(f"{len(df):,}", "ENTRIES"),
                        kpi_card(best_rev, "BEST SELLER"), kpi_card(f"Rs {avg_order:,.0f}", "AVG ORDER")]],
                      colWidths=[4.35 * cm] * 4)
        cards.setStyle(TableStyle([("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor("#D0D7DE")),
                                   ("INNERGRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#D0D7DE")),
                                   ("BACKGROUND", (0, 0), (-1, -1), LIGHT),
                                   ("TOPPADDING", (0, 0), (-1, -1), 10), ("BOTTOMPADDING", (0, 0), (-1, -1), 10)]))
        story += [cards, Spacer(1, 6)]
        story += md_to_flow(ai_report)

        story += [PageBreak(), Paragraph("Charts", H1), chart_img(ch1), Spacer(1, 8), chart_img(ch2)]
        story += [PageBreak(), chart_img(ch3), Spacer(1, 8), chart_img(ch4)]

        story += [PageBreak(), Paragraph("Product Details", H1)]
        rows = [["Product", "Qty", "Orders", "Revenue (Rs)", "Share %"]] + [
            [p, f"{r.Qty:,.0f}", f"{r.Orders:,}", f"{r.Revenue:,.0f}", f"{r._4}%"]
            for p, r in zip(by_prod.index, by_prod.itertuples())]
        story += [pretty_table(rows, [5.4 * cm, 2.4 * cm, 2.6 * cm, 4 * cm, 3 * cm]), Spacer(1, 14)]
        story += [Paragraph("Top 10 Customers", H1)]
        rows = [["Customer", "Sale (Rs)"]] + [[c, f"{v:,.0f}"] for c, v in customer.head(10).items()]
        story += [pretty_table(rows, [9 * cm, 4 * cm])]

        SimpleDocTemplate("Sales_Report.pdf", pagesize=A4, leftMargin=1.8 * cm, rightMargin=1.8 * cm,
                          topMargin=1.5 * cm, bottomMargin=1.8 * cm, title="Yearly Sales Report"
                          ).build(story, onFirstPage=footer, onLaterPages=footer)

        excel_path = "Sales_Report.xlsx"
        with pd.ExcelWriter(excel_path, engine="openpyxl") as w:
            pd.DataFrame({"AI Report": ai_report.splitlines()}).to_excel(w, sheet_name="Summary", index=False)
            by_prod.to_excel(w, sheet_name="Products")
            monthly.to_frame("Sales").to_excel(w, sheet_name="Monthly")
            customer.head(20).to_frame("Sales").to_excel(w, sheet_name="Top Customers")
            df.to_excel(w, sheet_name="Raw Data", index=False)
            for ws in w.book.worksheets:
                for col in ws.columns:
                    ws.column_dimensions[col[0].column_letter].width = min(
                        max(len(str(c.value)) if c.value is not None else 0 for c in col[:60]) + 3, 90)

        st.success("Reports tayar hain!")

        with open("Sales_Report.pdf", "rb") as f:
            st.download_button("📥 Download PDF Report", f, file_name="Sales_Report.pdf", mime="application/pdf")

        with open("Sales_Report.xlsx", "rb") as f:
            st.download_button("📥 Download Excel Report", f, file_name="Sales_Report.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    except Exception as e:
        st.error(f"Error: {e}")
