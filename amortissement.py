import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import LineChart, Reference
from openpyxl.utils import get_column_letter
import matplotlib.pyplot as plt
from matplotlib.backends.backend_pdf import PdfPages


# ------------------------------------------------------------
# 1) Générer le tableau d’amortissement dans un DataFrame
# ------------------------------------------------------------
def tableau_amortissement_df(capital, taux_annuel, n_mois):
    t = taux_annuel / 12  # taux mensuel
    mensualite = capital * (t / (1 - (1 + t) ** (-n_mois)))

    solde = capital
    rows = []

    for mois in range(1, n_mois + 1):
        interet = solde * t
        amort = mensualite - interet
        solde_fin = solde - amort

        rows.append({
            "mois": mois,
            "solde_debut": round(solde, 2),
            "interet": round(interet, 2),
            "amortissement": round(amort, 2),
            "mensualite": round(mensualite, 2),
            "solde_fin": round(solde_fin, 2),
        })

        solde = solde_fin

    return pd.DataFrame(rows)


# ------------------------------------------------------------
# 2) Générer un fichier Excel stylé + graphique
# ------------------------------------------------------------
def create_styled_excel(capital=1000000, taux_annuel=0.07, n_mois=120, filename="amortissement_styled.xlsx"):

    df = tableau_amortissement_df(capital, taux_annuel, n_mois)

    wb = Workbook()
    ws = wb.active
    ws.title = "Amortissement"

    # ---- TITRE ----
    ws.merge_cells("A1:F1")
    ws["A1"] = "Tableau d'amortissement — mensualités fixes"
    ws["A1"].font = Font(size=14, bold=True)
    ws["A1"].alignment = Alignment(horizontal="center")

    # ---- PARAMETRES ----
    ws["A3"], ws["B3"] = "Capital", capital
    ws["A4"], ws["B4"] = "Taux annuel", taux_annuel
    ws["A5"], ws["B5"] = "Durée (mois)", n_mois

    for cell in ("A3", "A4", "A5"):
        ws[cell].font = Font(bold=True)

    # ---- EN-TÊTES ----
    headers = ["Mois","Solde début","Intérêt","Amortissement","Mensualité","Solde fin"]
    start_row = 7

    for col, header in enumerate(headers, start=1):
        c = ws.cell(row=start_row, column=col, value=header)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="4F81BD")
        c.alignment = Alignment(horizontal="center")
        c.border = Border(bottom=Side(border_style="thin"))

    # ---- VALEURS ----
    for r_idx, row in enumerate(df.itertuples(index=False), start=start_row+1):
        ws.cell(row=r_idx, column=1, value=row.mois)
        ws.cell(row=r_idx, column=2, value=row.solde_debut)
        ws.cell(row=r_idx, column=3, value=row.interet)
        ws.cell(row=r_idx, column=4, value=row.amortissement)
        ws.cell(row=r_idx, column=5, value=row.mensualite)
        ws.cell(row=r_idx, column=6, value=row.solde_fin)

    # ---- FORMAT NOMBRE ----
    currency_fmt = '#,##0.00'
    for col in range(2, 7):
        ws.column_dimensions[get_column_letter(col)].width = 15
        for row in range(start_row+1, start_row+1+len(df)):
            ws.cell(row=row, column=col).number_format = currency_fmt

    ws.column_dimensions["A"].width = 8

    # ---- FENÊTRES GELÉES ----
    ws.freeze_panes = ws["A8"]

    # ---- GRAPH ----
    chart = LineChart()
    chart.title = "Évolution du solde restant dû"
    chart.y_axis.title = "Solde restant (FCFA)"
    chart.x_axis.title = "Mois"

    data_ref = Reference(ws, min_col=6, min_row=start_row, max_row=start_row+len(df))
    cats = Reference(ws, min_col=1, min_row=start_row+1, max_row=start_row+len(df))

    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats)

    chart.height, chart.width = 10, 20
    ws.add_chart(chart, "H8")

    # ---- SAUVEGARDE ----
    wb.save(filename)
    return filename


# ------------------------------------------------------------
# 3) Générer un PDF résumé
# ------------------------------------------------------------
def create_pdf_summary(capital=1000000, taux_annuel=0.07, n_mois=120, filename="amortissement_summary.pdf"):

    df = tableau_amortissement_df(capital, taux_annuel, n_mois)

    # --- CHART ---
    fig, ax = plt.subplots(figsize=(11, 6))
    ax.plot(df["mois"], df["solde_fin"], marker="o")
    ax.set_title("Évolution du solde restant dû")
    ax.set_xlabel("Mois")
    ax.set_ylabel("Solde restant (FCFA)")
    ax.grid(True)

    with PdfPages(filename) as pdf:
        pdf.savefig(fig)
        plt.close(fig)

        # --- TABLEAU (12 premiers mois) ---
        display_df = df.head(12)
        fig2, ax2 = plt.subplots(figsize=(11, 6))
        ax2.axis("off")
        ax2.table(
            cellText=display_df.values,
            colLabels=display_df.columns,
            loc="center",
            cellLoc="right"
        )
        ax2.set_title("12 premiers mois du prêt")

        pdf.savefig(fig2)
        plt.close(fig2)

    return filename
