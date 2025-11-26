from math import pow
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from reportlab.platypus import SimpleDocTemplate, Paragraph, Table, TableStyle, Spacer, PageBreak
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib import colors
# ------------------------------------------------------------
# CALCUL CAPITAL A PARTIR D'UNE MENSUALITE
# ------------------------------------------------------------
def compute_capital_from_monthly(duree_mois, taux_annuel, mensualite):
    taux_mensuel = taux_annuel / 12 / 100
    capital = mensualite * (1 - pow(1 + taux_mensuel, -duree_mois)) / taux_mensuel
    return round(capital, 0)


# ------------------------------------------------------------
# GENERATION DU TABLEAU D’AMORTISSEMENT COMPLET
# ------------------------------------------------------------
def generate_amortization_table(capital, duree_mois, taux_annuel, mensualite):
    taux_mensuel = taux_annuel / 12 / 100

    table = []
    solde = capital
    total_interets = 0
    total_remboursement = 0

    for mois in range(1, duree_mois + 1):
        interet = round(solde * taux_mensuel, 0)
        amort = round(mensualite - interet, 0)
        solde = round(solde - amort, 0)

        total_interets += interet
        total_remboursement += mensualite

        table.append({
            "Mois": mois,
            "Mensualité": mensualite,
            "Intérêt": interet,
            "Amortissement": amort,
            "Solde restant": max(solde, 0),
            "Cumul remboursé": round(total_remboursement, 0),
        })

    return table, round(total_interets, 0), round(total_remboursement, 0)


# ------------------------------------------------------------
# GENERATION EXCEL (Résumé + Amortissement)
# ------------------------------------------------------------
def generate_excel(filename, resume, amort_table):
    wb = Workbook()
    ws = wb.active
    ws.title = "Résumé"

    # Style bleu
    blue_fill = PatternFill(start_color="1E90FF", end_color="1E90FF", fill_type="solid")
    white_font = Font(color="FFFFFF", bold=True)
    thin = Side(border_style="thin", color="000000")
    border = Border(top=thin, left=thin, right=thin, bottom=thin)

    # Titre
    ws["A1"] = "Résumé du prêt"
    ws["A1"].font = Font(size=15, bold=True)

    row = 3
    for key, value in resume.items():
        ws[f"A{row}"] = key
        ws[f"B{row}"] = value

        ws[f"A{row}"].fill = blue_fill
        ws[f"A{row}"].font = white_font
        ws[f"A{row}"].alignment = Alignment(horizontal="center")
        ws[f"A{row}"].border = border
        ws[f"B{row}"].border = border

        row += 1

    # --- Feuille Amortissement ---
    ws2 = wb.create_sheet("Amortissement")

    headers = amort_table[0].keys()
    col = 1

    # Headers
    for h in headers:
        cell = ws2.cell(row=1, column=col, value=h)
        cell.fill = blue_fill
        cell.font = white_font
        cell.alignment = Alignment(horizontal="center")
        cell.border = border
        col += 1

    # Rows
    for r, rowdata in enumerate(amort_table, start=2):
        c = 1
        for h in headers:
            cell = ws2.cell(row=r, column=c, value=rowdata[h])
            cell.border = border
            c += 1

    wb.save(filename)


# ------------------------------------------------------------
# GENERATION PDF
# ------------------------------------------------------------
def generate_pdf(filename, resume, amort_table):
    styles = getSampleStyleSheet()
    doc = SimpleDocTemplate(filename, pagesize=A4)
    story = []

    # ---- Page Résumé ----
    story.append(Paragraph("<b>Résumé du prêt</b>", styles["Title"]))
    story.append(Spacer(1, 12))

    resume_data = [["Élément", "Valeur"]]
    for k, v in resume.items():
        resume_data.append([k, str(v)])

    table_resume = Table(resume_data, colWidths=[200, 200])
    table_resume.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.darkblue),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 1, colors.black),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
    ]))

    story.append(table_resume)
    story.append(PageBreak())

    # ---- Tableau d'amortissement ----
    story.append(Paragraph("<b>Tableau d'amortissement</b>", styles["Title"]))
    story.append(Spacer(1, 12))

    headers = list(amort_table[0].keys())
    data = [headers] + [[row[h] for h in headers] for row in amort_table]

    t = Table(data, repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.darkblue),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
    ]))

    story.append(t)
    doc.build(story)


# ------------------------------------------------------------
# FONCTION PRINCIPALE : tout en un
# ------------------------------------------------------------
def generate_all(duree_mois, taux_annuel, mensualite, filename = "pret"):
    # Capital
    capital = compute_capital_from_monthly(duree_mois, taux_annuel, mensualite)

    # Tableau + intérêts + total remboursé
    amort_table, total_interets, total_remb = generate_amortization_table(
        capital, duree_mois, taux_annuel, mensualite
    )

    resume = {
        "Capital emprunté": capital,
        "Durée (mois)": duree_mois,
        "Taux annuel (%)": taux_annuel,
        "Mensualité": mensualite,
        "Total des intérêts": total_interets,
        "Total remboursé": total_remb,
        "Coût total du crédit": capital + total_interets,
    }

    # Génération fichiers
    generate_excel(f"{filename}.xlsx", resume, amort_table)
    generate_pdf(f"{filename}.pdf", resume, amort_table)

    return resume, amort_table
