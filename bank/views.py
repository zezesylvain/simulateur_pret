from django.shortcuts import render
from .loan import generate_all   # ⬅️ ton fichier python contenant le code complet
from django.http import FileResponse

# Variables globales pour stocker les chemins
LAST_EXCEL = None
LAST_PDF = None

def amortissement_view(request):

    resume = None
    table = None
    duree = None
    taux = None
    mensualite = None

    if request.method == "POST":
        duree = int(request.POST["duree"])
        taux = float(request.POST["taux"])
        mensualite = float(request.POST["mensualite"])

        resume, table = generate_all(duree, taux, mensualite)

    return render(request, "bank/amortissement.html", {
        "resume": resume,
        "table": table,
        "duree": duree,
        "taux": taux,
        "mensualite": mensualite,
    })

def download_excel(request):
    return FileResponse(open("pret.xlsx", "rb"), as_attachment=True)

def download_pdf(request):
    return FileResponse(open("pret.pdf", "rb"), as_attachment=True)



def amortissement_classique_view(request):
    global LAST_EXCEL, LAST_PDF

    resume = None
    table = None

    if request.method == "POST":
        capital = float(request.POST["capital"])
        duree = int(request.POST["duree"])
        taux = float(request.POST["taux"])

        # Taux mensuel
        t = taux / 12 / 100
        mensualite = capital * (t / (1 - (1 + t) ** -duree))

        resume, table = generate_all(duree, taux, mensualite)

        return render(request, "bank/amortissement.html", {
            "resume": resume,
            "table": table,
            "duree": duree,
            "taux": taux,
            "capital": capital,
        })

    return render(request, "bank/amortissement_classique.html", {
        "resume": resume,
        "table": table,
    })


