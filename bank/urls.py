from django.urls import path
from . import views

urlpatterns = [
    path("", views.amortissement_view, name="amortissement"),
    path("amortissement/", views.amortissement_classique_view, name="amortissement_classique"),
    path("excel/", views.download_excel, name="download_excel"),
    path("pdf/", views.download_pdf, name="download_pdf"),
]
