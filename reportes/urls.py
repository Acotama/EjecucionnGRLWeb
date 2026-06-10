from django.urls import path

from . import views


app_name = "reportes"

urlpatterns = [
    path("", views.index, name="index"),
    path("descargar-datos/", views.descargar_datos, name="descargar_datos"),
    path("generar-excel/", views.generar_excel, name="generar_excel"),
    path("generar-ppt/", views.generar_ppt, name="generar_ppt"),
    path("archivo/<str:extension>/", views.descargar_archivo, name="descargar_archivo"),
]
