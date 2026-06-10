import datetime

from django.conf import settings
from django.contrib import messages
from django.http import FileResponse, Http404
from django.shortcuts import redirect, render
from django.views.decorators.http import require_POST

from . import services


def _get_params(request):
    anio = int(request.POST.get("anio") or request.GET.get("anio") or datetime.date.today().year)
    pliego = int(request.POST.get("pliego") or request.GET.get("pliego") or settings.REPORTS_DEFAULT_PLIEGO)
    return anio, pliego


def index(request):
    anio, pliego = _get_params(request)
    context = {
        "anio": anio,
        "pliego": pliego,
        "excel": services.latest_report(anio, "xlsx"),
        "ppt": services.latest_report(anio, "pptx"),
    }
    return render(request, "reportes/index.html", context)


@require_POST
def descargar_datos(request):
    anio, pliego = _get_params(request)
    services.run_downloads(anio, pliego)
    messages.success(request, f"Descargas completadas para {anio}.")
    return redirect(f"/?anio={anio}&pliego={pliego}")


@require_POST
def generar_excel(request):
    anio, pliego = _get_params(request)
    output_path = services.generate_excel(anio)
    messages.success(request, f"Excel generado: {output_path.name}")
    return redirect(f"/?anio={anio}&pliego={pliego}")


@require_POST
def generar_ppt(request):
    anio, pliego = _get_params(request)
    output_path = services.generate_ppt(anio)
    messages.success(request, f"PowerPoint generado: {output_path.name}")
    return redirect(f"/?anio={anio}&pliego={pliego}")


def descargar_archivo(request, extension):
    anio, _ = _get_params(request)
    if extension not in {"xlsx", "pptx"}:
        raise Http404("Tipo de archivo no soportado")
    path = services.latest_report(anio, extension)
    if path is None:
        raise Http404("No se encontro archivo generado")
    return FileResponse(path.open("rb"), as_attachment=True, filename=path.name)
