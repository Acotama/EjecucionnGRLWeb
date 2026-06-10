import datetime

from django.conf import settings
from django.core.management.base import BaseCommand

from reportes import services


class Command(BaseCommand):
    help = "Descarga los datos HTML para un anio y pliego."

    def add_arguments(self, parser):
        parser.add_argument("--anio", type=int, default=datetime.date.today().year)
        parser.add_argument("--pliego", type=int, default=settings.REPORTS_DEFAULT_PLIEGO)

    def handle(self, *args, **options):
        anio = options["anio"]
        pliego = options["pliego"]
        self.stdout.write(f"Descargando datos para anio={anio}, pliego={pliego}...")
        services.run_downloads(anio, pliego)
        self.stdout.write(self.style.SUCCESS("Descargas completadas."))
