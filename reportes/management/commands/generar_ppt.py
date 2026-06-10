import datetime

from django.core.management.base import BaseCommand

from reportes import services


class Command(BaseCommand):
    help = "Genera el archivo PowerPoint financiero para un anio."

    def add_arguments(self, parser):
        parser.add_argument("--anio", type=int, default=datetime.date.today().year)

    def handle(self, *args, **options):
        anio = options["anio"]
        self.stdout.write(f"Generando PowerPoint para anio={anio}...")
        output_path = services.generate_ppt(anio)
        self.stdout.write(self.style.SUCCESS(f"PowerPoint generado: {output_path}"))
