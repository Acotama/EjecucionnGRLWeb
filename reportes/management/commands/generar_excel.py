import datetime

from django.core.management.base import BaseCommand

from reportes import services


class Command(BaseCommand):
    help = "Genera el archivo Excel financiero para un anio."

    def add_arguments(self, parser):
        parser.add_argument("--anio", type=int, default=datetime.date.today().year)

    def handle(self, *args, **options):
        anio = options["anio"]
        self.stdout.write(f"Generando Excel para anio={anio}...")
        output_path = services.generate_excel(anio)
        self.stdout.write(self.style.SUCCESS(f"Excel generado: {output_path}"))
