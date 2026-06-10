import os
from bs4 import BeautifulSoup
import pandas as pd

def extraer_fila_por_codigo(ruta,codigo_objetivo: str):

# Ruta de la carpeta donde están los archivos HTML
    directory = ruta
    
    # Obtener el archivo más reciente
    files = [os.path.join(directory, f) for f in os.listdir(directory) if f.endswith(".html")]
    if not files:
        print(f"No se encontraron archivos HTML en {directory}")
        return
    latest_file = max(files, key=os.path.getctime)
    print(f"Usando el archivo más reciente: {latest_file}")
    
    # Leer el contenido HTML
    with open(latest_file, "r", encoding="latin-1") as f:
        soup = BeautifulSoup(f, "html.parser")
        
    # Encontrar la tabla con la clase 'Data'
    table = soup.find("table", class_="Data")
    if table is None:
        print("No se encontró la tabla de datos en el HTML.")
        return
    
    # Extraer los datos de la tabla
    rows = table.find_all("tr")
    for row in rows:
        cols = row.find_all("td")
        if len(cols) >= 5:  # Asegurarse de que hay suficientes columnas
            concepto = cols[0].text.strip().split(":")[0]  # Código de la categoría
            nombre = cols[0].text.strip().split(":")[1] if ":" in cols[0].text.strip() else cols[0].text.strip()
            pia = int(cols[1].text.strip().replace(",", "")) if cols[1].text.strip() else 0
            pim = int(cols[2].text.strip().replace(",", "")) if cols[2].text.strip() else 0
            certificado = int(cols[3].text.strip().replace(",", "")) if cols[3].text.strip() else 0
            devengado = int(cols[6].text.strip().replace(",", "")) if cols[6].text.strip() else 0
            
            if concepto == codigo_objetivo:
                return {
                    "PIA": pia,
                    "PIM": pim,
                    "Certificado": certificado,
                    "Devengado": devengado
                }
    return None

def extraer_fila_por_codigo_UEI(ruta,codigo_objetivo: str,sectores: list):

    agregados = {}  # clave=codigo -> {nombre,pia,pim,cert,dev}
    def get_latest_file(directory: str):
        if not os.path.exists(directory):
            return None
        files = [os.path.join(directory, f) for f in os.listdir(directory) if f.endswith(".html")]
        return max(files, key=os.path.getctime) if files else None
    
    def extract_from_file(file_path: str):
        with open(file_path, "r", encoding="latin-1", errors="replace") as f:
            soup = BeautifulSoup(f, "html.parser")
        table = soup.find("table", class_="Data")
        if not table:
            return
        for tr in table.find_all("tr"):
            tds = tr.find_all("td")
            if len(tds) < 7:
                continue
            raw = tds[0].get_text(strip=True)
            if ":" not in raw:
                continue
            concepto = raw.split(":")[0].strip()
            nombre = raw.split(":")[1].strip()
            pia = int(tds[1].get_text(strip=True).replace(",", "")) if tds[1].text.strip() else 0
            pim = int(tds[2].get_text(strip=True).replace(",", "")) if tds[2].text.strip() else 0
            cert = int(tds[3].get_text(strip=True).replace(",", "")) if tds[3].text.strip() else 0
            dev = int(tds[6].get_text(strip=True).replace(",", "")) if len(tds) > 6 and tds[6].text.strip() else 0
            if concepto == codigo_objetivo:
                if concepto not in agregados:
                    agregados[concepto] = {"nombre": nombre, "PIA": 0, "PIM": 0, "Certificado": 0, "Devengado": 0}
                agregados[concepto]["PIA"] += pia
                agregados[concepto]["PIM"] += pim
                agregados[concepto]["Certificado"] += cert
                agregados[concepto]["Devengado"] += dev
                
    base_dir = ruta
    for s in sectores:
        latest = get_latest_file(os.path.join(base_dir, s))
        if latest:
            extract_from_file(latest)
        else:
            print(f"Sin HTML en {base_dir}/{s}")       
            
    return agregados 