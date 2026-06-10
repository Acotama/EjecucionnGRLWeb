import sys

sys.path.insert(0, './modules/tools')
sys.path.insert(0, './modules/reader')
import download
import datetime
import requests
import urllib.request as urllib2
from bs4 import BeautifulSoup
import json
import os
import errno
import openpyxl
import reader
from decimal import Decimal

headers = {
            'Accept':'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8',
            'Accept-Encoding':'gzip, deflate, sdch',
            'Accept-Language':'es-419,es;q=0.8',
            'Cache-Control':'no-cache',
            'Connection':'keep-alive',
            'Cookie':'ASP.NET_SessionId=p023dx0oo4gi1r1j5brbfmdh; _transparencia=_kIdx=0&_vIdx=1|8|9|10|11|12|13|15; nlbi_946632=VGBYHWlVHhyd59Lz7nEzAQAAAACTKAGzvC5Cd6cWV4/34UHG; visid_incap_946632=nMEhlA37RV+OLuCyarmKdkv5gFkAAAAARUIPAAAAAACA1vN+AcgwgRI+Jar08MLi9wglKX0wwyey; incap_ses_684_946632=CxstcMGMTHU8pYiVaQ5+CRkrxFkAAAAAIMqURI1RFhisPCcd6GOHlw==',
            'Host':'apps5.mineco.gob.pe',
            'Pragma':'no-cache',
            'Referer':'http://apps5.mineco.gob.pe/transparencia/Navegador/default.aspx',
            'Upgrade-Insecure-Requests':'1',
            'User-Agent':'Mozilla/5.0 (X11; Ubuntu; Linux x86_64; rv:50.0) Gecko/20100101 Firefox/50.0'
           }

    
def pliego_ejecutora(anio,pliego):
     # Construir la URL
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4=&y={anio}&cpage=1&psize=400"
    
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/Pliego_Ejecutora/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    # Descargar el archivo
    try:
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")

def GenericaGasto(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&24=&y={anio}&cpage=1&psize=400"
    
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/GenericaGasto/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")
        
def FuenteFinanciamiento(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&14=&y={anio}&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/FuenteFinanciamiento/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")
        
def FuenteFinanciamientoRO(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&14=1&24=&y={anio}&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/FuenteFinanciamiento/RO/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")

def FuenteFinanciamientoRD(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&14=5&24=&y={anio}&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/FuenteFinanciamiento/RD/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")
        
def FuenteFinanciamientoRDCanon(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&14=5&15=18&24=&y={anio}&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/FuenteFinanciamiento/RD/Canon/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")
        
def FuenteFinanciamientoRDFoncor(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&14=5&15=15&24=&y={anio}&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/FuenteFinanciamiento/RD/Foncor/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")
        
def FuenteFinanciamientoCategoriaPresupuestal(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&30=&y={anio}&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/CategoriaPresupuestal/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")
  
def GenericaGastoRegionLima(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4=1027&24=&y={anio}&cpage=1&psize=400"
    
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/GenericaGasto/RegionLima/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")
   
def FuenteFinanciamientoRegionLima(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4=1027&14=&y={anio}&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/FuenteFinanciamiento/RegionLima/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")
    
def FuenteFinanciamientoRORegionLima(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4=1027&14=1&24=&y={anio}&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/FuenteFinanciamiento/RO/RegionLima/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")

def FuenteFinanciamientoRDRegionLima(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4=1027&14=5&24=&y={anio}&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/FuenteFinanciamiento/RD/RegionLima/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")
        
def FuenteFinanciamientoRDCanonRegionLima(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4=1027&14=5&15=18&24=&y={anio}&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/FuenteFinanciamiento/RD/Canon/RegionLima/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")
        
def FuenteFinanciamientoRDFoncorRegionLima(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4=1027&14=5&15=15&24=&y={anio}&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/FuenteFinanciamiento/RD/Foncor/RegionLima/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")
   
def GenericaGastoLimaSur(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4=1325&24=&y={anio}&cpage=1&psize=400"
    
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/GenericaGasto/LimaSur/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")

def FuenteFinanciamientoLimaSur(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4=1325&14=&y={anio}&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/FuenteFinanciamiento/LimaSur/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")
    
def FuenteFinanciamientoROLimaSur(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4=1325&14=1&24=&y={anio}&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/FuenteFinanciamiento/RO/LimaSur/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")

def FuenteFinanciamientoRDLimaSur(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4=1325&14=5&24=&y={anio}&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/FuenteFinanciamiento/RD/LimaSur/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")
        
def FuenteFinanciamientoRDCanonLimaSur(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4=1325&14=5&15=18&24=&y={anio}&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/FuenteFinanciamiento/RD/Canon/LimaSur/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")
        
def FuenteFinanciamientoRDFoncorLimaSur(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4=1325&14=5&15=15&24=&y={anio}&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/FuenteFinanciamiento/RD/Foncor/LimaSur/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")
   
def GenericaGastoAgricultura(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4=1228&24=&y={anio}&cpage=1&psize=400"
    
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/GenericaGasto/Agricultura/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")
   
def FuenteFinanciamientoAgricultura(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4=1228&14=&y={anio}&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/FuenteFinanciamiento/Agricultura/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")
    
def FuenteFinanciamientoROAgricultura(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4=1228&14=1&24=&y={anio}&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/FuenteFinanciamiento/RO/Agricultura/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")

def FuenteFinanciamientoRDAgricultura(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4=1228&14=5&24=&y={anio}&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/FuenteFinanciamiento/RD/Agricultura/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")
        
def FuenteFinanciamientoRDCanonAgricultura(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4=1228&14=5&15=18&24=&y={anio}&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/FuenteFinanciamiento/RD/Canon/Agricultura/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")
        
def FuenteFinanciamientoRDFoncorAgricultura(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4=1228&14=5&15=15&24=&y={anio}&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/FuenteFinanciamiento/RD/Foncor/Agricultura/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")
   
def GenericaGastoEducacion(anio, pliego):  
    # Corrección: lista sin duplicados y con "1183" incluido
    array_sector = [
        "1181", "1182", "1183", "1184", "1185",
        "1186", "1187", "1188", "1189", "1190",
    ]
    for sector in array_sector:
        url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4={sector}&24=&y={anio}&cpage=1&psize=400"
        # Generar el nombre del archivo y el destino
        doc_name = f"{datetime.datetime.now().date()}.html"
        destiny = f"./downloads/{anio}/GenericaGasto/Educacion/{sector}/{doc_name}"
    
        # Crear las carpetas necesarias si no existen
        os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
        try:
            # Descargar el archivo desde la URL
            download.downloadFromConsultaAmigable(url, headers, destiny)
            print(f"Archivo descargado exitosamente en: {destiny}")
        except Exception as e:
            print(f"Error al descargar el archivo: {e}")  

def FuenteFinanciamientoEducacion(anio, pliego):      
    # Corrección: lista sin duplicados y con "1183" incluido
    array_sector = [
        "1181", "1182", "1183", "1184", "1185",
        "1186", "1187", "1188", "1189", "1190",
    ]
    for sector in array_sector:
        url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4={sector}&14=&y={anio}&cpage=1&psize=400"
                
        # Generar el nombre del archivo y el destino
        doc_name = f"{datetime.datetime.now().date()}.html"
        destiny = f"./downloads/{anio}/FuenteFinanciamiento/Educacion/{sector}/{doc_name}"

        # Crear las carpetas necesarias si no existen
        os.makedirs(os.path.dirname(destiny), exist_ok=True)

        try:
            # Descargar el archivo desde la URL
            download.downloadFromConsultaAmigable(url, headers, destiny)
            print(f"Archivo descargado exitosamente en: {destiny}")
        except Exception as e:
            print(f"Error al descargar el archivo: {e}")  
  
def FuenteFinanciamientoROEducacion(anio, pliego):      
    # Corrección: lista sin duplicados y con "1183" incluido
    array_sector = [
        "1181", "1182", "1183", "1184", "1185",
        "1186", "1187", "1188", "1189", "1190",
    ]
    for sector in array_sector:
        url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4={sector}&14=1&24=&y={anio}&cpage=1&psize=400"
                
        # Generar el nombre del archivo y el destino
        doc_name = f"{datetime.datetime.now().date()}.html"
        destiny = f"./downloads/{anio}/FuenteFinanciamiento/RO/Educacion/{sector}/{doc_name}"

        # Crear las carpetas necesarias si no existen
        os.makedirs(os.path.dirname(destiny), exist_ok=True)

        try:
            # Descargar el archivo desde la URL
            download.downloadFromConsultaAmigable(url, headers, destiny)
            print(f"Archivo descargado exitosamente en: {destiny}")
        except Exception as e:
            print(f"Error al descargar el archivo: {e}")  
   
def FuenteFinanciamientoRDEducacion(anio, pliego):      
    # Corrección: lista sin duplicados y con "1183" incluido
    array_sector = [
        "1181", "1182", "1183", "1184", "1185",
        "1186", "1187", "1188", "1189", "1190",
    ]
    for sector in array_sector:
        url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4={sector}&14=5&24=&y={anio}&cpage=1&psize=400"
        
        # Generar el nombre del archivo y el destino
        doc_name = f"{datetime.datetime.now().date()}.html"
        destiny = f"./downloads/{anio}/FuenteFinanciamiento/RD/Educacion/{sector}/{doc_name}"

        # Crear las carpetas necesarias si no existen
        os.makedirs(os.path.dirname(destiny), exist_ok=True)

        try:
            # Descargar el archivo desde la URL
            download.downloadFromConsultaAmigable(url, headers, destiny)
            print(f"Archivo descargado exitosamente en: {destiny}")
        except Exception as e:
            print(f"Error al descargar el archivo: {e}")
            
def FuenteFinanciamientoRDCanonEducacion(anio, pliego):      
    # Corrección: lista sin duplicados y con "1183" incluido
    array_sector = [
        "1181", "1182", "1183", "1184", "1185",
        "1186", "1187", "1188", "1189", "1190",
    ]
    for sector in array_sector:
        url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4={sector}&14=5&15=18&24=&y={anio}&cpage=1&psize=400"  
        # Generar el nombre del archivo y el destino
        doc_name = f"{datetime.datetime.now().date()}.html" 
        destiny = f"./downloads/{anio}/FuenteFinanciamiento/RD/Canon/Educacion/{sector}/{doc_name}"
        # Crear las carpetas necesarias si no existen
        os.makedirs(os.path.dirname(destiny), exist_ok=True)
        try:
            # Descargar el archivo desde la URL
            download.downloadFromConsultaAmigable(url, headers, destiny)
            print(f"Archivo descargado exitosamente en: {destiny}")
        except Exception as e:
            print(f"Error al descargar el archivo: {e}")

def FuenteFinanciamientoRDFoncorEducacion(anio, pliego):      
    # Corrección: lista sin duplicados y con "1183" incluido
    array_sector = [
        "1181", "1182", "1183", "1184", "1185",
        "1186", "1187", "1188", "1189", "1190",
    ]
    for sector in array_sector:
        url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4={sector}&14=5&15=15&24=&y={anio}&cpage=1&psize=400"  
        # Generar el nombre del archivo y el destino                
        doc_name = f"{datetime.datetime.now().date()}.html" 
        destiny = f"./downloads/{anio}/FuenteFinanciamiento/RD/Foncor/Educacion/{sector}/{doc_name}"
        # Crear las carpetas necesarias si no existen
        os.makedirs(os.path.dirname(destiny), exist_ok=True)
        try:
            # Descargar el archivo desde la URL
            download.downloadFromConsultaAmigable(url, headers, destiny)
            print(f"Archivo descargado exitosamente en: {destiny}")
        except Exception as e:
            print(f"Error al descargar el archivo: {e}")   
      
def GenericaGastoSalud(anio, pliego):  
    # Corrección: lista sin duplicados y con "1183" incluido
    array_sector = [
        "1285","1286","1287","1288","1289","1290","1291","1292","1404"
    ]
    for sector in array_sector:
        url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4={sector}&24=&y={anio}&cpage=1&psize=400"
        # Generar el nombre del archivo y el destino
        doc_name = f"{datetime.datetime.now().date()}.html"
        destiny = f"./downloads/{anio}/GenericaGasto/Salud/{sector}/{doc_name}"

        # Crear las carpetas necesarias si no existen
        os.makedirs(os.path.dirname(destiny), exist_ok=True)

        try:
            # Descargar el archivo desde la URL
            download.downloadFromConsultaAmigable(url, headers, destiny)
            print(f"Archivo descargado exitosamente en: {destiny}")
        except Exception as e:
            print(f"Error al descargar el archivo: {e}")  
   
def FuenteFinanciamientoSalud(anio, pliego):      
    # Corrección: lista sin duplicados y con "1183" incluido
    array_sector = [
        "1285","1286","1287","1288","1289","1290","1291","1292","1404"
    ]
    for sector in array_sector:
        url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4={sector}&14=&y={anio}&cpage=1&psize=400"
                
        # Generar el nombre del archivo y el destino
        doc_name = f"{datetime.datetime.now().date()}.html"
        destiny = f"./downloads/{anio}/FuenteFinanciamiento/Salud/{sector}/{doc_name}"

        # Crear las carpetas necesarias si no existen
        os.makedirs(os.path.dirname(destiny), exist_ok=True)

        try:
            # Descargar el archivo desde la URL
            download.downloadFromConsultaAmigable(url, headers, destiny)
            print(f"Archivo descargado exitosamente en: {destiny}")
        except Exception as e:
            print(f"Error al descargar el archivo: {e}")  
  
def FuenteFinanciamientoROSalud(anio, pliego):      
    # Corrección: lista sin duplicados y con "1183" incluido
    array_sector = [
        "1285","1286","1287","1288","1289","1290","1291","1292","1404"
    ]
    for sector in array_sector:
        url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4={sector}&14=1&24=&y={anio}&cpage=1&psize=400"
                
        # Generar el nombre del archivo y el destino
        doc_name = f"{datetime.datetime.now().date()}.html"
        destiny = f"./downloads/{anio}/FuenteFinanciamiento/RO/Salud/{sector}/{doc_name}"

        # Crear las carpetas necesarias si no existen
        os.makedirs(os.path.dirname(destiny), exist_ok=True)

        try:
            # Descargar el archivo desde la URL
            download.downloadFromConsultaAmigable(url, headers, destiny)
            print(f"Archivo descargado exitosamente en: {destiny}")
        except Exception as e:
            print(f"Error al descargar el archivo: {e}")  
   
def FuenteFinanciamientoRDSalud(anio, pliego):      
    # Corrección: lista sin duplicados y con "1183" incluido
    array_sector = [
        "1285","1286","1287","1288","1289","1290","1291","1292","1404"
    ]
    for sector in array_sector:
        url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4={sector}&14=5&24=&y={anio}&cpage=1&psize=400"
        
        # Generar el nombre del archivo y el destino
        doc_name = f"{datetime.datetime.now().date()}.html"
        destiny = f"./downloads/{anio}/FuenteFinanciamiento/RD/Salud/{sector}/{doc_name}"

        # Crear las carpetas necesarias si no existen
        os.makedirs(os.path.dirname(destiny), exist_ok=True)

        try:
            # Descargar el archivo desde la URL
            download.downloadFromConsultaAmigable(url, headers, destiny)
            print(f"Archivo descargado exitosamente en: {destiny}")
        except Exception as e:
            print(f"Error al descargar el archivo: {e}")
            
def FuenteFinanciamientoRDCanonSalud(anio, pliego):      
    # Corrección: lista sin duplicados y con "1183" incluido
    array_sector = [
        "1285","1286","1287","1288","1289","1290","1291","1292","1404"
    ]
    for sector in array_sector:
        url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4={sector}&14=5&15=18&24=&y={anio}&cpage=1&psize=400"  
        # Generar el nombre del archivo y el destino
        doc_name = f"{datetime.datetime.now().date()}.html" 
        destiny = f"./downloads/{anio}/FuenteFinanciamiento/RD/Canon/Salud/{sector}/{doc_name}"
        # Crear las carpetas necesarias si no existen
        os.makedirs(os.path.dirname(destiny), exist_ok=True)
        try:
            # Descargar el archivo desde la URL
            download.downloadFromConsultaAmigable(url, headers, destiny)
            print(f"Archivo descargado exitosamente en: {destiny}")
        except Exception as e:
            print(f"Error al descargar el archivo: {e}")

def FuenteFinanciamientoRDFoncorSalud(anio, pliego):      
    # Corrección: lista sin duplicados y con "1183" incluido
    array_sector = [
        "1285","1286","1287","1288","1289","1290","1291","1292","1404"
    ]
    for sector in array_sector:
        url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&4={sector}&14=5&15=15&24=&y={anio}&cpage=1&psize=400"  
        # Generar el nombre del archivo y el destino                
        doc_name = f"{datetime.datetime.now().date()}.html" 
        destiny = f"./downloads/{anio}/FuenteFinanciamiento/RD/Foncor/Salud/{sector}/{doc_name}"
        # Crear las carpetas necesarias si no existen
        os.makedirs(os.path.dirname(destiny), exist_ok=True)
        try:
            # Descargar el archivo desde la URL
            download.downloadFromConsultaAmigable(url, headers, destiny)
            print(f"Archivo descargado exitosamente en: {destiny}")
        except Exception as e:
            print(f"Error al descargar el archivo: {e}")
            
def GenericaGastoInversion(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&24=&y={anio}&ap=Proyecto&cpage=1&psize=400"
            
    
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/GenericaGasto/Inversion/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")
        
def FuenteFinanciamientoInversion(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&14=&y={anio}&ap=Proyecto&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/FuenteFinanciamiento/Inversion/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")
        
def FuenteFinanciamientoROInversion(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&14=1&24=&y={anio}&ap=Proyecto&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/FuenteFinanciamiento/RO/Inversion/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")

def FuenteFinanciamientoRDInversion(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&14=5&24=&y={anio}&ap=Proyecto&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/FuenteFinanciamiento/RD/Inversion/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")
        
def FuenteFinanciamientoRDCanonInversion(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&14=5&15=18&24=&y={anio}&ap=Proyecto&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/FuenteFinanciamiento/RD/Canon/Inversion/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")
        
def FuenteFinanciamientoRDFoncorInversion(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&14=5&15=15&24=&y={anio}&ap=Proyecto&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/FuenteFinanciamiento/RD/Foncor/Inversion/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")
        
def ProyectosDeInversionRO(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&14=1&31=&y={anio}&ap=Proyecto&cpage=1&psize=400"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/ProyectosInversion/RO/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")
        
def ProyectosDeInversion(anio, pliego):  
    # Construcción de la URL dinámica
    url = f"https://apps5.mineco.gob.pe/transparencia/Navegador/Navegar_7.aspx?_tgt=xls&_uhc=yes&0=&1=R&2=99&3={pliego}&31=&y="+str(anio)+"&ap=Proyecto&cpage=1&psize=3000"
    # Generar el nombre del archivo y el destino
    doc_name = f"{datetime.datetime.now().date()}.html"
    destiny = f"./downloads/{anio}/ProyectosInversion/{doc_name}"
    
    # Crear las carpetas necesarias si no existen
    os.makedirs(os.path.dirname(destiny), exist_ok=True)
    
    try:
        # Descargar el archivo desde la URL
        download.downloadFromConsultaAmigable(url, headers, destiny)
        print(f"Archivo descargado exitosamente en: {destiny}")
    except Exception as e:
        print(f"Error al descargar el archivo: {e}")