# -*- coding: utf-8 -*-
import sys

# Decorator
sys.path.insert(0, './modules/decorator')
# Conn Module
sys.path.insert(0, './modules/downloader')
sys.path.insert(0, './modules/requester')
sys.path.insert(0, './modules/exportacion/InformacionFinancieraExcel')
sys.path.insert(0, './modules/exportacion/InformacionFinancieraPPT')

import downloader
import createExcel
import crearPPT


def dailyDownloads(years,pliego,sector):
    print("=====================AÑO " + str(years) + "=====================")
    
    downloader.pliego_ejecutora(years,pliego) #(Diapositiva 1)
    downloader.GenericaGasto(years,pliego) #(Diapositiva 2)
    downloader.FuenteFinanciamiento(years,pliego) #(Diapositiva 3)
    downloader.FuenteFinanciamientoRO(years,pliego) #(Diapositiva 4)
    downloader.FuenteFinanciamientoRD(years,pliego) #(Diapositiva 5)
    downloader.FuenteFinanciamientoRDCanon(years,pliego) #(Diapositiva 5)
    downloader.FuenteFinanciamientoRDFoncor(years,pliego) #(Diapositiva 5)
    downloader.FuenteFinanciamientoCategoriaPresupuestal(years,pliego) #(Diapositiva 6)
    downloader.GenericaGastoRegionLima(years,pliego) #(Diapositiva 7)
    downloader.FuenteFinanciamientoRegionLima(years,pliego) #(Diapositiva 8)
    downloader.FuenteFinanciamientoRORegionLima(years,pliego) #(Diapositiva 9)
    downloader.FuenteFinanciamientoRDRegionLima(years,pliego) #(Diapositiva 10)
    downloader.FuenteFinanciamientoRDCanonRegionLima(years,pliego) #(Diapositiva 10)
    downloader.FuenteFinanciamientoRDFoncorRegionLima(years,pliego) #(Diapositiva 10)
    downloader.GenericaGastoLimaSur(years,pliego) #(Diapositiva 11)
    downloader.FuenteFinanciamientoLimaSur(years,pliego) 
    downloader.FuenteFinanciamientoROLimaSur(years,pliego) 
    downloader.FuenteFinanciamientoRDLimaSur(years,pliego) 
    downloader.FuenteFinanciamientoRDCanonLimaSur(years,pliego)
    downloader.FuenteFinanciamientoRDFoncorLimaSur(years,pliego) 
    downloader.GenericaGastoAgricultura(years,pliego) #(Diapositiva 12)
    downloader.FuenteFinanciamientoAgricultura(years,pliego) 
    downloader.FuenteFinanciamientoROAgricultura(years,pliego) 
    downloader.FuenteFinanciamientoRDAgricultura(years,pliego) 
    downloader.FuenteFinanciamientoRDCanonAgricultura(years,pliego) 
    downloader.FuenteFinanciamientoRDFoncorAgricultura(years,pliego) 
    downloader.GenericaGastoEducacion(years,pliego)
    downloader.FuenteFinanciamientoEducacion(years,pliego)
    downloader.FuenteFinanciamientoROEducacion(years,pliego)
    downloader.FuenteFinanciamientoRDEducacion(years,pliego)
    downloader.FuenteFinanciamientoRDCanonEducacion(years,pliego)
    downloader.FuenteFinanciamientoRDFoncorEducacion(years,pliego)
    downloader.GenericaGastoSalud(years,pliego)
    downloader.FuenteFinanciamientoSalud(years,pliego)
    downloader.FuenteFinanciamientoROSalud(years,pliego)
    downloader.FuenteFinanciamientoRDSalud(years,pliego)
    downloader.FuenteFinanciamientoRDCanonSalud(years,pliego)
    downloader.FuenteFinanciamientoRDFoncorSalud(years,pliego)
    # Inversiones
    downloader.GenericaGastoInversion(years,pliego) #(Diapositiva 2)
    downloader.FuenteFinanciamientoInversion(years,pliego) #(Diapositiva 3)
    downloader.FuenteFinanciamientoROInversion(years,pliego) #(Diapositiva 4)
    downloader.FuenteFinanciamientoRDInversion(years,pliego) #(Diapositiva 5)
    downloader.FuenteFinanciamientoRDCanonInversion(years,pliego) #(Diapositiva 5)
    downloader.FuenteFinanciamientoRDFoncorInversion(years,pliego) #(Diapositiva 5)
    downloader.ProyectosDeInversionRO(years,pliego) #(Diapositiva 13)
    downloader.ProyectosDeInversion(years,pliego) #(Diapositiva 13)

def InformacionExcel(anio):
    createExcel.create_excel(anio=anio)

def InformacionPPT(anio):
    crearPPT.create_ppt(anio=anio) 
anio = 2026
pliego = 463
dailyDownloads(anio,pliego,None)
InformacionExcel(anio)
InformacionPPT(anio)

