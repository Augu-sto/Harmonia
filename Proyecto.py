"""
    == Proyecto: Harmonia ==
"""
#Paquetes
import pandas as pd
import numpy as np
import matplotlib
#Hace que matplotlib guarde imagenes sin abrir ventanas emergentes
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
# Para manejar rutas o modicar archivos y
import os                       
#Para crear la ventana y los botones de la aplicacion
#Ventanas de "Abrir archivo", "Guardar como" y avisos
import tkinter as tk             
from tkinter import filedialog, messagebox  

#Para la realizacion del informe
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import cm
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_RIGHT
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image, PageBreak
import seaborn as sns

# --------------------------------------------------------------
#	Funciones auxiliares que ayudan a ordanas la informacion
# --------------------------------------------------------------

def estadisticas(columna):
    #Calcula minimo, promedio, percentil 95 y maximo
    return [
        round(columna.min(), 2),
        round(columna.mean(), 2),
        round(columna.quantile(0.95), 2),
        round(columna.max(), 2)
    ]

"""
	Estructura de tabla mas que nada lo visual ya que se realizaran varias tablas
"""
def armar_tabla(datos, anchos):
    #Crea una tabla de ReportLab 
    tabla = Table(datos, colWidths=anchos)
    estilo = TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1F4E79')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 8),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('ALIGN', (0, 0), (0, -1), 'LEFT'),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.HexColor('#F2F6FA')]),
    ])
    tabla.setStyle(estilo)
    return tabla

"""
	Deteccion de outliers devolviendo una lista de listas para ReportLab
	Se modifico la funcion de la entrega anterior para que coincida con los requisitos de ReportLab
"""
def detectar_outliers_multiples(df, columnas):
  
    # Inicializamos la lista de listas con la fila de encabezados
    tabla_outliers = [
        ['Variable Eléctrica', 'Total válidos', 'Anomalías ±2σ', 'Anomalías ±3σ']
    ]

    for col in columnas:
        # Calculo de parametros estadisticos (μ=media) y (σ=desviacion estandar)
        mu = df[col].mean()
        sigma = df[col].std()

        # Creacion de mascaras booleanas
        mascara_2s = (df[col] < mu - 2*sigma) | (df[col] > mu + 2*sigma)
        mascara_3s = (df[col] < mu - 3*sigma) | (df[col] > mu + 3*sigma)

        # Filtrado de datos
        outliers_2s = df[mascara_2s]
        outliers_3s = df[mascara_3s]

        # Agregamos la fila como una lista
        tabla_outliers.append([
            col,
            len(df),
            len(outliers_2s),
            len(outliers_3s)
        ])

    return tabla_outliers

# ----------------------------------------------------------------------
#   FUNCION PRINCIPAL
#   Procesamiento del Excel y generacion del informe PDF
# ----------------------------------------------------------------------

def generar_informe(ruta_excel, ruta_pdf, empresa, auditor):
    """
    Lectura y limpieza de datos
    """
    data = pd.read_excel(ruta_excel, header=16)
    # Seleccion de columnas/variables a analizar
    col_analisis = [
        'Fecha', 'Tiempo (UTC+0)', 'f L1 prom. 10 min [Hz]',
        'U L1 prom. 10 min [V]', 'U L2 prom. 10 min [V]', 'U L3 prom. 10 min [V]',
        'U L12 prom. 10 min [V]', 'U L23 prom. 10 min [V]', 'U L31 prom. 10 min [V]',
        'U2/U1 Σ prom. 10 min [%]',
        'I L1 prom. 10 min [A]', 'I L2 prom. 10 min [A]', 'I L3 prom. 10 min [A]', 'I *N prom. 10 min [A]',
        'I2/I1 Σ prom. 10 min [%]',
        'P Σ prom. 10 min [kW]', 'Q1 Σ prom. 10 min [kvar]', 'S Σ prom. 10 min [kVA]',
        'EP+ Σ instant. 10 min [kWh]', 'EQ+ Σ instant. 10 min [kvarh]', 'ES Σ instant. 10 min [kVAh]',
        'PF Σ prom. 10 min [---]', 'cos(φ) Σ prom. 10 min [---]',
        'THD U L1 prom. 10 min [%]', 'THD U L2 prom. 10 min [%]', 'THD U L3 prom. 10 min [%]',
        'THD I L1 prom. 10 min [%]', 'THD I L2 prom. 10 min [%]', 'THD I L3 prom. 10 min [%]',
        'U H 1 L1 prom. 10 min [V]',
        'U H 3 L1 prom. 10 min [V]', 'U H 5 L1 prom. 10 min [V]', 'U H 7 L1 prom. 10 min [V]',
        'U H 9 L1 prom. 10 min [V]', 'U H 11 L1 prom. 10 min [V]', 'U H 13 L1 prom. 10 min [V]',
        'U H 15 L1 prom. 10 min [V]', 'U H 17 L1 prom. 10 min [V]', 'U H 19 L1 prom. 10 min [V]',
        'I H 3 L1 prom. 10 min [A]', 'I H 5 L1 prom. 10 min [A]', 'I H 7 L1 prom. 10 min [A]',
        'I H 9 L1 prom. 10 min [A]', 'I H 11 L1 prom. 10 min [A]', 'I H 13 L1 prom. 10 min [A]',
        'I H 15 L1 prom. 10 min [A]', 'I H 17 L1 prom. 10 min [A]', 'I H 19 L1 prom. 10 min [A]',
        'P L1 prom. 10 min [kW]', 'Q1 L1 prom. 10 min [kvar]', 'PF L1 prom. 10 min [---]',
        'P L2 prom. 10 min [kW]', 'Q1 L2 prom. 10 min [kvar]', 'PF L2 prom. 10 min [---]',
        'P L3 prom. 10 min [kW]', 'Q1 L3 prom. 10 min [kvar]', 'PF L3 prom. 10 min [---]',
        'Sn Σ prom. 10 min [kVA]'
    ]

    data_limpio = data[col_analisis].copy()

    # Se junta fecha y hora en una sola columna
    fechas = pd.to_datetime(data_limpio['Fecha'], errors='coerce').dt.strftime('%Y-%m-%d')
    horas = data_limpio['Tiempo (UTC+0)'].astype(str)
    data_limpio['FechaHora'] = pd.to_datetime(fechas + ' ' + horas, errors='coerce')

    # Limpieza basica de filas vacias o repetidas
    data_limpio = data_limpio.dropna()
    data_limpio = data_limpio.drop_duplicates()

    # Filtro de datos fisicamente imposibles (fuera de rango)
    data_limpio = data_limpio[
        (data_limpio['U L1 prom. 10 min [V]'] > 0) &
        (data_limpio['f L1 prom. 10 min [Hz]'] > 45) & (data_limpio['f L1 prom. 10 min [Hz]'] < 55) &
        (data_limpio['PF Σ prom. 10 min [---]'] >= 0) & (data_limpio['PF Σ prom. 10 min [---]'] <= 1)
    ]

    data_limpio = data_limpio.set_index('FechaHora')
    data_limpio = data_limpio.sort_index()

    # Se crea dos columnas auxiliares para poder agrupar por dia en los graficos necesarios
    dias = {0: 'Lun', 1: 'Mar', 2: 'Mie', 3: 'Jue', 4: 'Vie', 5: 'Sab', 6: 'Dom'}
    data_limpio['dia_semana'] = data_limpio.index.day_of_week.map(dias)
    data_limpio['dia_fecha'] = data_limpio.index.strftime('%d/%m')

    total_filas = len(data_limpio)
    # Como cada dato se tomo cada 10 minutos, para las horas totales
    horas_totales = round((total_filas * 10) / 60, 1)

    columnas_auditoria = [
    'f L1 prom. 10 min [Hz]',
    'U L1 prom. 10 min [V]', 'I L1 prom. 10 min [A]', 'P L1 prom. 10 min [kW]', 'Q1 L1 prom. 10 min [kvar]', 'PF L1 prom. 10 min [---]',
    'U L2 prom. 10 min [V]', 'I L2 prom. 10 min [A]', 'P L2 prom. 10 min [kW]', 'Q1 L2 prom. 10 min [kvar]', 'PF L2 prom. 10 min [---]',
    'U L3 prom. 10 min [V]', 'I L3 prom. 10 min [A]', 'P L3 prom. 10 min [kW]', 'Q1 L3 prom. 10 min [kvar]', 'PF L3 prom. 10 min [---]',
    'Sn Σ prom. 10 min [kVA]', 'P Σ prom. 10 min [kW]', 'Q1 Σ prom. 10 min [kvar]', 'PF Σ prom. 10 min [---]'
    ]
    reporte_outliers = detectar_outliers_multiples(data_limpio, columnas_auditoria)


    """
     EVALUACION de limites (Pasa / No pasa)
    """
    # Tension de fase (EPE Santa Fe: 220 V +-8% -> 202.4 V a 237.6 V, tolerancia 3%)
    u_min = 220.0 * 0.92  # 202.4 V
    u_max = 220.0 * 1.08  # 237.6 V
    fuera_u = data_limpio[(data_limpio['U L1 prom. 10 min [V]'] < u_min) | (data_limpio['U L1 prom. 10 min [V]'] > u_max) |
                          (data_limpio['U L2 prom. 10 min [V]'] < u_min) | (data_limpio['U L2 prom. 10 min [V]'] > u_max) |
                          (data_limpio['U L3 prom. 10 min [V]'] < u_min) | (data_limpio['U L3 prom. 10 min [V]'] > u_max)]
    #Se saca porcentaje cantidad afura tension / todos los datos
    pct_u = round((len(fuera_u) / total_filas) * 100, 2)
    est_u = "PASA" if pct_u <= 3.0 else "NO PASA"
    print(est_u)

    # -Eventos severos de tension (huecos, sobretensiones e interrupciones)-
    #Se considera hueco de tension si es menor al 10% de la tension nominal
    #Se considera sobretension si la tension supera 10% de la nominal
    #Considerammos interrrupcion si es menor a 11 [V]
    hue = 220 - (220 * 0.1) # 198 V
    sob = 220 + (220 * 0.1) # 242 V
    inte = 11
    huecos = int(((data_limpio['U L1 prom. 10 min [V]'] < hue) | (data_limpio['U L2 prom. 10 min [V]'] < hue) | (data_limpio['U L3 prom. 10 min [V]'] < hue)).sum())
    sobret = int(((data_limpio['U L1 prom. 10 min [V]'] > sob) | (data_limpio['U L2 prom. 10 min [V]'] > sob) | (data_limpio['U L3 prom. 10 min [V]'] > sob)).sum())
    interr = int(((data_limpio['U L1 prom. 10 min [V]'] < inte)  | (data_limpio['U L2 prom. 10 min [V]'] < inte)  | (data_limpio['U L3 prom. 10 min [V]'] < inte)).sum())
    
    # Frecuencia (SADI / CAMMESA: 49,5 a 50,5 Hz)
    # 50 Hz ± 0,5 Hz
    fuera_f = data_limpio[(data_limpio['f L1 prom. 10 min [Hz]'] < 49.5) | (data_limpio['f L1 prom. 10 min [Hz]'] > 50.5)]
    pct_f = round((len(fuera_f) / total_filas) * 100, 2)
    est_f = "PASA" if len(fuera_f) == 0 else "NO PASA"
    print(est_f)
    
    # Desequilibrio de tension U2/U1 (EN 50160: <= 2%)
    fuera_u2 = data_limpio[data_limpio['U2/U1 Σ prom. 10 min [%]'] > 2.0]
    pct_u2 = round((len(fuera_u2) / total_filas) * 100, 2)
    est_u2 = "PASA" if pct_u2 <= 5.0 else "NO PASA"
    print(est_u2)
    
    #THD tension (IEC 61000-2-2: <= 8%)
    fuera_thdu = data_limpio[(data_limpio['THD U L1 prom. 10 min [%]'] > 8.0) |
                    (data_limpio['THD U L2 prom. 10 min [%]'] > 8.0) |
                    (data_limpio['THD U L3 prom. 10 min [%]'] > 8.0)]
    pct_thdu = round((len(fuera_thdu) / total_filas) * 100, 2)
    est_thdu = "PASA" if pct_thdu <= 5.0 else "NO PASA"
    print(est_thdu)

    #THD corriente (IEEE 519 ref: <= 15%)
    fuera_thdi = data_limpio[(data_limpio['THD I L1 prom. 10 min [%]'] > 15.0) |
                    (data_limpio['THD I L2 prom. 10 min [%]'] > 15.0) |
                    (data_limpio['THD I L3 prom. 10 min [%]'] > 15.0)]
    pct_thdi = round((len(fuera_thdi) / total_filas) * 100, 2)
    #si ocurre muy pocas veces no es un problema a solucionar por lo tanto si ocurre menos de 5% es normal
    est_thdi = "PASA" if pct_thdi <= 5.0 else "NO PASA"
    print(est_thdi)

    #Desequilibrio de corriente I2/I1 (<= 10%)
    fuera_i2 = data_limpio[data_limpio['I2/I1 Σ prom. 10 min [%]'] > 10.0]
    pct_i2 = round((len(fuera_i2) / total_filas) * 100, 2)
    est_i2 = "PASA" if pct_i2 <= 5.0 else "NO PASA"
    print(est_i2)

    #Factor de potencia (EPE Santa Fe: >= 0.95 inductivo)
    fuera_pf = data_limpio[data_limpio['PF Σ prom. 10 min [---]'] < 0.95]
    pct_pf = round((len(fuera_pf) / total_filas) * 100, 2)
    horas_pf = round((len(fuera_pf) * 10) / 60, 1)
    est_pf = "PASA" if len(fuera_pf) == 0 else "NO PASA"
    print(est_pf)

    fuera_cos = data_limpio[data_limpio['cos(φ) Σ prom. 10 min [---]'] < 0.95]
    pct_cos = round((len(fuera_cos) / total_filas) * 100, 2)
    horas_cos = round((len(fuera_cos) * 10) / 60, 1)
    print(horas_cos)

    #Se cuenta si hubo intervalos capacitivos (potencia reactiva Q1 negativa)
    cant_capacitivo = int((data_limpio['Q1 Σ prom. 10 min [kvar]'] < 0).sum())
    print(cant_capacitivo)

    """
     GENERACION DE GRAFICOS -> se guardan como PNG y al final se borran
    """
    carpeta_salida = os.path.dirname(ruta_pdf)
    if carpeta_salida == "":
        carpeta_salida = "."

    #Se guardan temporalmente las imagenes (son 7 graficos), de esta manera:

    img_tension = os.path.join(carpeta_salida, "temp_tension.png")
    img_potencia = os.path.join(carpeta_salida, "temp_potencia.png")
    img_corrientes = os.path.join(carpeta_salida, "temp_corrientes.png")
    img_pf = os.path.join(carpeta_salida, "temp_pf.png")
    img_armonicos = os.path.join(carpeta_salida, "temp_armonicos.png")
    img_control_3s = os.path.join(carpeta_salida, "temp_control_3s.png")
    img_histograma = os.path.join(carpeta_salida, "temp_histograma.png")
    
    #Grafico 1: distribucion diaria de tension Boxplot
    #---------------------------------------------------------
    fig, ax = plt.subplots(figsize=(10, 4))
    sns.boxplot(data=data_limpio,x='dia_fecha',y='U L1 prom. 10 min [V]', ax=ax) 
    ax.set_title('Distribucion Diaria de Tension - Fase L1')
    ax.set_ylabel('Tension L1 [V]')
    ax.set_xlabel('')
    ax.grid(True, alpha=0.3)

    plt.tight_layout()
    plt.savefig(img_tension, dpi=130)
    plt.close()

    # Grafico 2: Potencia activa consumida por dia
    #---------------------------------------------
    ig, ax = plt.subplots(figsize=(10, 4))

    orden_dias = ['Lun', 'Mar', 'Mie', 'Jue', 'Vie', 'Sab', 'Dom']

    sns.boxplot(data=data_limpio,x='dia_semana',y='P Σ prom. 10 min [kW]',order=orden_dias,ax=ax,color='Pink')

    ax.set_title('Distribucion de Potencia Activa por dia de la semana')
    ax.set_xlabel('Dia de la semana')
    ax.set_ylabel('Potencia Activa [kW]')
    ax.grid(True, alpha=0.3)

    plt.tight_layout()
    plt.savefig(img_potencia, dpi=130)
    plt.close()

    # Graficos 3: Corrientes por fase boxplot I + Barras de promedio diario I
    #---------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10, 4))
    columnas_i = ['I L1 prom. 10 min [A]', 'I L2 prom. 10 min [A]', 'I L3 prom. 10 min [A]']
    sns.boxplot(data=data_limpio[columnas_i], ax=ax1)
    ax1.set_xticks([0, 1, 2])
    ax1.set_xticklabels(['Fase L1', 'Fase L2', 'Fase L3'])
    ax1.set_title('Distribucion de Corriente por Fase')
    ax1.set_ylabel('Corriente [A]')
    ax1.grid(True, alpha=0.3)

    prom_i = data_limpio.groupby('dia_fecha', sort=False)[['I L1 prom. 10 min [A]', 'I L2 prom. 10 min [A]', 'I L3 prom. 10 min [A]']].mean()
    x = np.arange(len(prom_i))
    ancho = 0.25
    ax2.bar(x - ancho, prom_i['I L1 prom. 10 min [A]'], width=ancho, label='I L1')
    ax2.bar(x,         prom_i['I L2 prom. 10 min [A]'], width=ancho, label='I L2')
    ax2.bar(x + ancho, prom_i['I L3 prom. 10 min [A]'], width=ancho, label='I L3')
    ax2.set_xticks(x)
    ax2.set_xticklabels(prom_i.index, fontsize=8)
    ax2.set_title('Corriente Promedio Diaria por Fase')
    ax2.set_ylabel('Corriente [A]')
    ax2.grid(True, alpha=0.3)
    ax2.legend(fontsize=8)
    plt.tight_layout()
    plt.savefig(img_corrientes, dpi=130)
    plt.close()

    #Grafico 4: Factor de Potencia --> PF y cos(φ)
    #----------------------------------------------
    fig, ax = plt.subplots(figsize=(10, 4))
    pf = data_limpio['PF Σ prom. 10 min [---]']
    cosphi = data_limpio['cos(φ) Σ prom. 10 min [---]']
    ax.plot(data_limpio.index, pf, label='PF Total', linewidth=1, color='green')
    ax.plot(data_limpio.index, cosphi, label='cos(phi) Total', linewidth=1, color='blue', alpha=0.7)
    ax.axhline(0.95, color='red', linestyle='--', label='Limite 0,95')
    ax.fill_between(data_limpio.index, pf, 0.95, where=(pf < 0.95), color='red', alpha=0.2, label='Debajo de 0,95')
    ax.set_title('Evolucion del Factor de Potencia (PF) y cos(phi)')
    ax.set_ylabel('Factor de Potencia')
    ax.grid(True, alpha=0.3)
    ax.legend(loc='lower right', ncol=2, fontsize=8)
    ax.xaxis.set_major_formatter(mdates.DateFormatter('%d/%m'))
    plt.tight_layout()
    plt.savefig(img_pf, dpi=130)
    plt.close()

    #Grafico 5: Espectro de Armonicos Barras P95 para H3 a H19 impares
    #---------------------------------------------------------------------
    ordenes = [3, 5, 7, 9, 11, 13, 15, 17, 19]
    etiquetas_h = []
    u_p95 = []
    i_p95 = []
    for h in ordenes:
        etiquetas_h.append('H' + str(h))
        u_p95.append(data_limpio[f'U H {h} L1 prom. 10 min [V]'].quantile(0.95))
        i_p95.append(data_limpio[f'I H {h} L1 prom. 10 min [A]'].quantile(0.95))

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10, 3.8))
    ax1.bar(etiquetas_h, u_p95, color='indianred')
    ax1.set_title('Espectro Armonicos de Tension (L1 - P95)')
    ax1.set_ylabel('Tension [V]')
    ax1.grid(True, alpha=0.3)

    ax2.bar(etiquetas_h, i_p95, color='mediumpurple')
    ax2.set_title('Espectro Armonicos de Corriente (L1 - P95)')
    ax2.set_ylabel('Corriente [A]')
    ax2.grid(True, alpha=0.3)
    plt.tight_layout()
    plt.savefig(img_armonicos, dpi=130)
    plt.close()

    # Grafico 6: Control temporal  ±3σ - FP
    #----------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(10, 4))

    serie_pf = data_limpio['PF Σ prom. 10 min [---]']
    mu_pf = serie_pf.mean()
    sig_pf = serie_pf.std()
    sup_pf = mu_pf + 3 * sig_pf
    inf_pf = mu_pf - 3 * sig_pf
    desv_pf = serie_pf[(serie_pf > sup_pf) | (serie_pf < inf_pf)]

    ax.plot(data_limpio.index, serie_pf, linewidth=1, color='#1F4E79', label='Medición')
    ax.axhline(mu_pf, color='green', linewidth=1, label=f'Media ({mu_pf:.2f})')
    ax.axhline(sup_pf, color='red', linestyle='--', linewidth=1, label=f'±3σ ({inf_pf:.2f} / {sup_pf:.2f})')
    ax.axhline(inf_pf, color='red', linestyle='--', linewidth=1)
    ax.scatter(desv_pf.index, desv_pf, color='red', s=22, zorder=5, label=f'Desvíos ({len(desv_pf)})')

    ax.set_title('Control Temporal ±3σ - FP')
    ax.set_ylabel('Factor de Potencia (PF)')
    ax.grid(True, alpha=0.3)
    ax.legend(loc='lower right', ncol=4, fontsize=8)
    ax.xaxis.set_major_formatter(mdates.DateFormatter('%d/%m'))

    plt.tight_layout()
    plt.savefig(img_control_3s, dpi=130)
    plt.close()


    # Grafico 7: Histogramas con curva de Gauss (usando formula con numpy)
    #---------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10, 3.8))

    #Izquierda: Tension L1
    d1 = data_limpio['U L1 prom. 10 min [V]']
    m1, s1 = d1.mean(), d1.std()
    x1 = np.linspace(d1.min(), d1.max(), 200)
    gauss1 = (1 / (s1 * np.sqrt(2 * np.pi))) * np.exp(-0.5 * ((x1 - m1) / s1) ** 2)
    ax1.hist(d1, bins=25, density=True, color='#6baed6', edgecolor='black', alpha=0.7, label='Datos')
    ax1.plot(x1, gauss1, color='red', linewidth=2, label='Curva de Gauss')
    ax1.set_title('Histograma Tension L1', fontsize=10)
    ax1.set_xlabel('Tension [V]')
    ax1.set_ylabel('Densidad')
    ax1.grid(True, alpha=0.3)
    ax1.legend(fontsize=8)

    #Derecha: Potencia Activa Total
    d2 = data_limpio['P Σ prom. 10 min [kW]']
    m2, s2 = d2.mean(), d2.std()
    x2 = np.linspace(d2.min(), d2.max(), 200)
    gauss2 = (1 / (s2 * np.sqrt(2 * np.pi))) * np.exp(-0.5 * ((x2 - m2) / s2) ** 2)
    ax2.hist(d2, bins=25, density=True, color='#6baed6', edgecolor='black', alpha=0.7, label='Datos')
    ax2.plot(x2, gauss2, color='red', linewidth=2, label='Curva de Gauss')
    ax2.set_title('Histograma Potencia Activa', fontsize=10)
    ax2.set_xlabel('Potencia [kW]')
    ax2.set_ylabel('Densidad')
    ax2.grid(True, alpha=0.3)
    ax2.legend(fontsize=8)

    plt.tight_layout()
    plt.savefig(img_histograma, dpi=130)
    plt.close()

    """
    -------ARMADO DEL PDF------
    """
    doc = SimpleDocTemplate(
        ruta_pdf,
        pagesize=A4,
        rightMargin=1.8*cm,
        leftMargin=1.8*cm,
        topMargin=1.8*cm,
        bottomMargin=1.8*cm
    )
    estilos = getSampleStyleSheet()
    # Aca vamos colocando en orden todo lo que va al PDF
    elementos = []  

    #Logo lateral izquierdo
    #Puede salir un problema con el logo, en caso de que ocurra simplemente se debe cambiar "logo.png" por
    #la direccion de la carpeda donde esta el .png ej; "C:\Users\Escritorio\Proyecto\logo.png"

    logo = Image("logo.png", width=3 * cm, height=3 * cm, kind="proportional")
    espacio = Paragraph("", ParagraphStyle("EspacioDerecha",parent=estilos["Normal"],fontSize=9,alignment=TA_RIGHT))
    #Encabezado: Se genera una tabla con extremo izquierdo el logo y el derecho un espacio en blanco
    encabezado = Table([[logo, espacio]], colWidths=[doc.width * 0.5, doc.width * 0.5])
    elementos.append(encabezado)
    elementos.append(Spacer(1, 0.5 * cm))


    # Titulo principal
    elementos.append(Paragraph("INFORME DE CALIDAD DE ENERGÍA ELÉCTRICA", estilos['Title']))
    elementos.append(Paragraph(
        f"<b>Empresa:</b> {empresa}<br/>"
        f"<b>Auditor:</b> {auditor}<br/>"
        f"<b>Registros:</b> {total_filas} intervalos de 10 min ({horas_totales} horas)",
        estilos['Normal']
    ))
    elementos.append(Spacer(1, 0.2*cm))

    # --- SECCION 1: resumen PASA / NO PASA ---
    elementos.append(Paragraph("1. Resumen de Evaluación (PASA / NO PASA)", estilos['Heading2']))
    datos_resumen = [
        ["Origen", "Parámetro", "Normativa", "Límite", "Fuera de límite", "Estado"],
        ["Red", "Tensión de Fase", "EPE Santa Fe", "202,4 - 237,6 V (<=3%)", f"{pct_u}%", est_u],
        ["Red", "Frecuencia", "SADI / CAMMESA", "49,5 - 50,5 Hz", f"{pct_f}%", est_f],
        ["Red", "Deseq. Tensión (U2/U1)", "EN 50160", "<= 2,0%", f"{pct_u2}%", est_u2],
        ["Red / Planta", "THD Tensión", "IEC 61000-2-2", "<= 8,0%", f"{pct_thdu}%", est_thdu],
        ["Planta", "THD Corriente", "IEEE 519", "<= 15,0%", f"{pct_thdi}%", est_thdi],
        ["Planta", "Deseq. Corriente (I2/I1)", "IEC / IEEE", "<= 10,0%", f"{pct_i2}%", est_i2],
        ["Planta", "Factor de Potencia", "EPE Santa Fe", ">= 0,95", f"{pct_pf}%", est_pf],
    ]
    elementos.append(armar_tabla(datos_resumen, [2.1*cm, 3.6*cm, 2.8*cm, 3.4*cm, 2.8*cm, 2.1*cm]))
    elementos.append(Spacer(1, 0.2*cm))
    elementos.append(Paragraph("(*) Fuera de límite:representa la proporción de intervalos de 10 minutos, sobre el total registrado, en los que no se cumplió el valor exigido por la norma.", estilos['Normal']))
    elementos.append(Spacer(1, 0.4*cm))

    # --- SECCION 2: Parametros de red ---
    elementos.append(Paragraph("2. Parámetros de Red", estilos['Heading2']))
    datos_red = [
        ["Parámetro", "Mínimo", "Promedio", "P95", "Máximo"],
        ["Tensión Fase L1 [V]"] + estadisticas(data_limpio['U L1 prom. 10 min [V]']),
        ["Tensión Fase L2 [V]"] + estadisticas(data_limpio['U L2 prom. 10 min [V]']),
        ["Tensión Fase L3 [V]"] + estadisticas(data_limpio['U L3 prom. 10 min [V]']),
        ["Frecuencia L1 [Hz]"] + estadisticas(data_limpio['f L1 prom. 10 min [Hz]']),
        ["Desequilibrio U2/U1 [%]"] + estadisticas(data_limpio['U2/U1 Σ prom. 10 min [%]']),
    ]
    elementos.append(armar_tabla(datos_red, [5.6*cm, 2.8*cm, 2.8*cm, 2.8*cm, 2.8*cm]))
    elementos.append(Spacer(1, 0.1*cm))

    datos_eventos = [
        [ "Huecos (<198 V)", "Sobretensiones (>242 V)", "Interrupciones (<11 V)"],
        [ huecos, sobret, interr]
    ]
    elementos.append(armar_tabla(datos_eventos, [5.6*cm, 5.6*cm, 5.6*cm]))
    elementos.append(Spacer(1, 0.1*cm))
    elementos.append(Image(img_tension, width=16.5*cm, height=6.6*cm))
    elementos.append(PageBreak())

    # --- SECCION 3: Analisis de caga ---
    elementos.append(Paragraph("3. Análisis de Cargas", estilos['Heading2']))

    fecha_pmax = data_limpio['P Σ prom. 10 min [kW]'].idxmax()
    p_max = round(data_limpio.loc[fecha_pmax, 'P Σ prom. 10 min [kW]'], 2)
    s_max = round(data_limpio['S Σ prom. 10 min [kVA]'].max(), 2)
    ep_tot = round(data_limpio['EP+ Σ instant. 10 min [kWh]'].max() - data_limpio['EP+ Σ instant. 10 min [kWh]'].min(), 1)
    eq_tot = round(data_limpio['EQ+ Σ instant. 10 min [kvarh]'].max() - data_limpio['EQ+ Σ instant. 10 min [kvarh]'].min(), 1)
    es_tot = round(data_limpio['ES Σ instant. 10 min [kVAh]'].max() - data_limpio['ES Σ instant. 10 min [kVAh]'].min(), 1)

    datos_demanda = [
        ["Demanda Max P", "Fecha / Hora Pico", "Demanda Max S", "Energia Activa", "Energia Reactiva", "Energia Aparente"],
        [f"{p_max} kW", fecha_pmax.strftime('%d/%m %H:%M'), f"{s_max} kVA", f"{ep_tot} kWh", f"{eq_tot} kvarh", f"{es_tot} kVAh"]
    ]
    elementos.append(armar_tabla(datos_demanda, [2.7*cm, 2.9*cm, 2.8*cm, 2.8*cm, 2.8*cm, 2.8*cm]))
    elementos.append(Spacer(1, 0.25*cm))

    datos_cargas = [
        ["Parametro", "Minimo", "Promedio", "P95", "Maximo"],
        ["Potencia Activa P [kW]"] + estadisticas(data_limpio['P Σ prom. 10 min [kW]']),
        ["Potencia Reactiva Q1 [kvar]"] + estadisticas(data_limpio['Q1 Σ prom. 10 min [kvar]']),
        ["Potencia Aparente S [kVA]"] + estadisticas(data_limpio['S Σ prom. 10 min [kVA]']),
        ["Corriente Fase L1 [A]"] + estadisticas(data_limpio['I L1 prom. 10 min [A]']),
        ["Corriente Fase L2 [A]"] + estadisticas(data_limpio['I L2 prom. 10 min [A]']),
        ["Corriente Fase L3 [A]"] + estadisticas(data_limpio['I L3 prom. 10 min [A]']),
        ["Corriente Neutro I*N [A]"] + estadisticas(data_limpio['I *N prom. 10 min [A]']),
        ["Desequilibrio I2/I1 [%]"] + estadisticas(data_limpio['I2/I1 Σ prom. 10 min [%]']),
    ]
    elementos.append(armar_tabla(datos_cargas, [5.6*cm, 2.8*cm, 2.8*cm, 2.8*cm, 2.8*cm]))
    elementos.append(Spacer(1, 0.3*cm))
    elementos.append(Image(img_potencia, width=16.5*cm, height=6.6*cm))
    elementos.append(Spacer(1, 0.3*cm))
    elementos.append(Image(img_corrientes, width=16.5*cm, height=6.6*cm))
    elementos.append(PageBreak())

    # --- SECCION 4: FP ---
    elementos.append(Paragraph("4. Factor de Potencia", estilos['Heading2']))
    datos_pf = [
        ["Parámetro", "Mínimo", "Promedio", "P95", "Máximo"],
        ["Factor de Potencia (PF)"] + estadisticas(data_limpio['PF Σ prom. 10 min [---]']),
        ["cos(phi)"] + estadisticas(data_limpio['cos(φ) Σ prom. 10 min [---]']),
    ]
    elementos.append(armar_tabla(datos_pf, [5.6*cm, 2.8*cm, 2.8*cm, 2.8*cm, 2.8*cm]))
    elementos.append(Spacer(1, 0.25*cm))

    datos_pf_lim = [
        ["PF < 0,95 (horas / %)", "cos(phi) < 0,95 (horas / %)", "Intervalos Capacitivos (Q1 < 0)"],
        [f"{horas_pf} hs ({pct_pf}%)", f"{horas_cos} hs ({pct_cos}%)", cant_capacitivo]
    ]
    elementos.append(armar_tabla(datos_pf_lim, [5.6*cm, 5.6*cm, 5.6*cm]))
    elementos.append(Spacer(1, 0.3*cm))
    elementos.append(Image(img_pf, width=16.5*cm, height=6.6*cm))
    elementos.append(Spacer(1, 0.4*cm))

    # --- SECCION 5: Armonicos ---
    elementos.append(Paragraph("5. Análisis de Armónicos", estilos['Heading2']))
    datos_thd = [
        ["Parámetro THD", "Mínimo", "Promedio", "P95", "Máximo"],
        ["THD U L1 [%]"] + estadisticas(data_limpio['THD U L1 prom. 10 min [%]']),
        ["THD U L2 [%]"] + estadisticas(data_limpio['THD U L2 prom. 10 min [%]']),
        ["THD U L3 [%]"] + estadisticas(data_limpio['THD U L3 prom. 10 min [%]']),
        ["THD I L1 [%]"] + estadisticas(data_limpio['THD I L1 prom. 10 min [%]']),
        ["THD I L2 [%]"] + estadisticas(data_limpio['THD I L2 prom. 10 min [%]']),
        ["THD I L3 [%]"] + estadisticas(data_limpio['THD I L3 prom. 10 min [%]']),
    ]
    elementos.append(armar_tabla(datos_thd, [5.6*cm, 2.8*cm, 2.8*cm, 2.8*cm, 2.8*cm]))
    elementos.append(Spacer(1, 0.25*cm))

    # Armonicos individuales dominantes (3, 5, 7, 11, 13) y correlacion U vs I
    datos_arm = [["Armónico (L1)", "U P95 [V]", "% sobre H1", "I P95 [A]", "Corr. U-I", "Origen Estimado"]]
    u_h1_prom = data_limpio['U H 1 L1 prom. 10 min [V]'].mean()
    for h in [3, 5, 7, 11, 13]:
        u_col = data_limpio[f'U H {h} L1 prom. 10 min [V]']
        i_col = data_limpio[f'I H {h} L1 prom. 10 min [A]']
        up95 = round(u_col.quantile(0.95), 2)
        ip95 = round(i_col.quantile(0.95), 2)
        pct_h1 = round((up95 / u_h1_prom) * 100, 2)
        corr = round(u_col.corr(i_col), 2)

        # Correlacion alta indica que las variaciones vienen de la planta baja de la red
        # se toma criterio mayor a 0,6 origen planta, menor a 0,35 origen Red. Esto es tentativo
        if corr >= 0.60:
            origen = "Planta"
        elif corr <= 0.35:
            origen = "Red"
        else:
            origen = "Mixto (Red + Planta)"

        datos_arm.append([f"H{h}", up95, f"{pct_h1}%", ip95, corr, origen])

    elementos.append(Paragraph("<b>Armonicos importantes y correlacion U vs I</b>", estilos['Normal']))
    elementos.append(Spacer(1, 0.3*cm))
    elementos.append(armar_tabla(datos_arm, [2.6*cm, 2.5*cm, 2.5*cm, 2.5*cm, 2.5*cm, 4.2*cm]))
    elementos.append(Spacer(1, 0.3*cm))
    elementos.append(Paragraph("(*) Corr. U-I indica el coeficiente de correlación entre la tensión y la corriente de cada armónico. Se usa como criterio estadístico orientativo para estimar el origen al no disponerse de ángulos de fase: valores > 0,60 sugieren predominio de la planta, < 0,35 de la red eléctrica y valores intermedios un origen mixto.", estilos['Normal']))
    elementos.append(Image(img_armonicos, width=16.5*cm, height=6.3*cm))
    elementos.append(PageBreak())

    # --- SECCION 6: Anomalias y Analisis estadistico ---
    
    elementos.append(Paragraph("6. Anomalias y Análisis estadístico", estilos['Heading2']))
    elementos.append(Paragraph("Identificación de outliers por reglas de ±2σ y ±3σ. ", estilos['Normal']))
    elementos.append(Spacer(1, 0.2*cm))
    elementos.append(armar_tabla(reporte_outliers, [6.8*cm, 3.2*cm, 3.4*cm, 3.4*cm]))
    elementos.append(Spacer(1, 0.4*cm))
    elementos.append(PageBreak())
    elementos.append(Paragraph("Gráficos de Control Temporal (±3σ)", estilos['Normal']))
    elementos.append(Spacer(1, 0.2*cm))
    elementos.append(Image(img_control_3s, width=16.5*cm, height=6.5*cm))
    elementos.append(Spacer(1, 0.2*cm))
    elementos.append(Paragraph("Análisis de Dispersión vs. Distribución Normal (Gauss)", estilos['Normal']))
    elementos.append(Spacer(1, 0.2*cm))
    elementos.append(Image(img_histograma, width=16.5*cm, height=6.3*cm))
    elementos.append(PageBreak())

    #--- Criterios ----
    elementos.append(Paragraph("Criterio y Normativas", estilos['Heading2']))
    elementos.append(Spacer(1, 0.2*cm))
    elementos.append(Paragraph("<b>Calidad de Tensión </b>", estilos['Normal']))
    elementos.append(Spacer(1, 0.2*cm))
    elementos.append(Paragraph("<b> - Tensión de fase - EPESF Santa Fe: </b>220 V ±8%, tolerado hasta un 3% del tiempo fuera del rango.", estilos['Normal']))
    elementos.append(Spacer(1, 0.2*cm))
    elementos.append(Paragraph("<b> - Frecunecia - SADI/CAMMESA: </b>50 HZ ±0,5 Hz.", estilos['Normal']))
    elementos.append(Spacer(1, 0.2*cm))
    elementos.append(Paragraph("<b>  - THD de Tensión - IEC 61000-2-2: </b><= 8%, tolerancia  hasta un 5% del tiempo por encima.", estilos['Normal']))
    elementos.append(Spacer(1, 0.2*cm))
    elementos.append(Paragraph("<b> - Armonicos individuales de Tensión - IEC 61000-2-2: </b> H3-H7 <= 5%, H5 <= 6%, respecto a la fundamental .", estilos['Normal']))


    elementos.append(Spacer(1, 0.2*cm))
    elementos.append(Paragraph("<b>Calidad de Corriente </b>", estilos['Normal']))
    elementos.append(Spacer(1, 0.2*cm))
    elementos.append(Paragraph("<b> - THD de Corriente - IEE 519: </b><= 15% (valor de referencia)", estilos['Normal']))
    elementos.append(Spacer(1, 0.2*cm))
    elementos.append(Paragraph("<b> - Desequilibrio de corrientes (I2/I1) - Criterio IEC/IEEE: </b><= 10%.", estilos['Normal']))
    elementos.append(Spacer(1, 0.2*cm))
    elementos.append(Paragraph("<b> - Factor de Potencia (PF) - Reglamento EPE Santa Fe: </b>>= 95%..", estilos['Normal']))
    elementos.append(Spacer(1, 0.2*cm))

    #Sengenera el archivo PDF 
    doc.build(elementos)

    # Borro las 7 imagenes PNG temporales para no dejar archivos
    for img in [img_tension, img_potencia, img_corrientes, img_pf, img_armonicos, img_control_3s, img_histograma]:
            if os.path.exists(img):
                os.remove(img)


# ----------------------------------------------------------------------
#  INTERFAZ GRAFICA TKINTER
# ----------------------------------------------------------------------


def buscar_excel():
	#Se abre una ventana para seleccionar el tipo de archivo
    archivo = filedialog.askopenfilename(
        title="Seleccionar Excel a analizar",
        filetypes=[("Excel", "*.xlsx *.xls")]
    )
    #Por si el usuario le da a cancelar
    if archivo:
        caja_excel.delete(0, tk.END)
        caja_excel.insert(0, archivo)

def elegir_pdf():
    archivo = filedialog.asksaveasfilename(
        title="Guardar informe como...",
        defaultextension=".pdf",
        initialfile="Informe_Calidad_Energia.pdf",
        filetypes=[("PDF", "*.pdf")]
    )
    if archivo:
        caja_pdf.delete(0, tk.END)
        caja_pdf.insert(0, archivo)

def boton_generar():
    ruta_excel = caja_excel.get()
    ruta_pdf = caja_pdf.get()
    empresa =  caja_Em.get()
    auditor = caja_Au.get()

    #En caso de que no completen los datos (*)
    if empresa == "":
        empresa = "Nombre de la Empresa"
    if auditor == "":
        auditor = "Nombre del auditor"

    #En caso de darle al boton si datos o errores
    if ruta_excel == "" or ruta_pdf == "":
        messagebox.showwarning("Atención", "No se eligio el archivo Excel y donde guardar el PDF")
        return

    try:
        generar_informe(ruta_excel, ruta_pdf, empresa, auditor)
        messagebox.showinfo("Listo", "El informe PDF se generó correctamente.")
    except Exception as e:
        messagebox.showerror("Error", "No se pudo generar el informe:\n" + str(e))


# Ventana principal
ventana = tk.Tk()
ventana.title("Harmonia")
ventana.geometry("560x280")
#Puede salir un problema con el logo, en caso de que ocurra simplemente se debe cambiar "logo.ico" por
# la direccion de la carpeda donde esta el .ico ej; "C:\Users\Escritorio\Proyecto\logo.ico"
ventana.iconbitmap("logo.ico")
#Genera un titulo
tk.Label(ventana, text="Generador de Informe - Calidad de Energía", font=("Arial", 12, "bold")).pack(pady=10)

# Fila para elegir Excel o caja_excel
fila1 = tk.Frame(ventana)
fila1.pack(pady=5)
tk.Label(fila1, text="Archivo Excel:").pack(side="left")
caja_excel = tk.Entry(fila1, width=40)
caja_excel.pack(side="left", padx=5)
tk.Button(fila1, text="Buscar", command=buscar_excel).pack(side="left")

# Fila para elegir donde guardar el PDF
fila2 = tk.Frame(ventana)
fila2.pack(pady=5)
tk.Label(fila2, text="Guardar PDF en:").pack(side="left")
caja_pdf = tk.Entry(fila2, width=40)
caja_pdf.pack(side="left", padx=5)
tk.Button(fila2, text="Buscar", command=elegir_pdf).pack(side="left")

#Fila nombre empresa y Auditor
fila3 = tk.Frame(ventana)
fila3.pack(pady=1)
tk.Label(fila3, text="Empresa(*):").pack(side="left")
caja_Em = tk.Entry(fila3, width=20)
caja_Em.pack(side="left", padx=1)

tk.Label(fila3, text="Auditor(*):").pack(side="left")
caja_Au = tk.Entry(fila3, width=20)
caja_Au.pack(side="left", padx=1)

fila4 = tk.Frame(ventana)
fila4.pack(pady=5)
tk.Label(fila4, text="(*) No es necesario completar estas celdas", fg="red").pack()

# Boton de guardado pdf
tk.Button(ventana, text="Generar Informe PDF", command=boton_generar, bg="#33803E", fg="white", font=("Arial", 10, "bold"), height=2, width=22).pack(pady=20)


ventana.mainloop()