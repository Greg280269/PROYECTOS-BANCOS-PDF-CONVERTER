import pdfplumber
import pandas as pd
import concurrent.futures
import multiprocessing
import time
import re

def _extraer_campo(rest, patron):
    """Extrae un campo según patrón regex y retorna (valor, resto)."""
    match = re.search(patron, rest)
    if match:
        return match.group(1), rest[:match.start()].strip()
    return "", rest

def _procesar_campos_derechos(rest):
    """Extrae campos de derecha a izquierda: origen, hora, num_op, suc, lugar."""
    origen, rest = _extraer_campo(rest, r'\s([A-Za-z0-9]{6})$')
    hora, rest = _extraer_campo(rest, r'\s(\d{2}:\d{2})$')
    num_op, rest = _extraer_campo(rest, r'\s(\d{6})$')
    suc, rest = _extraer_campo(rest, r'\s(\d{3}-\d{3}|-)$')
    
    lugar, desc = _extraer_campo(rest, r'\s([A-Z]{3})$')
    if not lugar:
        desc = rest
    
    return origen, hora, num_op, suc, lugar, desc

def _convertir_monto(amount_str):
    """Convierte string de monto a float, manejando negativo."""
    amount_str = amount_str.replace(',', '')
    if amount_str.endswith('-'):
        return float('-' + amount_str[:-1])
    return float(amount_str)

def procesar_pagina(args):
    pdf_path, numero_pagina = args
    filas_pagina = []
    
    try:
        with pdfplumber.open(pdf_path) as pdf:
            pagina = pdf.pages[numero_pagina]
            texto = pagina.extract_text(x_tolerance=2)
            
            if not texto:
                return None
                
            for linea in texto.split('\n'):
                linea = re.sub(r'(\d+),\s+(\d+)', r'\1,\2', linea)
                
                if not re.match(r'^\d{2}-\d{2}\s', linea):
                    continue
                    
                fecha = linea[:5]
                rest = linea[6:].strip()
                
                match = re.search(r'\s+(\d{4})\s*([\d,]*\.\d{2}-?)\s+([\d,]*\.\d{2})$', rest)
                if not match:
                    continue
                    
                tipo = match.group(1)
                amount_str = match.group(2)
                balance_str = match.group(3)
                rest = rest[:match.start()].strip()
                
                origen, hora, num_op, suc, lugar, desc = _procesar_campos_derechos(rest)
                amount = _convertir_monto(amount_str)
                balance = float(balance_str.replace(',', ''))
                
                filas_pagina.append([fecha, desc, lugar, suc, num_op, hora, origen, tipo, "", amount, balance])
                
    except Exception as e:
        print(f"Error procesando la página {numero_pagina + 1}: {e}")
        return None
        
    if filas_pagina:
        return pd.DataFrame(filas_pagina)
    return None

if __name__ == '__main__':
    # --- CONFIGURACIÓN ---
    archivo_pdf = "HOJA1 EECC BCP CTACTE NOV.pdf"
    archivo_salida = "EECC_BCP_Consolidado.xlsx"
    
    print("Iniciando lectura y conteo de páginas...")
    inicio_tiempo = time.time()
    
    with pdfplumber.open(archivo_pdf) as pdf:
        total_paginas = len(pdf.pages)
    
    # --- EXCLUSIÓN DE LA ÚLTIMA PÁGINA ---
    # Restamos 1 al total de páginas para ignorar la información basura del final
    paginas_a_procesar = total_paginas - 1
    
    argumentos = [(archivo_pdf, i) for i in range(paginas_a_procesar)]
    lista_dfs = []
    
    # Multiplexing para procesar a máxima velocidad
    nucleos_usar = max(1, multiprocessing.cpu_count() - 1)
    print(f"Se procesarán {paginas_a_procesar} páginas (se omitió la última). Usando {nucleos_usar} núcleos...")
    
    with concurrent.futures.ProcessPoolExecutor(max_workers=nucleos_usar) as executor:
        resultados = executor.map(procesar_pagina, argumentos)
        
        for i, df in enumerate(resultados):
            if df is not None:
                lista_dfs.append(df)
            if (i + 1) % 100 == 0:
                print(f"Procesadas {i + 1} de {paginas_a_procesar} páginas...")
    
    # --- CONSOLIDACIÓN ---
    if lista_dfs:
        print("\nUniendo tablas y generando Excel...")
        df_consolidado = pd.concat(lista_dfs, ignore_index=True)
        df_consolidado.to_excel(archivo_salida, index=False, header=False)
        
        tiempo_total = round(time.time() - inicio_tiempo, 2)
        print(f"¡Éxito! Archivo guardado como '{archivo_salida}'. Tiempo récord: {tiempo_total} segundos.")
    else:
        print("\nNo se encontraron datos válidos.")