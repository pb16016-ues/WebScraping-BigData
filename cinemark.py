import requests
from datetime import datetime
from openpyxl import Workbook
"""
 ----------------------------------------------------------------------
 1. Funciones para obtener datos desde la API de Cinemark
 ----------------------------------------------------------------------
"""
def obtener_cines():
    url = "https://api.cinemarkca.com/api/vista/data/theatres"  
    respuesta = requests.get(url, timeout=30)   
    respuesta.raise_for_status()                
    return respuesta.json()                     

def obtener_cartelera(cine_id):
    url = f"https://api.cinemarkca.com/api/vista/data/billboard?cinema_id={cine_id}"
    respuesta = requests.get(url, timeout=30)
    respuesta.raise_for_status()
    return respuesta.json()

"""
 ----------------------------------------------------------------------
 2. Funciones de limpieza y procesamiento de datos
 ----------------------------------------------------------------------
"""
def limpiar_teatro_y_pais(nombre_teatro):
    if not nombre_teatro:   
        return "", ""
    
    partes = nombre_teatro.split(" - ", 1)  
    if len(partes) == 2:
        pais = partes[0].strip()     
        teatro = partes[1].strip()
        return pais, teatro
    else:
        return "", nombre_teatro.strip()

def procesar_cartelera(data, nombre_teatro):
    
    hoy_str = datetime.today().strftime('%Y-%m-%d')

    
    pais, teatro = limpiar_teatro_y_pais(nombre_teatro)

    funciones_hoy = []       
    funciones_futuras = []   

    
    for dia in data:
        peliculas = dia.get("movies", [])  

        for pelicula in peliculas:
            titulo = (pelicula.get("title") or "").strip()  

            
            for version in pelicula.get("movie_versions", []):
                vtitle = (version.get("title") or "").strip()
                
                if "(" in vtitle and ")" in vtitle:
                    
                    formato = vtitle.split("(")[-1].split(")")[0].strip()
                else:
                    formato = vtitle
                
                
                
                if " -" in formato:
                    formato = formato.split(" -")[0].strip()

                
                for sesion in version.get("sessions", []):
                    registro = {
                        "País": pais,
                        "Teatro": teatro,
                        "Fecha": sesion.get("day", ""),
                        "Hora": sesion.get("hour", ""),
                        "Película": titulo,
                        "Formato": formato
                    }

                    
                    if sesion.get("day") == hoy_str:
                        funciones_hoy.append(registro)
                    else:
                        funciones_futuras.append(registro)

    return funciones_hoy, funciones_futuras

def guardar_en_excel(datos_hoy, datos_futuros, archivo="cartelera_cinemark.xlsx"):
    def clave_orden(f):
        return (f.get("País",""), f.get("Teatro",""), f.get("Fecha",""), f.get("Hora",""))

    datos_hoy_orden = sorted(datos_hoy, key=clave_orden)
    datos_futuros_orden = sorted(datos_futuros, key=clave_orden)

    wb = Workbook()
    
    ws_hoy = wb.active
    ws_hoy.title = "Hoy"
    encabezados = ["País", "Teatro", "Fecha", "Hora", "Película", "Formato"]

    if datos_hoy_orden:
        ws_hoy.append(encabezados)  
        for fila in datos_hoy_orden:      
            ws_hoy.append([fila.get(key, "") for key in encabezados])  
    else:
        ws_hoy.append(["No hay funciones para hoy"])

    
    ws_fut = wb.create_sheet("Próximamente")
    if datos_futuros_orden:
        ws_fut.append(encabezados)
        for fila in datos_futuros_orden:
            ws_fut.append([fila.get(key, "") for key in encabezados])
    else:
        ws_fut.append(["No hay funciones programadas"])

    
    for hoja in wb:
        for col in hoja.columns:
            
            max_length = 0
            for cell in col:
                valor = "" if cell.value is None else str(cell.value)
                if len(valor) > max_length:
                    max_length = len(valor)
            hoja.column_dimensions[col[0].column_letter].width = max_length + 2

    
    wb.save(archivo)
    print(f"\nArchivo guardado: {archivo}")
    
"""
----------------------------------------------------------------------
4. Función principal (flujo del programa)
----------------------------------------------------------------------
"""
def main():
    print("📡 Obteniendo lista de cines...")
    cines = obtener_cines()  

    todas_hoy = []       
    todas_futuras = []   

    
    for ciudad in cines:
        
        for cine in ciudad.get("cinemas", []):
            cine_id = cine.get("ID")        
            nombre = cine.get("Name", "")   
            print(f" Procesando: {nombre} (ID: {cine_id})")

            try:
                cartelera = obtener_cartelera(cine_id)                 
                hoy, futuras = procesar_cartelera(cartelera, nombre)   
                todas_hoy.extend(hoy)                                  
                todas_futuras.extend(futuras)
            except Exception as e:
                print(f"Error con cine {cine_id}: {e}")

    
    print("\nResumen final:")
    print(f"Funciones hoy: {len(todas_hoy)}")
    print(f"Funciones futuras: {len(todas_futuras)}")

    nombre_archivo = f"Cinemark_{datetime.today().strftime('%Y-%m-%d_%H-%M-%S')}.xlsx"
    guardar_en_excel(todas_hoy, todas_futuras, nombre_archivo)
    
"""
----------------------------------------------------------------------
5. Ejecutar solo si el archivo se corre directamente
----------------------------------------------------------------------
"""
if __name__ == "__main__":
    main()
