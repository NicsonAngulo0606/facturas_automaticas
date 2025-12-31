import sys
sys.path.append(r"G:\\PythonLibs")

import time
import json
import pandas as pd
import re
import threading
from datetime import datetime, timedelta
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.edge.service import Service
from selenium.webdriver.support.ui import Select
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from docx import Document
from docx.shared import Pt
import os

# Configuración de tiempos optimizados
TIEMPO_CARGA = 3  # Antes era 2
TIEMPO_ELEMENTO = 6  # Antes era 5
TIEMPO_ESPERA = 3  # Antes era 2
MAX_REINTENTOS = 3
MAX_REINTENTOS_FACTURA = 5  # Reintentos para obtener número de factura
TIEMPO_ESPERA_FACTURA = 10  # Tiempo máximo de espera para número de factura

# Ruta del Edge WebDriver
webdriver_path = r"G:\\AGROFRESH\\msedgedriver.exe"

# Lista de clientes con límite
CLIENTES_CON_LIMITE = [
    "SARCLETTI SANTA CATALINA",
    "HOTEL BRITANIA COLINA", 
    "HOTEL BRITANIA INDEPENDENCIA"
]

def guardar_factura(driver):
    """Hace clic en el botón Guardar de la factura con manejo de errores"""
    try:
        boton_guardar = WebDriverWait(driver, TIEMPO_ELEMENTO).until(
            EC.element_to_be_clickable((By.XPATH, "//button[contains(@class, 'mat-flat-button') and .//span[contains(@class, 'mat-button-wrapper') and text()='Guardar']]")))
        boton_guardar.click()
        time.sleep(6)  # Espera base después de guardar
        return True
    except Exception as e:
        print(f"🚨 Error al guardar factura: {str(e)}")
        return False

def obtener_numero_factura(driver):
    """Obtiene el número de factura con reintentos y espera flexible"""
    for intento in range(MAX_REINTENTOS_FACTURA):
        try:
            # Espera dinámica basada en el intento
            tiempo_espera = min(TIEMPO_ESPERA_FACTURA * (intento + 1), 30)
            numero_factura = WebDriverWait(driver, tiempo_espera).until(
                EC.presence_of_element_located((By.XPATH, "//div[contains(@class, 'headline-small') and contains(text(), 'F001-')]"))).text
            
            if numero_factura.strip():
                print(f"✅ Número de factura obtenido en intento {intento+1}")
                return numero_factura.strip()
        except Exception as e:
            print(f"⚠️ Intento {intento+1}: Error al obtener número de factura. Reintentando...")
            time.sleep(5)  # Espera adicional entre intentos
    
    print("🚨 No se pudo obtener el número de factura después de varios intentos")
    return "NO ENCONTRADO"

def generar_documento_word(facturas, nombre_archivo):
    """Genera un documento Word con los números de factura"""
    try:
        doc = Document()
        doc.add_heading('Números de Factura', level=1)
        
        for cliente, numero in facturas:
            p = doc.add_paragraph()
            p.add_run(cliente).bold = True
            p.add_run("\n" + numero)
            p.style.font.size = Pt(12)
        
        ruta_guardado = os.path.join(os.path.dirname(os.path.abspath(__file__)), nombre_archivo)
        doc.save(ruta_guardado)
        print(f"📄 Documento Word generado: {ruta_guardado}")
    except Exception as e:
        print(f"🚨 Error al generar documento Word: {str(e)}")

def esperar_elemento_interactivo(driver, locator, intentos=MAX_REINTENTOS, tiempo=TIEMPO_ELEMENTO):
    """Espera hasta que un elemento sea interactuable con reintentos"""
    for i in range(intentos):
        try:
            elemento = WebDriverWait(driver, tiempo).until(
                EC.element_to_be_clickable(locator))
            return elemento
        except Exception as e:
            if i == intentos - 1:
                raise
            time.sleep(TIEMPO_ESPERA * (i + 1))
    return None

def reemplazar_nombres_prueba(driver, productos):
    """Reemplaza los nombres que contienen 'PRUEBA' por su nombre original"""
    for i, producto in enumerate(productos):
        if "PRUEBA" in producto.get("nombre", "").upper():
            nombre_original = producto.get("nombreOriginal", "")
            if nombre_original:
                try:
                    xpaths = [
                        f"//textarea[@id='iname_{i}']",
                        f"//textarea[contains(@id, 'iname_')][{i+1}]"
                    ]
                    
                    for xpath in xpaths:
                        try:
                            textarea = esperar_elemento_interactivo(driver, (By.XPATH, xpath))
                            textarea.clear()
                            textarea.send_keys(nombre_original)
                            print(f"✅ Reemplazado {producto['nombre']} por {nombre_original}")
                            break
                        except:
                            continue
                except Exception as e:
                    print(f"🚨 Error reemplazando {producto['nombre']}: {str(e)}")

def separar_clientes(df):
    """Separa el DataFrame en clientes normales y con límite"""
    try:
        mask_limite = df["Nombre Original"].str.strip().str.upper().isin(
            [cliente.upper() for cliente in CLIENTES_CON_LIMITE]
        )
        
        df_limite = df[mask_limite].copy()
        df_normal = df[~mask_limite].copy()
        
        print(f"🔹 Clientes normales: {len(df_normal)} | Clientes con límite: {len(df_limite)}")
        return df_normal, df_limite
        
    except Exception as e:
        print(f"🚨 Error al separar clientes: {str(e)}")
        return df, pd.DataFrame()

def agregar_producto(driver, producto):
    """Función optimizada para agregar productos con validación de precio unitario y reintentos"""
    nombre_producto = producto["nombre"]
    cantidad = producto["cantidad"]
    unidad = producto["unidad"]
    precio_lista = producto["precio"]

    try:
        precio_unitario = float(re.search(r"S/(\d+\.?\d*)", precio_lista).group(1))
    except:
        precio_unitario = 0

    if precio_unitario * float(cantidad) > 700:
        print(f"⚠️ Producto {nombre_producto} supera S/700 individualmente. Se facturará solo.")

    max_reintentos_producto = 3
    for intento in range(max_reintentos_producto):
        try:
            campo_producto = WebDriverWait(driver, TIEMPO_ELEMENTO).until(
                EC.presence_of_element_located((By.ID, "buscaProd")))
            driver.execute_script("arguments[0].scrollIntoView();", campo_producto)
            campo_producto.clear()
            campo_producto.send_keys(nombre_producto, Keys.ENTER)
            time.sleep(TIEMPO_CARGA)

            producto_xpath = f"//tr[td[normalize-space(text())='{nombre_producto}'] and td[normalize-space(text())='{unidad}']]"
            producto_elem = WebDriverWait(driver, TIEMPO_ELEMENTO).until(
                EC.element_to_be_clickable((By.XPATH, producto_xpath)))
            driver.execute_script("arguments[0].scrollIntoView();", producto_elem)
            producto_elem.click()
            precio_xpath = f"//tr[td[text()='{precio_lista}']]"
            precio_elem = WebDriverWait(driver, TIEMPO_ELEMENTO).until(
                EC.element_to_be_clickable((By.XPATH, precio_xpath)))
            driver.execute_script("arguments[0].scrollIntoView();", precio_elem)
            precio_elem.click()
            cantidad_input = driver.find_element(By.ID, "cantidad")
            driver.execute_script("arguments[0].scrollIntoView();", cantidad_input)
            cantidad_input.clear()
            cantidad_input.send_keys(str(cantidad))
            agregar_btn = driver.find_element(By.XPATH, "//button[text()='Agregar']")
            driver.execute_script("arguments[0].scrollIntoView();", agregar_btn)
            agregar_btn.click()
            time.sleep(TIEMPO_CARGA)
            return  # Éxito, salir de la función

        except (StaleElementReferenceException, ElementNotInteractableException) as e:
            print(f"🚨 Intento {intento+1} al agregar {nombre_producto}: {e}")
            # Intentar cerrar el modal si está abierto
            try:
                cerrar_modal(driver)
            except:
                pass
            if intento == max_reintentos_producto - 1:
                print(f"❌ No se pudo agregar el producto {nombre_producto} después de varios intentos.")
                raise
            time.sleep(2)  # Espera antes de reintentar

def obtener_total_factura(driver):
    total_xpath = "//td[@align='center' and @class='danger']/strong"
    elemento_total = WebDriverWait(driver, TIEMPO_ELEMENTO).until(
        EC.presence_of_element_located((By.XPATH, total_xpath)))
    return float(elemento_total.text.strip())

def eliminar_ultimo_producto(driver):
    boton_mas_opciones = WebDriverWait(driver, TIEMPO_ELEMENTO).until(
        EC.presence_of_all_elements_located((By.XPATH, "//button[.//mat-icon[text()='more_vert']]")))[-1]
    boton_mas_opciones.click()
    
    WebDriverWait(driver, TIEMPO_ELEMENTO).until(
        EC.element_to_be_clickable((By.XPATH, "//button[.//span[text()='Eliminar producto']]"))).click()
    time.sleep(TIEMPO_ESPERA)

def cerrar_modal(driver):
    try:
        WebDriverWait(driver, TIEMPO_ESPERA).until(
            EC.element_to_be_clickable((By.XPATH, "//div[contains(@class, 'modalBuscarProducto')]//button[@class='close']"))).click()
    except:
        pass

def crear_factura_base(driver, cliente_nombre):
    """Crea la estructura básica de una factura con manejo de errores"""
    try:
        driver.get("https://placeholder.com/dash/customer-invoices/all")
        time.sleep(TIEMPO_CARGA)
        driver.find_element(By.XPATH, "//button[span/span[text()='Crear']]").click()
        time.sleep(TIEMPO_ESPERA)
        
        Select(driver.find_element(By.NAME, "billingTypeCode")).select_by_value("FA")
        fecha_emision = driver.find_element(By.CSS_SELECTOR, "input[aria-label='Date input field']")
        fecha_emision.clear()
        fecha_emision.send_keys((datetime.today() + timedelta(days=1)).strftime("%d/%m/%Y"))
        
        driver.find_element(By.NAME, "queryCriteria").send_keys(cliente_nombre, Keys.ENTER)
        WebDriverWait(driver, TIEMPO_ELEMENTO).until(
            EC.element_to_be_clickable((By.XPATH, f"//div[contains(@class, 'search-result')]//span[text()='{cliente_nombre}']"))).click()
        return True
    except Exception as e:
        print(f"🚨 Error al crear factura base: {str(e)}")
        return False

def iniciar_sesion():
    """Función optimizada para iniciar sesión con manejo de errores mejorado"""
    service = Service(webdriver_path)
    options = webdriver.EdgeOptions()
    options.add_argument("--disable-extensions")
    options.add_argument("--disable-gpu")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--start-maximized")
    options.add_argument("--enable-unsafe-swiftshader")
    
    for intento in range(MAX_REINTENTOS):
        driver = webdriver.Edge(service=service, options=options)
        try:
            driver.get("https://placeholder.com/")
            WebDriverWait(driver, TIEMPO_ELEMENTO).until(
                EC.presence_of_element_located((By.NAME, "username"))).send_keys("USER")
            
            driver.find_element(By.NAME, "password").send_keys("USER")
            driver.find_element(By.XPATH, "//button[span[text()='Iniciar Sesión']]").click()
            
            WebDriverWait(driver, TIEMPO_ELEMENTO).until(
                EC.presence_of_element_located((By.XPATH, "//span[contains(text(),'Facturas')]")))
            return driver
            
        except Exception as e:
            print(f"⚠️ Intento {intento+1}: Error al iniciar sesión. Reintentando...")
            driver.quit()
            if intento == MAX_REINTENTOS - 1:
                raise Exception(f"No se pudo iniciar sesión después de {MAX_REINTENTOS} intentos")
            time.sleep(5 * (intento + 1))

def procesar_cliente_con_limite(cliente_nombre, datos_factura, index, nombre_original):
    """Procesa clientes con límite de S/700 por factura con manejo robusto de errores"""
    productos = datos_factura.get("productos", [])
    productos_restantes = productos.copy()
    subfactura_num = 0
    facturas_guardadas = []
    
    while productos_restantes:
        driver = None
        try:
            # Intentar crear driver con reintentos
            driver = iniciar_sesion()
            titulo_factura = f"Factura {index+1}.{subfactura_num}" if subfactura_num > 0 else f"Factura {index+1}"
            titulo_completo = f"{titulo_factura} - {cliente_nombre}"
            driver.execute_script(f"document.title = '{titulo_completo}';")
            
            print(f"\n📝 {titulo_completo} - Productos restantes: {len(productos_restantes)}")
            
            if not crear_factura_base(driver, cliente_nombre):
                raise Exception("No se pudo crear la factura base")
            
            productos_factura_actual = []
            
            for producto in list(productos_restantes):
                try:
                    agregar_producto(driver, producto)
                    cerrar_modal(driver)
                    total = obtener_total_factura(driver)
                    
                    if total <= 700:
                        productos_factura_actual.append(producto)
                        productos_restantes.remove(producto)
                        print(f"  ✅ {producto['nombre']} | Total: S/{total}")
                    else:
                        eliminar_ultimo_producto(driver)
                        print(f"  🚫 Límite excedido (S/{total}), pasando a subfactura...")
                        break
                except Exception as e:
                    print(f"  🚨 Error procesando producto: {str(e)}")
                    continue
            
            reemplazar_nombres_prueba(driver, productos_factura_actual)
            
            if guardar_factura(driver):
                numero_factura = obtener_numero_factura(driver)
                if numero_factura != "NO ENCONTRADO":
                    facturas_guardadas.append((nombre_original, numero_factura))
                    print(f"✅ Factura guardada para {nombre_original}: {numero_factura}")
                else:
                    print(f"⚠️ No se pudo obtener el número de factura para {nombre_original}")
                    # No cerramos el navegador para revisión manual
                    return facturas_guardadas
            
            # Cerrar el navegador después de guardar exitosamente
            driver.quit()
            driver = None
            
        except Exception as e:
            print(f"🚨 Error grave en factura {titulo_completo}: {str(e)}")
            if driver:
                try:
                    driver.quit()
                except:
                    pass
            # Reintentar con los mismos productos restantes
            time.sleep(10)
            continue
            
        subfactura_num += 1
    
    return facturas_guardadas

def procesar_factura(driver, cliente_nombre, datos_json, index):
    """Procesa facturas normales con manejo de errores"""
    try:
        print(f"🖥️ Procesando factura {index+1} para: {cliente_nombre}")

        # Configurar título de pestaña
        driver.execute_script(f"document.title = 'Factura {index+1} - {cliente_nombre}';")
        
        # Navegar a la página de facturas
        driver.get("https://placeholder.com/dash/customer-invoices/all")
        time.sleep(TIEMPO_CARGA)

        # Crear nueva factura
        boton_crear = WebDriverWait(driver, TIEMPO_ELEMENTO).until(
            EC.element_to_be_clickable((By.XPATH, "//button[span/span[text()='Crear']]")))
        boton_crear.click()
        time.sleep(TIEMPO_ESPERA)

        Select(driver.find_element(By.NAME, "billingTypeCode")).select_by_value("FA")
        time.sleep(TIEMPO_ESPERA)

        fecha_emision = driver.find_element(By.CSS_SELECTOR, "input[aria-label='Date input field']")
        fecha_emision.clear()
        fecha_emision.send_keys((datetime.today() + timedelta(days=1)).strftime("%d/%m/%Y"))
        time.sleep(TIEMPO_ESPERA)

        # Buscar cliente
        campo_cliente = driver.find_element(By.NAME, "queryCriteria")
        campo_cliente.send_keys(cliente_nombre)
        campo_cliente.send_keys(Keys.ENTER)
        time.sleep(TIEMPO_CARGA)

        cliente_xpath = f"//div[contains(@class, 'search-result')]//span[text()='{cliente_nombre}']"
        WebDriverWait(driver, TIEMPO_ELEMENTO).until(
            EC.element_to_be_clickable((By.XPATH, cliente_xpath))).click()
        time.sleep(TIEMPO_ESPERA)

        # Agregar productos
        productos = datos_json.get("productos", [])
        for producto in productos:
            nombre_producto = producto["nombre"]
            cantidad = producto["cantidad"]
            unidad = producto["unidad"]
            precio_lista = producto["precio"]

            if not nombre_producto or not precio_lista:
                continue

            try:
                campo_producto = WebDriverWait(driver, TIEMPO_ELEMENTO).until(
                    EC.presence_of_element_located((By.ID, "buscaProd")))
                campo_producto.clear()
                campo_producto.send_keys(nombre_producto)
                campo_producto.send_keys(Keys.ENTER)
                time.sleep(TIEMPO_CARGA)

                producto_xpath = f"//tr[td[normalize-space(text())='{nombre_producto}'] and td[normalize-space(text())='{unidad}']]"
                WebDriverWait(driver, TIEMPO_ELEMENTO).until(
                    EC.element_to_be_clickable((By.XPATH, producto_xpath))).click()
                time.sleep(TIEMPO_ESPERA)

                precio_xpath = f"//tr[td[text()='{precio_lista}']]"
                WebDriverWait(driver, TIEMPO_ELEMENTO).until(
                    EC.element_to_be_clickable((By.XPATH, precio_xpath))).click()
                time.sleep(TIEMPO_ESPERA)

                cantidad_input = driver.find_element(By.ID, "cantidad")
                cantidad_input.clear()
                cantidad_input.send_keys(str(cantidad))
                time.sleep(TIEMPO_ESPERA)

                driver.find_element(By.XPATH, "//button[text()='Agregar']").click()
                time.sleep(TIEMPO_CARGA)

                if producto != productos[-1]:
                    try:
                        cerrar_modal_xpath = "//div[contains(@class, 'modalBuscarProducto')]//button[@class='close']"
                        WebDriverWait(driver, TIEMPO_ESPERA).until(
                            EC.element_to_be_clickable((By.XPATH, cerrar_modal_xpath))).click()
                        time.sleep(TIEMPO_ESPERA)
                    except:
                        pass

            except Exception as e:
                print(f"🚨 Error agregando {nombre_producto} para {cliente_nombre}: {e}")
                continue

        # Cerrar modal al finalizar
        try:
            cerrar_modal_xpath = "//div[contains(@class, 'modalBuscarProducto')]//button[@class='close']"
            WebDriverWait(driver, TIEMPO_ESPERA).until(
                EC.element_to_be_clickable((By.XPATH, cerrar_modal_xpath))).click()
            time.sleep(TIEMPO_ESPERA)
        except:
            pass

        # Reemplazar nombres PRUEBA
        reemplazar_nombres_prueba(driver, productos)

    except Exception as e:
        print(f"🚨 Error procesando factura: {str(e)}")
        raise

def main():
    todas_facturas = []
    
    try:
        df = pd.read_excel(r"G:\\AGROFRESH\\facturas.xlsx")
        df_normal, df_limite = separar_clientes(df)
        
        # 1. Procesar clientes normales (en paralelo)
        max_navegadores = 20
        total_facturas = len(df_normal)
        
        for lote_inicio in range(0, total_facturas, max_navegadores):
            lote_fin = min(lote_inicio + max_navegadores, total_facturas)
            facturas_lote = df_normal.iloc[lote_inicio:lote_fin]
            
            print(f"\n📌 [NORMALES] Procesando facturas {lote_inicio+1} a {lote_fin}...")
            
            navegadores_lote = [iniciar_sesion() for _ in range(len(facturas_lote))]
            threads = []
            
            for i, (index, row) in enumerate(facturas_lote.iterrows()):
                cliente_nombre = str(row["Nombre de Empresa (G3)"]).strip()
                nombre_original = str(row["Nombre Original"]).strip()
                datos_json_str = str(row["Datos de Factura (JSON)"]).strip()
                
                try:
                    datos_factura = json.loads(datos_json_str)
                    thread = threading.Thread(
                        target=procesar_factura,
                        args=(navegadores_lote[i], cliente_nombre, datos_factura, index),
                        name=f"Factura-{index+1}-{cliente_nombre[:20]}"
                    )
                    threads.append((thread, nombre_original, navegadores_lote[i]))
                    thread.start()
                except Exception as e:
                    print(f"🚨 Error en fila {index + 1}: {e}")
                    continue
            
            for thread, nombre_original, driver in threads:
                thread.join()
                
                try:
                    if guardar_factura(driver):
                        numero_factura = obtener_numero_factura(driver)
                        if numero_factura != "NO ENCONTRADO":
                            todas_facturas.append((nombre_original, numero_factura))
                            print(f"✅ Factura guardada para {nombre_original}: {numero_factura}")
                        else:
                            print(f"⚠️ No se pudo obtener el número de factura para {nombre_original}")
                            # No cerramos el navegador para revisión manual
                            continue
                    
                    # Cerrar navegador después de guardar
                    driver.quit()
                except Exception as e:
                    print(f"🚨 Error al guardar factura: {str(e)}")
                    continue
            
            print(f"✅ [NORMALES] Lote {lote_inicio+1}-{lote_fin} completado")

        # 2. Procesar clientes con límite (secuencial)
        print("\n🔶 [CON LÍMITE] Iniciando procesamiento...")
        for index, row in df_limite.iterrows():
            cliente_nombre = str(row["Nombre de Empresa (G3)"]).strip()
            nombre_original = str(row["Nombre Original"]).strip()
            datos_json_str = str(row["Datos de Factura (JSON)"]).strip()
            
            try:
                datos_factura = json.loads(datos_json_str)
                facturas_cliente = procesar_cliente_con_limite(cliente_nombre, datos_factura, index, nombre_original)
                todas_facturas.extend(facturas_cliente)
                
            except Exception as e:
                print(f"🚨 Error en cliente con límite {cliente_nombre}: {e}")
                continue

        # 3. Generar documento Word con todos los números de factura
        if todas_facturas:
            generar_documento_word(todas_facturas, "Numeros_Factura.docx")
        else:
            print("⚠️ No se generaron facturas para crear el documento Word")

    except Exception as e:
        print(f"🚨 ERROR CRÍTICO: {str(e)}")
    finally:
        input("\nPresiona ENTER para salir...")
        print("Sistema terminado.")

if __name__ == "__main__":
    main()