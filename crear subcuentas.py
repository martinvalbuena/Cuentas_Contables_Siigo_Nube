#Crear nuevas cuentas
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.chrome.service import Service
import pandas as pd
from selenium.common.exceptions import TimeoutException
import time
from webdriver_manager.chrome import ChromeDriverManager
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

# === 1. LEER EL EXCEL ===
archivo_excel = "/Users/martinvalbuena/Documents/Documentos - MacBook Air de Martin/Alfred/Pruebas Siigo Nube/Cuentas contables Siigo Nube ACTIVAS_Ambiente Prueba.xlsx"
df = pd.read_excel(archivo_excel, engine='openpyxl', skiprows=6)

# Creamos la columna de estado vacía
df["Estado"] = ""

# === 2. ABRIR NAVEGADOR Y ESPERAR LOGIN MANUAL ===
# OPCIONES para Chrome
options = webdriver.ChromeOptions()
options.add_experimental_option("detach", True)

# Crear el service con el path correcto
service = Service(executable_path=ChromeDriverManager().install())

# Lanzar navegador
driver = webdriver.Chrome(service=service, options=options)

# Ir a la página de Siigo
driver.get("https://siigonube.siigo.com/#/accountingparameter/1570?TabID=1647")

# Esperar a que el usuario inicie sesión
input("Inicia sesión en Siigo y presiona Enter aquí para continuar...")

# Proceso para cada cuenta
for index, row in df.iterrows():
    codigo = str(row["Código"])
    nombre = str(row["Nombre"])
    clase = str(row["Clase"]).strip()  # Referencia a la clase sin espacios adicionales
    categoria = str(row["Categoría"]).strip() if pd.notna(row.get("Categoría")) else ""  # Categoría del Excel

    try:
        # Buscar input y escribir código
        search_input = WebDriverWait(driver, 5).until(
            EC.presence_of_element_located((By.XPATH, '//input[contains(@class, "dx-texteditor-input")]'))
        )
        search_input.clear()
        search_input.send_keys(codigo)
        time.sleep(1)

        # Seleccionar el código exacto
        try:
            opcion = WebDriverWait(driver, 5).until(
                EC.element_to_be_clickable((By.XPATH, f'//div[@class="ng-star-inserted" and text()="{codigo}"]'))
            )
            opcion.click()
            time.sleep(2)

            # Cambiar nombre
            name_input = WebDriverWait(driver, 5).until(
                EC.presence_of_element_located((By.XPATH, '//input[@formcontrolname="nameEdit"]'))
            )
            name_input.clear()
            name_input.send_keys(nombre)
            time.sleep(1)

            # Guardar cambios
            guardar_btn = WebDriverWait(driver, 5).until(
                EC.element_to_be_clickable((By.XPATH, '//button[contains(text(), "Guardar")]'))
            )
            guardar_btn.click()

            print(f"✅ Cuenta {codigo} actualizada con nombre: {nombre}")
            df.at[index, "Estado"] = "Actualizada ✅"

        except TimeoutException:
            print(f"❌ Cuenta {codigo} no encontrada. Procediendo a crear subcuenta.")
    
            # Obtener la cuenta general (los primeros 6 dígitos)
            cuenta_general = codigo[:-2]  # Aquí se asume que la cuenta tiene un formato consistente
            print(f"👉 Entrando a la cuenta general: {cuenta_general}")

        # Primero, buscar y hacer clic en la cuenta general
            try:
                cuenta1 = 1
                search_input = WebDriverWait(driver, 5).until(
                    EC.presence_of_element_located((By.XPATH, '//input[contains(@class, "dx-texteditor-input")]'))
                )
                search_input.clear()
                search_input.send_keys(1)
                time.sleep(1)
                # Esperar a que aparezca la cuenta 1 y hacer clic en ella
                opcion_general = WebDriverWait(driver, 5).until(
                    EC.element_to_be_clickable((By.XPATH, f'//div[@class="ng-star-inserted" and text()="{cuenta1}"]'))
                )   
                opcion_general.click()
                time.sleep(1)
                search_input = WebDriverWait(driver, 5).until(
                    EC.presence_of_element_located((By.XPATH, '//input[contains(@class, "dx-texteditor-input")]'))
                )
                search_input.clear()
                search_input.send_keys(cuenta_general)
                time.sleep(1)
                # Esperar a que aparezca la cuenta general y hacer clic en ella
                opcion_general = WebDriverWait(driver, 5).until(
                    EC.element_to_be_clickable((By.XPATH, f'//div[@class="ng-star-inserted" and text()="{cuenta_general}"]'))
                )   
                opcion_general.click()
                time.sleep(1)

                # Hacer clic en el botón "+ Crear Subcuenta"
                crear_subcuenta_btn = WebDriverWait(driver, 5).until(
                    EC.element_to_be_clickable((By.ID, "linkNew"))  # Usamos el ID para hacer click
                )
                crear_subcuenta_btn.click()

                # Completar el código de la subcuenta
                subcuenta_codigo = codigo  # Se usa el código completo (ej. 24080502)
                code_input = WebDriverWait(driver, 5).until(
                    EC.presence_of_element_located((By.XPATH, '//input[@formcontrolname="codeEdit"]'))
                )
                time.sleep(1)
                code_input.clear()
                code_input.send_keys(subcuenta_codigo[-2:])  # Por ejemplo, '02' para 24080502
                time.sleep(1)

                # Completar el nombre de la subcuenta
                name_input_subcuenta = WebDriverWait(driver, 5).until(
                    EC.presence_of_element_located((By.XPATH, '//input[@formcontrolname="nameEdit"]'))
                )
                name_input_subcuenta.clear()
                name_input_subcuenta.send_keys(nombre)
                time.sleep(1)

            # Seleccionar la categoría directamente desde la columna "Categoría" del Excel
                categoria_select = WebDriverWait(driver, 5).until(
                    EC.presence_of_element_located((By.XPATH, '//select[@class="form-control generic-control-validator"]'))
                )

                if categoria and categoria != "nan":
                    categoria_select.click()
                    try:
                        opcion_categoria = categoria_select.find_element(By.XPATH, f'.//option[text()="{categoria}"]')
                        opcion_categoria.click()
                        print(f"   📋 Categoría seleccionada: {categoria}")
                    except Exception:
                        print(f"   ⚠️ Categoría '{categoria}' no encontrada en el dropdown. Intentando coincidencia parcial...")
                        try:
                            opcion_categoria = categoria_select.find_element(By.XPATH, f'.//option[contains(text(), "{categoria}")]')
                            opcion_categoria.click()
                            print(f"   📋 Categoría seleccionada (parcial): {categoria}")
                        except Exception:
                            print(f"   ❌ Categoría '{categoria}' no existe en las opciones del dropdown.")
                else:
                    print(f"   ⚠️ Sin categoría definida en el Excel para cuenta {codigo}.")

                time.sleep(1)  # Espera breve para asegurar que la categoría se haya seleccionado

            # Cerrar el dropdown/overlay antes de guardar
                ActionChains(driver).send_keys(Keys.ESCAPE).perform()
                time.sleep(0.5)
                driver.find_element(By.TAG_NAME, 'body').click()
                time.sleep(1)

            # Hacer clic en el botón de guardar para la nueva subcuenta
                guardar_btn_subcuenta = WebDriverWait(driver, 10).until(
                    EC.element_to_be_clickable((By.XPATH, '//button[contains(text(), "Guardar")]'))
                )
                driver.execute_script("arguments[0].scrollIntoView(true);", guardar_btn_subcuenta)
                time.sleep(0.5)
                guardar_btn_subcuenta.click()

                print(f"✅ Subcuenta {subcuenta_codigo} creada con nombre: {nombre}")
                df.at[index, "Estado"] = "Subcuenta creada ✅"

            except Exception as e:
                print(f"❌ Error al actualizar o crear cuenta {codigo}: {e}")
                df.at[index, "Estado"] = f"Error ❌: {str(e)[:100]}"
    except Exception as e:
        print(f"❌ Error al actualizar cuenta {codigo}: {e}")
        df.at[index, "Estado"] = f"Error ❌: {str(e)[:100]}"

# === 3. GUARDAR EL EXCEL ===
# Guardar el DataFrame en un nuevo archivo Excel
archivo_guardar = "/Users/martinvalbuena/Documents/Documentos - MacBook Air de Martin/Alfred/Pruebas Siigo Nube/cuentas_actualizadas.xlsx"
df.to_excel(archivo_guardar, index=False)

# Mensaje de confirmación
print(f"✅ Cambios guardados en: {archivo_guardar}")

# Cerrar el navegador
driver.quit()