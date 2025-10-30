from flask import Flask, request, jsonify, send_file
from flask_cors import CORS
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.options import Options
import os
import time
import threading
from datetime import datetime, timedelta
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
import platform

app = Flask(__name__)
CORS(app)  # Permitir peticiones desde cualquier dominio

# Variables globales
progreso_actual = {
    'estado': 'idle',
    'mensaje': 'Listo para iniciar',
    'placa_actual': '',
    'total': 0,
    'procesadas': 0,
    'porcentaje': 0,
    'resultados': [],
    'archivo_excel': '',
    'inicio_proceso': None
}

TIMEOUT_PROCESO = 900  # 15 minutos

def configurar_chrome():
    """Configuración de Chrome para Railway/Render"""
    options = Options()
    
    if platform.system() == "Linux":
        options.add_argument('--headless')
        options.add_argument('--no-sandbox')
        options.add_argument('--disable-dev-shm-usage')
        options.add_argument('--disable-gpu')
        options.add_argument('--disable-extensions')
        options.add_argument('--window-size=1280,720')
        options.add_argument('--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36')
        options.binary_location = "/usr/bin/google-chrome"
    else:
        options.add_argument('--no-sandbox')
        options.add_argument('--disable-dev-shm-usage')
    
    return options

def limpiar_proceso_si_colgado():
    global progreso_actual
    
    if (progreso_actual['estado'] == 'processing' and 
        progreso_actual['inicio_proceso'] and
        datetime.now() - progreso_actual['inicio_proceso'] > timedelta(seconds=TIMEOUT_PROCESO)):
        
        print("🧹 Limpiando proceso colgado...")
        progreso_actual.update({
            'estado': 'idle',
            'mensaje': 'Proceso anterior cancelado por timeout',
            'placa_actual': '',
            'total': 0,
            'procesadas': 0,
            'porcentaje': 0,
            'resultados': [],
            'archivo_excel': '',
            'inicio_proceso': None
        })

class SimitScraper:
    def __init__(self):
        self.resultados = []
        self.driver = None
        self.proceso_cancelado = False
    
    def actualizar_progreso(self, mensaje, placa_actual='', total=0, procesadas=0):
        global progreso_actual
        
        if self.proceso_cancelado:
            return
        
        porcentaje = 0
        if total > 0:
            porcentaje = round((procesadas / total) * 100, 1)
            porcentaje = min(porcentaje, 100)
        
        progreso_actual.update({
            'mensaje': mensaje,
            'placa_actual': placa_actual,
            'total': total,
            'procesadas': procesadas,
            'porcentaje': porcentaje
        })

    def llegar_a_simit(self, driver):
        """Navegar y llegar a SIMIT"""
        urls_simit = [
            "https://www.fcm.org.co/simit/#/home-public",
            "https://www.fcm.org.co/simit/"
        ]
        
        print("🚀 Llegando a SIMIT...")
        
        for url in urls_simit:
            try:
                driver.get(url)
                time.sleep(10)
                
                if 'simit' in driver.current_url.lower() or 'fcm' in driver.current_url.lower():
                    print("✅ Llegamos a SIMIT")
                    return True
            except Exception as e:
                print(f"⚠️ Error con {url}: {e}")
                continue
        
        return False

    def buscar_placa(self, driver, placa):
        """Buscar una placa en SIMIT"""
        try:
            selectores = [
                "#txtBusqueda",
                "input[placeholder*='placa']",
                "input[type='text']"
            ]
            
            for selector in selectores:
                try:
                    campos = driver.find_elements(By.CSS_SELECTOR, selector)
                    for campo in campos:
                        if campo.is_displayed() and campo.is_enabled():
                            campo.clear()
                            campo.send_keys(placa)
                            time.sleep(2)
                            
                            # Buscar botón de búsqueda
                            botones = driver.find_elements(By.CSS_SELECTOR, "button, input[type='submit']")
                            for boton in botones:
                                if boton.is_displayed() and boton.is_enabled():
                                    try:
                                        boton.click()
                                        time.sleep(5)
                                        return True
                                    except:
                                        continue
                except:
                    continue
            
            return False
        except Exception as e:
            print(f"❌ Error buscando placa: {e}")
            return False

    def capturar_pantalla(self, driver, placa):
        """Capturar pantalla de los resultados"""
        try:
            screenshot_path = f"screenshot_{placa}.png"
            driver.save_screenshot(screenshot_path)
            return screenshot_path
        except Exception as e:
            print(f"❌ Error capturando pantalla: {e}")
            return None

    def extraer_multas(self, driver):
        """Extraer información de multas"""
        try:
            # Intentar extraer multas de la página
            multas = []
            elementos = driver.find_elements(By.CSS_SELECTOR, "table tr, .multa-item")
            
            for elemento in elementos[:5]:  # Primeras 5 multas
                texto = elemento.text
                if texto:
                    multas.append(texto)
            
            return multas if multas else ["Sin multas detectadas"]
        except:
            return ["Sin multas detectadas"]

    def procesar_placas(self, placas_texto):
        """Procesar todas las placas"""
        global progreso_actual
        
        try:
            placas = [p.strip() for p in placas_texto.split('\n') if p.strip()]
            total_placas = len(placas)
            
            self.actualizar_progreso(
                "Iniciando navegador...",
                total=total_placas,
                procesadas=0
            )
            
            options = configurar_chrome()
            self.driver = webdriver.Chrome(options=options)
            
            # Llegar a SIMIT
            self.actualizar_progreso("Accediendo a SIMIT...", total=total_placas, procesadas=0)
            
            if not self.llegar_a_simit(self.driver):
                raise Exception("No se pudo acceder a SIMIT")
            
            # Procesar cada placa
            for i, placa in enumerate(placas):
                if self.proceso_cancelado:
                    break
                
                self.actualizar_progreso(
                    f"Consultando placa {placa}...",
                    placa_actual=placa,
                    total=total_placas,
                    procesadas=i
                )
                
                if self.buscar_placa(self.driver, placa):
                    screenshot = self.capturar_pantalla(self.driver, placa)
                    multas = self.extraer_multas(self.driver)
                    
                    self.resultados.append({
                        'placa': placa,
                        'multas': multas,
                        'screenshot': screenshot,
                        'estado': 'Consultado'
                    })
                else:
                    self.resultados.append({
                        'placa': placa,
                        'multas': ['Error en consulta'],
                        'screenshot': None,
                        'estado': 'Error'
                    })
                
                self.actualizar_progreso(
                    f"Placa {placa} procesada",
                    placa_actual=placa,
                    total=total_placas,
                    procesadas=i+1
                )
            
            # Cerrar navegador
            self.driver.quit()
            
            # Generar Excel
            archivo_excel = self.generar_excel()
            
            progreso_actual.update({
                'estado': 'completed',
                'mensaje': '¡Proceso completado exitosamente!',
                'porcentaje': 100,
                'archivo_excel': archivo_excel
            })
            
        except Exception as e:
            print(f"❌ Error en proceso: {e}")
            if self.driver:
                self.driver.quit()
            
            progreso_actual.update({
                'estado': 'error',
                'mensaje': f'Error: {str(e)}'
            })

    def generar_excel(self):
        """Generar archivo Excel con los resultados"""
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "Reporte SIMIT"
            
            # Encabezados
            headers = ['Placa', 'Estado', 'Multas', 'Captura']
            ws.append(headers)
            
            # Estilo de encabezados
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
                cell.alignment = Alignment(horizontal='center')
            
            # Agregar datos
            fila_actual = 2
            for resultado in self.resultados:
                ws[f'A{fila_actual}'] = resultado['placa']
                ws[f'B{fila_actual}'] = resultado['estado']
                ws[f'C{fila_actual}'] = '\n'.join(resultado['multas'][:3])
                
                # Agregar imagen si existe
                if resultado['screenshot'] and os.path.exists(resultado['screenshot']):
                    try:
                        img = XLImage(resultado['screenshot'])
                        img.width = 300
                        img.height = 200
                        ws.add_image(img, f'D{fila_actual}')
                        ws.row_dimensions[fila_actual].height = 150
                    except Exception as e:
                        print(f"⚠️ Error agregando imagen: {e}")
                
                fila_actual += 1
            
            # Ajustar columnas
            ws.column_dimensions['A'].width = 15
            ws.column_dimensions['B'].width = 15
            ws.column_dimensions['C'].width = 50
            ws.column_dimensions['D'].width = 40
            
            # Guardar archivo
            filename = f"reporte_simit_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            wb.save(filename)
            
            return filename
        except Exception as e:
            print(f"❌ Error generando Excel: {e}")
            return None

# === RUTAS DE LA API ===

@app.route('/health', methods=['GET'])
def health():
    """Endpoint para verificar que el servidor está funcionando"""
    return jsonify({'status': 'ok', 'message': 'Servidor funcionando correctamente'})

@app.route('/iniciar_proceso', methods=['POST'])
def iniciar_proceso():
    """Iniciar el proceso de búsqueda"""
    global progreso_actual
    
    try:
        limpiar_proceso_si_colgado()
        
        if progreso_actual['estado'] == 'processing':
            return jsonify({
                'success': False,
                'error': 'Ya hay un proceso en ejecución'
            }), 400
        
        data = request.get_json()
        placas = data.get('placas', '')
        
        if not placas:
            return jsonify({
                'success': False,
                'error': 'No se proporcionaron placas'
            }), 400
        
        # Reiniciar estado
        progreso_actual.update({
            'estado': 'processing',
            'mensaje': 'Iniciando proceso...',
            'placa_actual': '',
            'total': 0,
            'procesadas': 0,
            'porcentaje': 0,
            'resultados': [],
            'archivo_excel': '',
            'inicio_proceso': datetime.now()
        })
        
        # Iniciar proceso en un hilo separado
        scraper = SimitScraper()
        thread = threading.Thread(target=scraper.procesar_placas, args=(placas,))
        thread.daemon = True
        thread.start()
        
        return jsonify({'success': True, 'message': 'Proceso iniciado'})
        
    except Exception as e:
        return jsonify({
            'success': False,
            'error': str(e)
        }), 500

@app.route('/progreso', methods=['GET'])
def obtener_progreso():
    """Obtener el progreso actual del proceso"""
    return jsonify(progreso_actual)

@app.route('/descargar_excel', methods=['GET'])
def descargar_excel():
    """Descargar el archivo Excel generado"""
    try:
        archivo = progreso_actual.get('archivo_excel')
        
        if not archivo or not os.path.exists(archivo):
            return jsonify({
                'success': False,
                'error': 'Archivo no encontrado'
            }), 404
        
        return send_file(
            archivo,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name=f'reporte_simit_{datetime.now().strftime("%Y%m%d")}.xlsx'
        )
    except Exception as e:
        return jsonify({
            'success': False,
            'error': str(e)
        }), 500

@app.route('/')
def index():
    """Ruta principal - info del API"""
    return jsonify({
        'nombre': 'API SIMIT Scraper',
        'version': '1.0',
        'endpoints': {
            '/health': 'GET - Verificar estado del servidor',
            '/iniciar_proceso': 'POST - Iniciar búsqueda de placas',
            '/progreso': 'GET - Obtener progreso actual',
            '/descargar_excel': 'GET - Descargar reporte Excel'
        }
    })

if __name__ == '__main__':
    port = int(os.environ.get("PORT", 10000))
    app.run(debug=False, host='0.0.0.0', port=port)
