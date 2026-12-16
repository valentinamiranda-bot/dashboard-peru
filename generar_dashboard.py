from datetime import datetime, timedelta
import json
import os
import time
import pandas as pd
import requests

# ==========================================
# 1. CONFIGURACIÓN Y RUTAS CON HISTORIAL
# ==========================================
DIRECTORIO_ACTUAL = os.path.dirname(os.path.abspath(__file__))

# Rutas de los archivos Excel locales
EXCEL_MAIN = os.path.join(DIRECTORIO_ACTUAL, "Ordenes_Listas_Dashboard.xlsx")
EXCEL_PENDING = os.path.join(
    DIRECTORIO_ACTUAL, "Tareas_Pendientes_Dashboard.xlsx"
)

# Carpeta y nombrado para el Historial de Dashboards
CARPETA_HISTORIAL = os.path.join(DIRECTORIO_ACTUAL, "Historial_Dashboards")
if not os.path.exists(CARPETA_HISTORIAL):
    os.makedirs(CARPETA_HISTORIAL)

timestamp_actual = datetime.now().strftime("%Y-%m-%d_%H-%M")
RUTA_HISTORIAL_HTML = os.path.join(
    CARPETA_HISTORIAL, f"Dashboard_{timestamp_actual}.html"
)
OUTPUT_HTML_PRINCIPAL = os.path.join(DIRECTORIO_ACTUAL, "index.html")

# Credenciales de API Fracttal
CLIENT_ID = os.environ.get("FRACTTAL_CLIENT_ID")
CLIENT_SECRET = os.environ.get("FRACTTAL_CLIENT_SECRET")

URL_TOKEN = "https://app.fracttal.com/oauth/token"
URL_ORDENES = "https://app.fracttal.com/api/work_orders"
URL_TAREAS_PENDIENTES = "https://app.fracttal.com/api/tasks_todo"

# ==========================================
# 2. AUTENTICACIÓN Y DESCARGA API FRACTTAL
# ==========================================
def obtener_token():
    print("🔐 Autenticando con la API de Fracttal...")
    payload = {
        "grant_type": "client_credentials",
        "client_id": CLIENT_ID,
        "client_secret": CLIENT_SECRET,
    }
    respuesta = requests.post(URL_TOKEN, data=payload)
    if respuesta.status_code == 200:
        print("✅ Token obtenido exitosamente.")
        return respuesta.json().get("access_token")
    print(f"❌ Error al obtener token: {respuesta.text}")
    return None

def descargar_por_lotes(url, token, params_extra=None):
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json",
    }
    registros, limite, posicion_inicio = [], 100, 0
    max_reintentos = 3  # Si la API falla, lo intentará 3 veces antes de rendirse

    while True:
        params = {"start": posicion_inicio, "limit": limite}
        if params_extra:
            params.update(params_extra)

        reintentos = 0
        exito_lote = False

        while reintentos < max_reintentos:
            respuesta = requests.get(url, headers=headers, params=params)
            
            if respuesta.status_code == 200:
                lote = respuesta.json().get("data", [])
                
                if not lote:
                    return registros  # Ya no hay más datos, terminamos
                
                registros.extend(lote)
                print(f"   📥 Descargados {len(registros)} registros...", end="\r")
                
                if len(lote) < limite:
                    return registros  # Último lote era menor a 100, terminamos
                    
                posicion_inicio += limite
                exito_lote = True
                
                # Aumentamos un poquito la pausa para no saturar a Fracttal
                time.sleep(0.2) 
                break  # Sale del ciclo de reintentos y va por el siguiente lote
                
            elif respuesta.status_code == 429:
                reintentos += 1
                print(f"\n⚠️ Fracttal pide que vayamos más lento (Error 429). Esperando 5 seg... (Intento {reintentos}/{max_reintentos})")
                time.sleep(5)
                
            else:
                reintentos += 1
                print(f"\n⚠️ Micro-corte o error {respuesta.status_code} en Fracttal. Reintentando... (Intento {reintentos}/{max_reintentos})")
                time.sleep(3)
        
        # Si después de 3 intentos el lote falló, se detiene todo para no entrar en un bucle infinito
        if not exito_lote:
         raise RuntimeError(f"❌ Descarga incompleta: se detuvo en {len(registros)} registros tras fallar {max_reintentos} veces seguidas.")

    return registros

def descargar_archivos_crudos(token):
    print("\n🚀 [Órdenes] Descargando histórico completo desde Fracttal...")
    reg_ordenes = descargar_por_lotes(URL_ORDENES, token)
    if reg_ordenes:
        df_ordenes = pd.DataFrame(reg_ordenes)
        df_ordenes.to_excel(EXCEL_MAIN, index=False)
        print(f"✅ Órdenes guardadas en: {EXCEL_MAIN}")

    if not reg_ordenes:
        raise RuntimeError("❌ No se descargaron órdenes de trabajo desde Fracttal.")
        df_ordenes = pd.DataFrame(reg_ordenes)
        df_ordenes.to_excel(EXCEL_MAIN, index=False)
    
    print("\n🚀 [Tareas Pendientes] Descargando histórico completo...")
    params_tareas = {"since": "2000-01-01T00:00:00Z", "until": "2030-12-31T23:59:59Z"}
    reg_tareas = descargar_por_lotes(URL_TAREAS_PENDIENTES, token, params_tareas)
    if reg_tareas:
        df_tareas = pd.DataFrame(reg_tareas)
        df_tareas.to_excel(EXCEL_PENDING, index=False)
        print(f"✅ Tareas guardadas en: {EXCEL_PENDING}")

    if not reg_tareas:
        raise RuntimeError("❌ No se descargaron tareas pendientes desde Fracttal.")
        df_tareas = pd.DataFrame(reg_tareas)
        df_tareas.to_excel(EXCEL_MAIN, index=False)

# ==========================================
# 3. PROCESAMIENTO DE DATOS Y GENERACIÓN HTML
# ==========================================
def generar_dashboard_html():
    print("\n⚙️ Procesando datos y generando Dashboard HTML...")
    
    if not os.path.exists(EXCEL_MAIN) or not os.path.exists(EXCEL_PENDING):
        print("❌ Faltan archivos Excel para procesar.")
        return

    df_ot = pd.read_excel(EXCEL_MAIN)
    df_tareas = pd.read_excel(EXCEL_PENDING)

    cols_ot = ['id_status_work_order', 'tasks_log_task_type_main', 'parent_description', 
               'cal_date_maintenance', 'tasks_log_types_2_description', 'tasks_log_task_type_2_description',
               'tasks_log_types_description', 'id_status_work_order_task', 'user_assigned', 'id_work_orders_tasks']
    
    cols_tareas = ['id', 'parent_description', 'tasks_types_main_description', 'tasks_types_description', 
                   'tasks_types_2_description', 'tasks_type_2_description', 'group_task_description', 'delay', 'cal_date_maintenance', 'item_description']

    df_ot = df_ot[[c for c in cols_ot if c in df_ot.columns]].fillna("")
    df_tareas = df_tareas[[c for c in cols_tareas if c in df_tareas.columns]].fillna("")

    json_ot = json.dumps(df_ot.to_dict(orient="records"), ensure_ascii=False)
    json_tareas = json.dumps(df_tareas.to_dict(orient="records"), ensure_ascii=False)

    try:
        from zoneinfo import ZoneInfo
        ahora_chile = datetime.now(ZoneInfo("America/Santiago"))
    except Exception:
        ahora_chile = datetime.now()
    fecha_actualizacion = ahora_chile.strftime("%d/%m/%Y a las %H:%M hrs")

    html_content = f"""<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Dashboard de Operaciones - Matriz de Tareas</title>
    <script src="https://cdn.tailwindcss.com"></script>
    <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
    <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css">
    <style>
        table {{ border-collapse: collapse; width: 100%; }}
        th, td {{ border: 1px solid #e5e7eb; padding: 12px; text-align: center; }}
        th {{ background-color: #f9fafb; color: #374151; font-weight: 600; }}
        .row-header {{ background-color: #f3f4f6; text-align: left; font-weight: 600; }}
        .cell-empty {{ color: #9ca3af; }}
        .cell-total {{ font-weight: bold; background-color: #f9fafb; }}
        .filter-box {{ max-height: 120px; overflow-y: auto; scrollbar-width: thin; }}
        /* Animación para el click en las tarjetas */
        .card-clickable {{ transition: all 0.2s ease-in-out; cursor: pointer; }}
        .card-clickable:hover {{ transform: translateY(-2px); shadow: md; }}
        .card-selected {{ border-color: #3b82f6 !important; background-color: #eff6ff !important; box-shadow: 0 4px 6px -1px rgba(59, 130, 246, 0.2); }}
    </style>
</head>
<body class="bg-gray-50 font-sans text-gray-800">

    <header class="bg-white shadow-sm p-4 sticky top-0 z-10">
        <div class="max-w-7xl mx-auto flex flex-col xl:flex-row justify-between items-start xl:items-center gap-6">
            <div class="flex items-center gap-3">
                <div class="p-3 bg-blue-600 text-white rounded-lg"><i class="fa-solid fa-chart-line text-xl"></i></div>
                <div>
                    <h1 class="text-2xl font-bold text-gray-800">Dashboard de Tareas y OTs</h1>
                    <p class="text-xs text-gray-500 mt-1">Selecciona múltiples opciones en los filtros para segmentar los datos</p>
                    <p class="text-xs text-blue-600 font-semibold mt-1">
                        <i class="fa-regular fa-clock mr-1"></i>Última actualización: {fecha_actualizacion}
                    </p>
                </div>
            </div>
            
            <div class="flex flex-wrap gap-3 w-full xl:w-auto">
                <div class="flex flex-col w-48">
                    <label class="text-xs font-semibold text-gray-600 mb-1">Filtro Malls</label>
                    <div id="mallFilter" class="border border-gray-300 rounded-lg filter-box p-2 bg-white text-sm shadow-inner"></div>
                </div>
                <div class="flex flex-col w-48">
                    <label class="text-xs font-semibold text-gray-600 mb-1">Filtro Tipos</label>
                    <div id="typeFilter" class="border border-gray-300 rounded-lg filter-box p-2 bg-white text-sm shadow-inner"></div>
                </div>
                <div class="flex flex-col w-48">
                    <label class="text-xs font-semibold text-gray-600 mb-1">Filtro Especialidad</label>
                    <div id="espFilter" class="border border-gray-300 rounded-lg filter-box p-2 bg-white text-sm shadow-inner"></div>
                </div>
                <div class="flex flex-col w-44">
                    <label class="text-xs font-semibold text-gray-600 mb-1">Filtro Fechas</label>
                    <div id="dateFilter" class="border border-gray-300 rounded-lg filter-box p-2 bg-white text-sm shadow-inner"></div>
                </div>
            </div>
        </div>
    </header>

    <main class="max-w-7xl mx-auto p-4 mt-4">

        <!-- NOTA ACLARATORIA -->
        <div class="bg-blue-50 border-l-4 border-blue-500 text-blue-900 p-3 rounded-r-lg shadow-sm mb-6 flex items-start gap-3">
            <i class="fa-solid fa-circle-info text-blue-500 mt-0.5 text-base"></i>
            <p class="text-xs sm:text-sm leading-relaxed">
                <span class="font-bold">Nota:</span> Fracttal agrupa la vista en Órdenes de Trabajo (OT), las cuales suelen contener múltiples tareas en su interior. Nuestro dashboard, en cambio, extrae el detalle de las Tareas individuales. Por eso el volumen en el dashboard siempre será mayor.
            </p>
        </div>
    
        <!-- KPIs SUPERIORES (7 Tarjetas) -->
        <div class="grid grid-cols-2 md:grid-cols-4 lg:grid-cols-7 gap-4 mb-6">
            <!-- Total Tareas -->
            <div class="bg-white p-4 rounded-xl shadow-sm border-t-4 border-blue-600 relative">
                <div class="flex justify-between items-start">
                    <p class="text-[10px] text-gray-500 font-bold uppercase">Total Tareas</p>
                    <div class="flex items-center gap-1.5">
                        <i class="fa-solid fa-list-check text-gray-300 text-lg"></i>
                        <div class="relative group">
                            <i class="fa-solid fa-circle-info text-gray-400 hover:text-blue-600 text-xs cursor-help transition-colors"></i>
                            <div class="invisible opacity-0 group-hover:visible group-hover:opacity-100 transition-all duration-200 absolute left-0 md:left-auto md:right-0 top-6 z-50 w-56 p-2.5 bg-gray-800 text-white text-[11px] leading-snug rounded-lg shadow-lg pointer-events-none font-normal normal-case">
                                Suma total de todas las tareas (con y sin OT asignada) según los filtros seleccionados.
                            </div>
                        </div>
                    </div>
                </div>
                <h2 class="text-3xl font-bold mt-1 text-gray-800" id="kpi-total">0</h2>
            </div>

            <!-- Pendientes -->
            <div class="bg-white p-4 rounded-xl shadow-sm border-t-4 border-yellow-400 relative">
                <div class="flex justify-between items-start">
                    <p class="text-[10px] text-gray-500 font-bold uppercase">Pendientes</p>
                    <div class="flex items-center gap-1.5">
                        <i class="fa-solid fa-triangle-exclamation text-gray-300 text-lg"></i>
                        <div class="relative group">
                            <i class="fa-solid fa-circle-info text-gray-400 hover:text-yellow-600 text-xs cursor-help transition-colors"></i>
                            <div class="invisible opacity-0 group-hover:visible group-hover:opacity-100 transition-all duration-200 absolute right-0 top-6 z-50 w-56 p-2.5 bg-gray-800 text-white text-[11px] leading-snug rounded-lg shadow-lg pointer-events-none font-normal normal-case">
                                Tareas sin OT asignada + Tareas "Sin iniciar" dentro de cualquier OT.
                            </div>
                        </div>
                    </div>
                </div>
                <div class="flex items-baseline gap-2 mt-1">
                    <h2 class="text-3xl font-bold text-yellow-600" id="kpi-pendientes-pct">0%</h2>
                    <span class="text-sm font-semibold text-yellow-700 bg-yellow-50 px-2 py-0.5 rounded" id="kpi-pendientes">0</span>
                </div>
            </div>

            <!-- En Proceso -->
            <div class="bg-white p-4 rounded-xl shadow-sm border-t-4 border-orange-500 relative">
                <div class="flex justify-between items-start">
                    <p class="text-[10px] text-gray-500 font-bold uppercase">En Proceso</p>
                    <div class="flex items-center gap-1.5">
                        <i class="fa-solid fa-person-digging text-gray-300 text-lg"></i>
                        <div class="relative group">
                            <i class="fa-solid fa-circle-info text-gray-400 hover:text-orange-600 text-xs cursor-help transition-colors"></i>
                            <div class="invisible opacity-0 group-hover:visible group-hover:opacity-100 transition-all duration-200 absolute right-0 top-6 z-50 w-56 p-2.5 bg-gray-800 text-white text-[11px] leading-snug rounded-lg shadow-lg pointer-events-none font-normal normal-case">
                                Tareas "En progreso" + Tareas "Pausadas" + Tareas "Finalizadas" pero que están dentro de una OT en proceso.
                            </div>
                        </div>
                    </div>
                </div>
                <div class="flex items-baseline gap-2 mt-1">
                    <h2 class="text-3xl font-bold text-orange-600" id="kpi-proceso-pct">0%</h2>
                    <span class="text-sm font-semibold text-orange-700 bg-orange-50 px-2 py-0.5 rounded" id="kpi-proceso">0</span>
                </div>
            </div>

            <!-- En Revisión -->
            <div class="bg-white p-4 rounded-xl shadow-sm border-t-4 border-purple-500 relative">
                <div class="flex justify-between items-start">
                    <p class="text-[10px] text-gray-500 font-bold uppercase">En revisión</p>
                    <div class="flex items-center gap-1.5">
                        <i class="fa-solid fa-magnifying-glass text-gray-300 text-lg"></i>
                        <div class="relative group">
                            <i class="fa-solid fa-circle-info text-gray-400 hover:text-purple-600 text-xs cursor-help transition-colors"></i>
                            <div class="invisible opacity-0 group-hover:visible group-hover:opacity-100 transition-all duration-200 absolute right-0 top-6 z-50 w-56 p-2.5 bg-gray-800 text-white text-[11px] leading-snug rounded-lg shadow-lg pointer-events-none font-normal normal-case">
                                Tareas "Finalizadas" que están dentro de una OT en revisión.
                            </div>
                        </div>
                    </div>
                </div>
                <div class="flex items-baseline gap-2 mt-1">
                    <h2 class="text-3xl font-bold text-purple-600" id="kpi-revision-pct">0%</h2>
                    <span class="text-sm font-semibold text-purple-700 bg-purple-50 px-2 py-0.5 rounded" id="kpi-revision">0</span>
                </div>
            </div>

            <!-- Finalizadas -->
            <div class="bg-white p-4 rounded-xl shadow-sm border-t-4 border-green-500 relative">
                <div class="flex justify-between items-start">
                    <p class="text-[10px] text-gray-500 font-bold uppercase">Finalizadas</p>
                    <div class="flex items-center gap-1.5">
                        <i class="fa-solid fa-check-double text-gray-300 text-lg"></i>
                        <div class="relative group">
                            <i class="fa-solid fa-circle-info text-gray-400 hover:text-green-600 text-xs cursor-help transition-colors"></i>
                            <div class="invisible opacity-0 group-hover:visible group-hover:opacity-100 transition-all duration-200 absolute right-0 top-6 z-50 w-56 p-2.5 bg-gray-800 text-white text-[11px] leading-snug rounded-lg shadow-lg pointer-events-none font-normal normal-case">
                                Tareas "Finalizadas" que están dentro de una OT finalizada.
                            </div>
                        </div>
                    </div>
                </div>
                <div class="flex items-baseline gap-2 mt-1">
                    <h2 class="text-3xl font-bold text-green-600" id="kpi-finalizadas-pct">0%</h2>
                    <span class="text-sm font-semibold text-green-700 bg-green-50 px-2 py-0.5 rounded" id="kpi-finalizadas">0</span>
                </div>
            </div>

            <!-- Canceladas -->
            <div class="bg-white p-4 rounded-xl shadow-sm border-t-4 border-red-500 relative">
                <div class="flex justify-between items-start">
                    <p class="text-[10px] text-gray-500 font-bold uppercase">Canceladas</p>
                    <div class="flex items-center gap-1.5">
                        <i class="fa-solid fa-ban text-gray-300 text-lg"></i>
                        <div class="relative group">
                            <i class="fa-solid fa-circle-info text-gray-400 hover:text-red-600 text-xs cursor-help transition-colors"></i>
                            <div class="invisible opacity-0 group-hover:visible group-hover:opacity-100 transition-all duration-200 absolute right-0 top-6 z-50 w-56 p-2.5 bg-gray-800 text-white text-[11px] leading-snug rounded-lg shadow-lg pointer-events-none font-normal normal-case">
                                Todas las tareas (independiente de su estado interno) que estén dentro de una OT cancelada.
                            </div>
                        </div>
                    </div>
                </div>
                <div class="flex items-baseline gap-2 mt-1">
                    <h2 class="text-3xl font-bold text-red-600" id="kpi-canceladas-pct">0%</h2>
                    <span class="text-sm font-semibold text-red-700 bg-red-50 px-2 py-0.5 rounded" id="kpi-canceladas">0</span>
                </div>
            </div>

            <!-- Atrasadas -->
            <div class="bg-white p-4 rounded-xl shadow-sm border-t-4 border-red-800 relative">
                <div class="flex justify-between items-start">
                    <p class="text-[10px] text-gray-500 font-bold uppercase">Atrasadas</p>
                    <div class="flex items-center gap-1.5">
                        <i class="fa-solid fa-clock text-gray-300 text-lg"></i>
                        <div class="relative group">
                            <i class="fa-solid fa-circle-info text-gray-400 hover:text-red-800 text-xs cursor-help transition-colors"></i>
                            <div class="invisible opacity-0 group-hover:visible group-hover:opacity-100 transition-all duration-200 absolute right-0 top-6 z-50 w-56 p-2.5 bg-gray-800 text-white text-[11px] leading-snug rounded-lg shadow-lg pointer-events-none font-normal normal-case">
                                Tareas pendientes sin OT asignada que presentan retraso (delay mayor a 0) respecto a su fecha programada.
                            </div>
                        </div>
                    </div>
                </div>
                <div class="flex items-baseline gap-2 mt-1">
                    <h2 class="text-3xl font-bold text-red-800" id="kpi-atrasadas-pct">0%</h2>
                    <span class="text-sm font-semibold text-red-900 bg-red-100 px-2 py-0.5 rounded" id="kpi-atrasadas">0</span>
                </div>
            </div>
        </div>

        <!-- GRÁFICO POR MALL (Ordenado) -->
        <div class="bg-white p-4 rounded-xl shadow-sm border border-gray-100 mb-6">
            <h3 class="font-bold text-gray-700 mb-4"><i class="fa-solid fa-chart-bar mr-2 text-blue-500"></i>Estado de Tareas por Mall (Ordenado por % Finalizado)</h3>
            <div class="relative w-full" style="height: 450px;">
                <canvas id="barChart"></canvas>
            </div>
        </div>

        <!-- RANKING DETALLADO -->
        <div class="bg-white p-4 rounded-xl shadow-sm border border-gray-100 mb-6 overflow-x-auto">
            <h3 class="font-bold text-gray-700 mb-4"><i class="fa-solid fa-trophy mr-2 text-yellow-500"></i>Desglose y Ranking por Mall</h3>
            <table class="min-w-full text-sm text-center border-collapse">
                <thead class="bg-gray-50 text-gray-600 uppercase text-xs">
                    <tr>
                        <th class="p-3 text-left">Mall</th>
                        <th class="p-3">Total</th>
                        <th class="p-3 text-yellow-600">Pendientes</th>
                        <th class="p-3 text-orange-600">En Proceso</th>
                        <th class="p-3 text-purple-600">Revisión</th>
                        <th class="p-3 text-green-600">Finalizadas</th>
                        <th class="p-3 text-red-600">Canceladas</th>
                        <th class="p-3 text-red-800">Atrasadas</th>
                        <th class="p-3 text-green-700 bg-green-50 rounded-tr-lg">% Fin.</th>
                    </tr>
                </thead>
                <tbody id="ranking-body" class="divide-y divide-gray-100"></tbody>
            </table>
        </div>

        <!-- AVANCE POR ESPECIALIDAD -->
        <div class="bg-white p-4 rounded-xl shadow-sm border border-gray-100 mb-6">
            <h3 class="font-bold text-gray-700 mb-4"><i class="fa-solid fa-layer-group mr-2 text-indigo-500"></i>Gestión por Especialidad (Avance)</h3>
            <div id="especialidad-container" class="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-4">
                <!-- Se rellena con JavaScript -->
            </div>
        </div>

        <!-- AVANCE POR PERIODICIDAD -->
        <div class="bg-white p-4 rounded-xl shadow-sm border border-gray-100 mb-6">
            <h3 class="font-bold text-gray-700 mb-4"><i class="fa-solid fa-calendar-days mr-2 text-teal-500"></i>Gestión por Periodicidad (Avance)</h3>
            <div id="periodicidad-container" class="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-4">
                <!-- Se rellena con JavaScript -->
            </div>
        </div>

        <!-- SECCIÓN GRÁFICO POR TIPO Y MATRIZ -->
        <div class="grid grid-cols-1 xl:grid-cols-4 gap-6 mb-6">
            <div class="xl:col-span-1 bg-white p-4 rounded-xl shadow-sm border border-gray-100">
                <h3 class="font-bold text-gray-700 mb-4"><i class="fa-solid fa-wrench mr-2 text-indigo-500"></i>Distribución por Tipo</h3>
                <div class="relative w-full" style="height: 300px;">
                    <canvas id="typeChart"></canvas>
                </div>
            </div>
            
            <div class="xl:col-span-3 bg-white p-6 rounded-xl shadow-sm overflow-x-auto border border-gray-100">
                <h3 class="font-bold text-gray-700 mb-4"><i class="fa-solid fa-table-cells mr-2 text-blue-500"></i>Matriz Detallada</h3>
                <table class="min-w-full text-sm">
                    <thead>
                        <tr>
                            <th>Estado OT \\ Estado Tarea</th>
                            <th>Tarea sin iniciar</th>
                            <th>Tarea en progreso</th>
                            <th>Tarea pausada</th>
                            <th>Tarea Finalizada</th>
                            <th>Tarea pendiente<br><span class="text-[10px] font-normal text-gray-500">(Archivo Tareas)</span></th>
                            <th class="cell-total">Total</th>
                        </tr>
                    </thead>
                    <tbody id="matrix-body"></tbody>
                </table>
            </div>
        </div>
    </main>

    <script>
        const rawTareas = {json_tareas};
        const rawOTs = {json_ot};
        
        let chartInstance = null;
        let typeChartInstance = null;

        const monthNames = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"];

        function fmt(num) {{ return num.toLocaleString('es-CL'); }}

        function extractMallName(path) {{
                    if (!path) return "MALLPLAZA NQS";
                    
                    // 1. Normalizamos a mayúsculas
                    let text = String(path).toUpperCase();
                    
                    // 2. Dividimos toda la ruta usando el slash "/"
                    let segments = text.split("/");
                    
                    // 3. Recorremos cada parte de la ruta
                    for (let i = 0; i < segments.length; i++) {{
                        let seg = segments[i].trim();
                        
                        // Buscamos que empiece con "MALLPLAZA " seguido de una letra o número.
                        // Esto descarta automáticamente cosas como "MALLPLAZA (MP)" porque empieza con paréntesis.
                        if (/^MALLPLAZA\s+[A-Z0-9]/.test(seg)) {{
                            return seg;
                        }}
                    }}
                    
                    return "MALLPLAZA NQS";
                }}

        function extractMonthYear(dateString) {{
            if(!dateString) return "Sin Fecha";
            const d = new Date(dateString);
            if(isNaN(d)) return "Sin Fecha";
            return `${{d.getFullYear()}}-${{String(d.getMonth() + 1).padStart(2, '0')}}`;
        }}

        function formatMonthYearLabel(val) {{
            if (val === "Sin Fecha") return val;
            const parts = val.split('-');
            if (parts.length === 2) {{
                const year = parts[0];
                const monthIndex = parseInt(parts[1], 10) - 1;
                return `${{monthNames[monthIndex]}} ${{year}}`;
            }}
            return val;
        }}

        const getFieldVal = (val1, val2, fallback) => {{
            let v = val1 || val2;
            if (v === undefined || v === null) return fallback;
            v = String(v).trim();
            if (v === "" || v.toLowerCase() === "nan" || v.toLowerCase() === "null") return fallback;
            return v;
        }};

        const dataTareas = rawTareas.map(t => ({{
            mall: extractMallName(t.parent_description),
            tipo: t.tasks_types_main_description || "Sin Tipo",
            mes_ano: extractMonthYear(t.cal_date_maintenance),
            delay: parseFloat(t.delay) || 0,
            especialidad: getFieldVal(t.tasks_types_2_description, t.tasks_type_2_description, "Sin Clasificación"),
            periodicidad: getFieldVal(t.tasks_types_description, null, "Sin Periodicidad")
        }}));

        const dataOTs = rawOTs.map(ot => ({{
            mall: extractMallName(ot.parent_description),
            tipo: ot.tasks_log_task_type_main || "Sin Tipo",
            mes_ano: extractMonthYear(ot.cal_date_maintenance),
            estado_ot: parseInt(ot.id_status_work_order) || 0,
            estado_tarea: parseInt(ot.id_status_work_order_task) || 0,
            especialidad: getFieldVal(ot.tasks_log_types_2_description, ot.tasks_log_task_type_2_description, "Sin Clasificación"),
            periodicidad: getFieldVal(ot.tasks_log_types_description, null, "Sin Periodicidad")
        }}));

        function populateCheckboxes(containerId, set, labelAll, isDate = false, defaultVal = null) {{
            const container = document.getElementById(containerId);
            const sortedVals = [...set].sort();
            
            // Verifica si el valor por defecto existe en los datos (ignora mayúsculas/minúsculas)
            const hasDefault = defaultVal && sortedVals.some(v => v.toLowerCase() === defaultVal.toLowerCase());
            
            let html = `<label class="block cursor-pointer hover:bg-blue-50 p-1 rounded font-semibold text-blue-700">
                <input type="checkbox" value="ALL" ${{hasDefault ? '' : 'checked'}} class="mr-2" onchange="handleCheckboxChange('${{containerId}}', 'ALL')">${{labelAll}}
            </label>`;
            
            sortedVals.forEach(val => {{
                const displayLabel = isDate ? formatMonthYearLabel(val) : val;
                const isChecked = hasDefault && val.toLowerCase() === defaultVal.toLowerCase() ? 'checked' : '';
                html += `<label class="block cursor-pointer hover:bg-gray-100 p-1 rounded text-gray-700">
                    <input type="checkbox" value="${{val}}" ${{isChecked}} class="mr-2" onchange="handleCheckboxChange('${{containerId}}', '${{val}}')">${{displayLabel}}
                </label>`;
            }});
            container.innerHTML = html;
        }}

        function handleCheckboxChange(containerId, changedValue) {{
            const container = document.getElementById(containerId);
            const checkboxes = container.querySelectorAll('input[type="checkbox"]');
            const cbAll = container.querySelector('input[value="ALL"]');
            
            if (changedValue === 'ALL') {{
                if (cbAll.checked) {{ checkboxes.forEach(cb => {{ if(cb.value !== 'ALL') cb.checked = false; }}); }}
            }} else {{ cbAll.checked = false; }}

            if (!Array.from(checkboxes).some(cb => cb.checked)) {{ cbAll.checked = true; }}
            renderMatrix();
        }}

        function getSelectedCheckboxes(containerId) {{
            const container = document.getElementById(containerId);
            const checked = Array.from(container.querySelectorAll('input[type="checkbox"]:checked')).map(cb => cb.value);
            return checked.includes('ALL') ? 'ALL' : checked;
        }}

        function initFilters() {{
            const malls = new Set([...dataTareas.map(d=>d.mall), ...dataOTs.map(d=>d.mall)]);
            const types = new Set([...dataTareas.map(d=>d.tipo), ...dataOTs.map(d=>d.tipo)]);
            const esps = new Set([...dataTareas.map(d=>d.especialidad), ...dataOTs.map(d=>d.especialidad)]);
            const dates = new Set([...dataTareas.map(d=>d.mes_ano), ...dataOTs.map(d=>d.mes_ano)]);
            
            populateCheckboxes('mallFilter', malls, 'Todos los Malls');
            populateCheckboxes('typeFilter', types, 'Todos los Tipos', false, 'PREVENTIVO');
            populateCheckboxes('espFilter', esps, 'Todas las Especialidades');
            populateCheckboxes('dateFilter', dates, 'Todas las Fechas', true, '2026-12');
        }}

        function renderMatrix() {{
            const fMall = getSelectedCheckboxes('mallFilter');
            const fType = getSelectedCheckboxes('typeFilter');
            const fEsp = getSelectedCheckboxes('espFilter');
            const fDate = getSelectedCheckboxes('dateFilter');

            const filterFn = d => 
                (fMall === 'ALL' || fMall.includes(d.mall)) && 
                (fType === 'ALL' || fType.includes(d.tipo)) && 
                (fEsp === 'ALL' || fEsp.includes(d.especialidad)) &&
                (fDate === 'ALL' || fDate.includes(d.mes_ano));

            const filteredTareas = dataTareas.filter(filterFn);
            const filteredOTs = dataOTs.filter(filterFn);

            // Calcular Datos de las Tarjetas de Especialidad
            const especialidadStats = {{}};
            
            filteredTareas.forEach(t => {{
                if (!especialidadStats[t.especialidad]) especialidadStats[t.especialidad] = {{ total: 0, finalizadas: 0 }};
                especialidadStats[t.especialidad].total++;
            }});

            filteredOTs.forEach(ot => {{
                if (!especialidadStats[ot.especialidad]) especialidadStats[ot.especialidad] = {{ total: 0, finalizadas: 0 }};
                especialidadStats[ot.especialidad].total++;
                if (ot.estado_ot === 3 && ot.estado_tarea === 3) {{ especialidadStats[ot.especialidad].finalizadas++; }}
            }});

            // Renderizar Tarjetas de Especialidad
            let espArray = Object.keys(especialidadStats).map(key => {{
                const st = especialidadStats[key];
                return {{ name: key, pct: st.total > 0 ? (st.finalizadas / st.total) * 100 : 0, finalizadas: st.finalizadas, total: st.total }};
            }});
            espArray.sort((a,b) => b.pct - a.pct);

            let espHtml = '';
            espArray.forEach(esp => {{
                const pctColor = esp.pct >= 90 ? 'bg-green-500' : 'bg-orange-500';
                const textColor = esp.pct >= 90 ? 'text-green-700' : 'text-orange-600';

                espHtml += `
                    <div class="border border-gray-200 rounded-lg p-3 shadow-sm bg-white">
                        <div class="flex justify-between items-center mb-1">
                            <span class="font-bold text-gray-700 text-xs uppercase truncate pr-2" title="${{esp.name}}">${{esp.name}}</span>
                            <span class="font-bold ${{textColor}} text-sm">${{esp.pct.toFixed(1)}}%</span>
                        </div>
                        <div class="flex justify-between items-center mb-1">
                            <span class="text-[10px] text-gray-400">Finalizadas / Total</span>
                            <span class="text-[11px] font-semibold text-gray-600">${{fmt(esp.finalizadas)}} / ${{fmt(esp.total)}}</span>
                        </div>
                        <div class="w-full bg-gray-100 rounded-full h-2.5">
                            <div class="${{pctColor}} h-2.5 rounded-full" style="width: ${{esp.pct}}%"></div>
                        </div>
                    </div>`;
            }});
            if (espHtml === '') espHtml = '<p class="text-sm text-gray-500 p-2 col-span-4">No hay datos para los filtros seleccionados.</p>';
            document.getElementById('especialidad-container').innerHTML = espHtml;

            const matrix = {{
                1: {{0: 0, 1: 0, 2: 0, 3: 0}}, 
                2: {{0: 0, 1: 0, 2: 0, 3: 0}}, 
                3: {{0: 0, 1: 0, 2: 0, 3: 0}}, 
                4: {{0: 0, 1: 0, 2: 0, 3: 0}}
            }};

            let kpiAtrasadas = 0;
            let countPrev = 0, countCorr = 0, countOtros = 0; 
            const mallStats = {{}};
            const periodicidadStats = {{}};

            const activeMalls = new Set([...filteredTareas.map(d=>d.mall), ...filteredOTs.map(d=>d.mall)]);
            activeMalls.forEach(m => {{
                mallStats[m] = {{ pendientes: 0, proceso: 0, finalizadas: 0, revision: 0, canceladas: 0, atrasadas: 0, totalParaRanking: 0, finParaRanking: 0 }};
            }});

            const categorizeType = (tipoStr) => {{
                const t = tipoStr.toLowerCase();
                if (t.includes('preventivo')) countPrev++;
                else if (t.includes('correctivo')) countCorr++;
                else countOtros++;
            }};

            filteredTareas.forEach(t => {{
                if(t.delay > 0) {{ kpiAtrasadas++; mallStats[t.mall].atrasadas++; }}
                mallStats[t.mall].pendientes++;
                mallStats[t.mall].totalParaRanking++;
                categorizeType(t.tipo);

                if (!periodicidadStats[t.periodicidad]) periodicidadStats[t.periodicidad] = {{ total: 0, finalizadas: 0 }};
                periodicidadStats[t.periodicidad].total++;
            }});

            filteredOTs.forEach(ot => {{
                // Solo se contabilizan en matrix y mallStats los registros con estados válidos (1-4 y 0-3)
                // Así se garantiza que la suma de la tabla y el gráfico sea IDÉNTICA a los KPIs y la Matriz.
                if (matrix[ot.estado_ot] && matrix[ot.estado_ot][ot.estado_tarea] !== undefined) {{
                    matrix[ot.estado_ot][ot.estado_tarea]++;
                    mallStats[ot.mall].totalParaRanking++;

                    if (ot.estado_ot === 4) {{
                        // Canceladas: matrix[4][0..3]
                        mallStats[ot.mall].canceladas++;
                    }} else if (ot.estado_ot === 3 && ot.estado_tarea === 3) {{
                        // Finalizadas: matrix[3][3]
                        mallStats[ot.mall].finalizadas++;
                        mallStats[ot.mall].finParaRanking++;
                    }} else if (ot.estado_ot === 2 && ot.estado_tarea === 3) {{
                        // En Revisión: matrix[2][3]
                        mallStats[ot.mall].revision++;
                    }} else if (
                        ot.estado_tarea === 1 || 
                        ot.estado_tarea === 2 || 
                        (ot.estado_ot === 1 && ot.estado_tarea === 3)
                    ) {{
                        // En Proceso: matrix[1..3][1] + matrix[1..3][2] + matrix[1][3]
                        mallStats[ot.mall].proceso++;
                    }} else if (ot.estado_tarea === 0) {{
                        // Pendientes: matrix[1..3][0] (+ tareasSinOT que ya se sumó en filteredTareas)
                        mallStats[ot.mall].pendientes++;
                    }}
                }}

                categorizeType(ot.tipo);

                if (!periodicidadStats[ot.periodicidad]) periodicidadStats[ot.periodicidad] = {{ total: 0, finalizadas: 0 }};
                periodicidadStats[ot.periodicidad].total++;
                if (ot.estado_ot === 3 && ot.estado_tarea === 3) {{ periodicidadStats[ot.periodicidad].finalizadas++; }}
            }});

            // RENDERIZAR TABLA MATRIZ
            const tareasSinOT = filteredTareas.length;
            const rowLabels = {{ 1: "OT en proceso", 2: "OT en revisión", 3: "OT finalizada", 4: "OT cancelada" }};
            
            let html = `
                <tr class="hover:bg-gray-50 border-b">
                    <td class="row-header">sin OT</td><td class="cell-empty">-</td><td class="cell-empty">-</td>
                    <td class="cell-empty">-</td><td class="cell-empty">-</td>
                    <td class="bg-yellow-100 text-yellow-800 font-semibold">${{fmt(tareasSinOT)}}</td><td class="cell-total">${{fmt(tareasSinOT)}}</td>
                </tr>`;

            let colTotals = {{ 0: 0, 1: 0, 2: 0, 3: 0 }};
            let grandTotal = tareasSinOT;

            for(let i = 1; i <= 4; i++) {{
                let rowSum = 0;
                for(let j = 0; j <= 3; j++) {{
                    rowSum += matrix[i][j];
                    colTotals[j] += matrix[i][j];
                }}
                grandTotal += rowSum;

                const getCellColorClass = (row, col) => {{
                    // OT cancelada (fila 4): Rojo
                    if (row === 4) return "bg-red-100 text-red-900";
                    // Pendientes: [1][0], [2][0], [3][0] -> Amarillo
                    if ((row === 1 || row === 2 || row === 3) && col === 0) return "bg-yellow-100 text-yellow-800 font-semibold";
                    // En Proceso: [1][1], [2][1], [3][1], [1][2], [2][2], [3][2], [1][3] -> Naranjo
                    if (((row === 1 || row === 2 || row === 3) && (col === 1 || col === 2)) || (row === 1 && col === 3)) return "bg-orange-100 text-orange-800 font-semibold";
                    // En Revisión: [2][3] -> Morado
                    if (row === 2 && col === 3) return "bg-purple-100 text-purple-800 font-semibold";
                    // Finalizadas: [3][3] -> Verde
                    if (row === 3 && col === 3) return "bg-green-100 text-green-800 font-semibold";
                    return "";
                }};

                const trClass = i === 4 ? "border-b hover:bg-red-50" : "border-b hover:bg-gray-50";
                const rowHeaderClass = i === 4 ? "row-header bg-red-100 text-red-900" : "row-header";
                const emptyClass = i === 4 ? "cell-empty bg-red-100" : "cell-empty";
                const totalClass = i === 4 ? "cell-total bg-red-100 text-red-900" : "cell-total";

                html += `
                    <tr class="${{trClass}}">
                        <td class="${{rowHeaderClass}}">${{rowLabels[i]}}</td>
                        <td class="${{getCellColorClass(i, 0)}}">${{fmt(matrix[i][0])}}</td>
                        <td class="${{getCellColorClass(i, 1)}}">${{fmt(matrix[i][1])}}</td>
                        <td class="${{getCellColorClass(i, 2)}}">${{fmt(matrix[i][2])}}</td>
                        <td class="${{getCellColorClass(i, 3)}}">${{fmt(matrix[i][3])}}</td>
                        <td class="${{emptyClass}}">-</td>
                        <td class="${{totalClass}}">${{fmt(rowSum)}}</td>
                    </tr>`;
            }}

            html += `
                <tr>
                    <td class="row-header cell-total text-base text-blue-800">Total</td>
                    <td class="cell-total text-base">${{fmt(colTotals[0])}}</td><td class="cell-total text-base">${{fmt(colTotals[1])}}</td>
                    <td class="cell-total text-base">${{fmt(colTotals[2])}}</td><td class="cell-total text-base">${{fmt(colTotals[3])}}</td>
                    <td class="cell-total text-base">${{fmt(tareasSinOT)}}</td><td class="cell-total text-lg bg-blue-100 text-blue-900">${{fmt(grandTotal)}}</td>
                </tr>`;

            document.getElementById('matrix-body').innerHTML = html;

            // ACTUALIZACIÓN DE KPIs GLOBALES
            const totalTareas = grandTotal;
            const totalPendientes = matrix[1][0] + matrix[2][0] + matrix[3][0] + tareasSinOT; 
            const totalEnProceso = matrix[1][1] + matrix[2][1] + matrix[3][1] + matrix[1][2] + matrix[2][2] + matrix[3][2] + matrix[1][3]; 
            const totalFinalizadas = matrix[3][3];
            const totalEnRevision = matrix[2][3];
            const totalCanceladas = matrix[4][0] + matrix[4][1] + matrix[4][2] + matrix[4][3];

            const setKpi = (id, num, total) => {{
                const pct = total > 0 ? ((num / total) * 100).toFixed(1) : 0;
                document.getElementById(id).innerText = fmt(num);
                document.getElementById(id + '-pct').innerText = pct + '%';
            }};

            document.getElementById('kpi-total').innerText = fmt(totalTareas);
            setKpi('kpi-pendientes', totalPendientes, totalTareas);
            setKpi('kpi-proceso', totalEnProceso, totalTareas);
            setKpi('kpi-finalizadas', totalFinalizadas, totalTareas);
            setKpi('kpi-revision', totalEnRevision, totalTareas);
            setKpi('kpi-canceladas', totalCanceladas, totalTareas);
            setKpi('kpi-atrasadas', kpiAtrasadas, totalTareas);

            // RENDERIZAR AVANCE POR PERIODICIDAD (Aplicando filtro final)
            let perArray = Object.keys(periodicidadStats).map(key => {{
                const st = periodicidadStats[key];
                return {{ name: key, pct: st.total > 0 ? (st.finalizadas / st.total) * 100 : 0, finalizadas: st.finalizadas, total: st.total }};
            }});
            perArray.sort((a,b) => b.pct - a.pct);

            let perHtml = '';
            perArray.forEach(per => {{
                const colorClass = per.pct >= 90 ? 'bg-teal-500' : 'bg-orange-500';
                const textColor = per.pct >= 90 ? 'text-teal-700' : 'text-orange-600';
                perHtml += `
                    <div class="border border-gray-200 rounded-lg p-3 shadow-sm bg-white">
                        <div class="flex justify-between items-center mb-1">
                            <span class="font-bold text-gray-700 text-xs uppercase truncate pr-2" title="${{per.name}}">${{per.name}}</span>
                            <span class="font-bold ${{textColor}} text-sm">${{per.pct.toFixed(1)}}%</span>
                        </div>
                        <div class="flex justify-between items-center mb-1">
                            <span class="text-[10px] text-gray-400">Finalizadas / Total</span>
                            <span class="text-[11px] font-semibold text-gray-600">${{fmt(per.finalizadas)}} / ${{fmt(per.total)}}</span>
                        </div>
                        <div class="w-full bg-gray-100 rounded-full h-2.5">
                            <div class="${{colorClass}} h-2.5 rounded-full" style="width: ${{per.pct}}%"></div>
                        </div>
                    </div>`;
            }});
            if (perHtml === '') perHtml = '<p class="text-sm text-gray-500 p-2 col-span-4">No hay periodicidades para los filtros actuales.</p>';
            document.getElementById('periodicidad-container').innerHTML = perHtml;

            // RANKING Y GRÁFICOS ORDENADOS
            let rankArray = [];
            activeMalls.forEach(m => {{
                let st = mallStats[m];
                let pct = st.totalParaRanking > 0 ? (st.finParaRanking / st.totalParaRanking) * 100 : 0;
                rankArray.push({{ 
                    mall: m, pct: pct, 
                    total: st.totalParaRanking,
                    pendientes: st.pendientes, 
                    proceso: st.proceso, 
                    finalizadas: st.finalizadas, 
                    revision: st.revision, 
                    canceladas: st.canceladas,
                    atrasadas: st.atrasadas
                }});
            }});

            rankArray.sort((a,b) => b.pct - a.pct);

            let rankHtml = '';
            rankArray.forEach((r, idx) => {{
                rankHtml += `
                    <tr class="hover:bg-blue-50 border-b border-gray-100 transition-colors">
                        <td class="p-3 text-left font-semibold text-gray-700">${{idx + 1}}. ${{r.mall}}</td>
                        <td class="p-3 font-medium">${{fmt(r.total)}}</td>
                        <td class="p-3 text-yellow-600">${{fmt(r.pendientes)}}</td>
                        <td class="p-3 text-orange-600">${{fmt(r.proceso)}}</td>
                        <td class="p-3 text-purple-600">${{fmt(r.revision)}}</td>
                        <td class="p-3 text-green-600 font-bold">${{fmt(r.finalizadas)}}</td>
                        <td class="p-3 text-red-600">${{fmt(r.canceladas)}}</td>
                        <td class="p-3 font-bold text-red-800">${{fmt(r.atrasadas)}}</td>
                        <td class="p-3 font-bold bg-green-50 text-green-700">${{r.pct.toFixed(1)}}%</td>
                    </tr>`;
            }});
            if (rankHtml === '') rankHtml = '<tr><td colspan="9" class="p-4 text-gray-500">No hay datos con los filtros seleccionados</td></tr>';
            document.getElementById('ranking-body').innerHTML = rankHtml;

            let chartLabels = [];
            let dataFin = [], dataPend = [], dataProc = [], dataRev = [], dataCanc = [], dataPct = [];

            rankArray.forEach(r => {{
                chartLabels.push(r.mall);
                dataFin.push(r.finalizadas);
                dataPend.push(r.pendientes);
                dataProc.push(r.proceso);
                dataRev.push(r.revision);
                dataCanc.push(r.canceladas);
                dataPct.push(r.pct.toFixed(1) + '%');
            }});

            if(chartInstance) {{ chartInstance.destroy(); }}
            const ctxBar = document.getElementById('barChart').getContext('2d');
            chartInstance = new Chart(ctxBar, {{
                type: 'bar',
                data: {{
                    labels: chartLabels,
                    datasets: [
                        {{ label: 'Finalizadas', data: dataFin, backgroundColor: '#22c55e' }},
                        {{ label: 'Tareas pendientes', data: dataPend, backgroundColor: '#eab308' }},
                        {{ label: 'En Proceso', data: dataProc, backgroundColor: '#f97316' }},
                        {{ label: 'En Revisión', data: dataRev, backgroundColor: '#a855f7' }},
                        {{ label: 'Canceladas', data: dataCanc, backgroundColor: '#ef4444' }}
                    ]
                }},
                options: {{
                    indexAxis: 'y',
                    responsive: true,
                    maintainAspectRatio: false,
                    layout: {{
                        padding: {{ right: 55 }}
                    }},
                    scales: {{
                        x: {{ stacked: true, grid: {{ color: '#f3f4f6' }} }},
                        y: {{ stacked: true, grid: {{ display: false }} }}
                    }},
                    plugins: {{
                        legend: {{ position: 'bottom', labels: {{ boxWidth: 12, usePointStyle: true, font: {{ size: 11 }} }} }}
                    }}
                }},
                plugins: [{{
                    id: 'pctAtEnd',
                    afterDatasetsDraw(chart) {{
                        const {{ ctx, data, scales: {{ x, y }} }} = chart;
                        ctx.save();
                        ctx.font = 'bold 12px sans-serif';
                        ctx.fillStyle = '#15803d';
                        ctx.textAlign = 'left';
                        ctx.textBaseline = 'middle';

                        chartLabels.forEach((_, index) => {{
                            let totalVisible = 0;
                            data.datasets.forEach((ds, dsIdx) => {{
                                if (chart.isDatasetVisible(dsIdx)) {{
                                    totalVisible += ds.data[index] || 0;
                                }}
                            }});
                            const xPos = x.getPixelForValue(totalVisible) + 6;
                            const yPos = y.getPixelForValue(index);
                            ctx.fillText(dataPct[index], xPos, yPos);
                        }});
                        ctx.restore();
                    }}
                }}]
            }});

            if(typeChartInstance) {{ typeChartInstance.destroy(); }}
            const ctxType = document.getElementById('typeChart').getContext('2d');
            typeChartInstance = new Chart(ctxType, {{
                type: 'bar',
                data: {{
                    labels: ['Preventivo', 'Correctivo', 'Otros'],
                    datasets: [{{
                        label: 'Total Tareas',
                        data: [countPrev, countCorr, countOtros],
                        backgroundColor: ['#3b82f6', '#ef4444', '#94a3b8'],
                        borderRadius: 4
                    }}]
                }},
                options: {{
                    responsive: true,
                    maintainAspectRatio: false,
                    scales: {{
                        x: {{ grid: {{ display: false }} }},
                        y: {{ beginAtZero: true, grid: {{ color: '#f3f4f6' }} }}
                    }},
                    plugins: {{ legend: {{ display: false }} }}
                }}
            }});
        }}

        window.onload = () => {{ initFilters(); renderMatrix(); }};
    </script>
</body>
</html>
"""

    with open(OUTPUT_HTML_PRINCIPAL, "w", encoding="utf-8") as f:
        f.write(html_content)
    
    with open(RUTA_HISTORIAL_HTML, "w", encoding="utf-8") as f:
        f.write(html_content)

    print(f"✅ Dashboard generado exitosamente en: {OUTPUT_HTML_PRINCIPAL}")
    print(f"✅ Copia de respaldo guardada en: {RUTA_HISTORIAL_HTML}")

# ==========================================
# 4. BLOQUE DE EJECUCIÓN PRINCIPAL
# ==========================================
if __name__ == "__main__":
    token_auth = obtener_token()
    if token_auth:
        descargar_archivos_crudos(token_auth)
        generar_dashboard_html()
        print("\n🎉 Proceso finalizado. Revisa la carpeta del script para ver tu 'dashboard.html'.")
    else:
        raise RuntimeError("❌ El script se detuvo porque no se pudo obtener el token.")
