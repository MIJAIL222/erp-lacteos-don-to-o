import os
import zipfile
from datetime import date
import openpyxl
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# ==============================================================================
# CONFIGURACIÓN GENERAL DEL SISTEMA
# ==============================================================================
st.set_page_config(
    page_title="ERP_LÁCTEOS DON TOÑO",
    page_icon="🧀",
    layout="wide",
    initial_sidebar_state="collapsed",
)

EXCEL_BASE = "Proyecto_Final_MRP_final_GESOP.xlsx"
EXCEL_NUEVOS = "Registros_ERP_Nuevos.xlsx"

# Estilos visuales limpios y profesionales
st.markdown(
    """
    <style>
    .main-header {
        background: linear-gradient(135deg, #1B365D 0%, #2B5B84 100%);
        padding: 28px 32px;
        border-radius: 14px;
        color: white;
        text-align: center;
        margin-bottom: 24px;
        box-shadow: 0 4px 12px rgba(0,0,0,0.12);
    }
    .main-header h1 {
        margin: 0;
        font-size: 2.3rem;
        letter-spacing: 0.5px;
    }
    .main-header p {
        margin: 6px 0 0 0;
        font-size: 1.05rem;
        opacity: 0.92;
    }
    .module-banner {
        background-color: #F0F4F8;
        border-left: 6px solid #1B365D;
        padding: 14px 20px;
        border-radius: 8px;
        margin-bottom: 18px;
    }
    .module-banner h2 {
        margin: 0;
        color: #1B365D;
        font-size: 1.55rem;
    }
    .kpi-card {
        background-color: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 10px;
        padding: 14px 18px;
        box-shadow: 0 2px 6px rgba(0,0,0,0.04);
    }
    div.stButton > button {
        border-radius: 10px;
        font-weight: 600;
        padding: 0.65rem 1rem;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# Estado de navegación (pantalla actual)
if "modulo" not in st.session_state:
    st.session_state.modulo = "INICIO"


def ir_a(nombre_modulo: str):
    st.session_state.modulo = nombre_modulo


def boton_volver():
    col_back, _ = st.columns([2, 8])
    with col_back:
        st.button(
            "⬅️ Volver al Menú Principal",
            use_container_width=True,
            type="secondary",
            on_click=ir_a,
            args=("INICIO",),
        )


def limpiar_texto(val, default="—"):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return default
    s = str(val).strip()
    return s if s != "" else default


def limpiar_num(val, decimales=2):
    if val is None or val == "-" or val == "—":
        return 0.0
    try:
        return round(float(val), decimales)
    except (ValueError, TypeError):
        return 0.0


# ==============================================================================
# CARGA SEGURA DEL EXCEL (SOLO LECTURA PARA PROTEGER FÓRMULAS, GRÁFICOS Y FOTOS)
# ==============================================================================
@st.cache_data(show_spinner="Cargando base de datos desde Excel...")
def cargar_datos_excel(ruta: str):
    if not os.path.exists(ruta):
        return None

    wb = openpyxl.load_workbook(ruta, data_only=True, read_only=False)
    datos = {}

    # 1. INF.EMPRESA
    ws = wb["INF.EMPRESA"]
    datos["empresa"] = {
        "nombre_comercial": limpiar_texto(ws["C3"].value),
        "razon_social": limpiar_texto(ws["C5"].value),
        "ruc": limpiar_texto(ws["C7"].value),
        "dueno": limpiar_texto(ws["C9"].value),
        "ubicacion": limpiar_texto(ws["C11"].value),
        "sector": limpiar_texto(ws["C13"].value),
        "productos_principales": limpiar_texto(ws["C15"].value),
        "descripcion": limpiar_texto(ws["C17"].value),
    }

    # 2. DEFINICIÓN DEL PRODUCTO + FOTOS EMBEBIDAS
    ws = wb["DEFINICIÓN DEL PRODUCTO"]
    dap1_rows = []
    for r in range(13, 28):
        dap1_rows.append({
            "N°": ws.cell(r, 2).value,
            "Actividad": limpiar_texto(ws.cell(r, 3).value),
            "Símbolo": limpiar_texto(ws.cell(r, 4).value),
            "Puesto": limpiar_texto(ws.cell(r, 5).value),
            "T. Operario (min)": int(limpiar_num(ws.cell(r, 6).value, 0)),
            "Descripción": limpiar_texto(ws.cell(r, 7).value),
        })
    dap2_rows = []
    for r in range(41, 56):
        dap2_rows.append({
            "N°": ws.cell(r, 2).value,
            "Actividad": limpiar_texto(ws.cell(r, 3).value),
            "Símbolo": limpiar_texto(ws.cell(r, 4).value),
            "Puesto": limpiar_texto(ws.cell(r, 5).value),
            "T. Operario (min)": int(limpiar_num(ws.cell(r, 6).value, 0)),
            "Descripción": limpiar_texto(ws.cell(r, 7).value),
        })

    img_suizo, img_oregano = None, None
    with zipfile.ZipFile(ruta, "r") as z:
        if "xl/media/image1.jpeg" in z.namelist():
            img_suizo = z.read("xl/media/image1.jpeg")
        if "xl/media/image2.jpeg" in z.namelist():
            img_oregano = z.read("xl/media/image2.jpeg")

    datos["productos"] = {
        "p1": {
            "nombre": limpiar_texto(ws["D4"].value),
            "uso": limpiar_texto(ws["D5"].value),
            "resumen": limpiar_texto(ws["D28"].value),
            "tiempo_total": int(limpiar_num(ws["F28"].value, 0)),
            "dap": pd.DataFrame(dap1_rows),
            "imagen": img_suizo,
        },
        "p2": {
            "nombre": limpiar_texto(ws["D32"].value),
            "uso": limpiar_texto(ws["D33"].value),
            "resumen": limpiar_texto(ws["D56"].value),
            "tiempo_total": int(limpiar_num(ws["F56"].value, 0)),
            "dap": pd.DataFrame(dap2_rows),
            "imagen": img_oregano,
        },
    }

    # 3. CLIENTES (Hoja: Clientes | A4:L104)
    ws = wb["Clientes"]
    clientes_rows = []
    for r in range(5, ws.max_row + 1):
        cid = ws.cell(r, 1).value
        if cid is None or str(cid).strip() == "":
            continue
        fecha_val = ws.cell(r, 5).value
        fecha_str = fecha_val.strftime("%Y-%m-%d") if hasattr(fecha_val, "strftime") else limpiar_texto(fecha_val)
        nombre = limpiar_texto(ws.cell(r, 2).value, "")
        apellido = limpiar_texto(ws.cell(r, 3).value, "")
        clientes_rows.append({
            "ID": limpiar_texto(cid),
            "Nombre": nombre,
            "Apellido": apellido,
            "Cliente": f"{nombre} {apellido}".strip(),
            "Celular": limpiar_texto(ws.cell(r, 4).value),
            "Fecha": fecha_str,
            "Canal": limpiar_texto(ws.cell(r, 6).value),
            "Producto": limpiar_texto(ws.cell(r, 7).value),
            "Asesor": limpiar_texto(ws.cell(r, 8).value),
            "Estado": limpiar_texto(ws.cell(r, 9).value),
            "Cantidad (kg)": limpiar_num(ws.cell(r, 10).value, 1),
            "Ciudad": limpiar_texto(ws.cell(r, 11).value),
            "Negocio / Rubro": limpiar_texto(ws.cell(r, 12).value),
        })
    datos["clientes_base"] = pd.DataFrame(clientes_rows)

    # 4. ATENCIÓN AL CLIENTE – NPS (Hoja: Atención al cliente | A4:K64)
    ws = wb["Atención al cliente"]
    atc_rows = []
    for r in range(5, ws.max_row + 1):
        aid = ws.cell(r, 1).value
        if aid is None or str(aid).strip() == "":
            continue
        fecha_val = ws.cell(r, 3).value
        fecha_str = fecha_val.strftime("%Y-%m-%d") if hasattr(fecha_val, "strftime") else limpiar_texto(fecha_val)
        atc_rows.append({
            "ID": limpiar_texto(aid),
            "Nombre cliente": limpiar_texto(ws.cell(r, 2).value),
            "Fecha venta": fecha_str,
            "Asesor": limpiar_texto(ws.cell(r, 4).value),
            "Calificación NPS": int(limpiar_num(ws.cell(r, 5).value, 0)),
            "Producto": limpiar_texto(ws.cell(r, 8).value),
            "Cantidad (kg)": int(limpiar_num(ws.cell(r, 9).value, 0)),
            "Categoría NPS": limpiar_texto(ws.cell(r, 11).value),
        })
    datos["atc"] = pd.DataFrame(atc_rows)

    # 5. PRONÓSTICOS (Hoja: PRONÓSTICOS)
    ws = wb["PRONÓSTICOS"]
    meses = [limpiar_texto(ws.cell(6, c).value) for c in range(3, 15)]  # Ene..Dic
    hist_rows = []
    for r in [7, 8, 9]:
        fila = {"Producto": limpiar_texto(ws.cell(r, 1).value)}
        for idx, m in enumerate(meses, start=3):
            fila[m] = int(limpiar_num(ws.cell(r, idx).value, 0))
        fila["Total"] = int(limpiar_num(ws.cell(r, 15).value, 0))
        hist_rows.append(fila)
    datos["historico_2025"] = pd.DataFrame(hist_rows)

    pron_rows = []
    for r in [89, 90]:
        fila = {"Producto": limpiar_texto(ws.cell(r, 1).value)}
        for idx, m in enumerate(meses, start=3):
            fila[m] = int(limpiar_num(ws.cell(r, idx).value, 0))
        fila["Total"] = int(limpiar_num(ws.cell(r, 15).value, 0))
        pron_rows.append(fila)
    # Agregar fila total 2026
    total_2026 = {"Producto": "Total"}
    for m in meses + ["Total"]:
        total_2026[m] = sum(row[m] for row in pron_rows)
    pron_rows.append(total_2026)
    datos["pronostico_2026"] = pd.DataFrame(pron_rows)

    modelos_rows = []
    for r in [85, 86]:
        modelos_rows.append({
            "Producto": limpiar_texto(ws.cell(r, 1).value),
            "DAM (α=0.9 / β=0.5)": limpiar_num(ws.cell(r, 2).value, 2),
            "DAM (α=0.3 / β=0.2)": limpiar_num(ws.cell(r, 3).value, 2),
            "Modelo elegido": limpiar_texto(ws.cell(r, 4).value),
        })
    datos["modelos_holt"] = pd.DataFrame(modelos_rows)

    # 6. PAP – SOLO RESUMEN DE COSTOS TOTALES (Hoja: PAP | B118:E125)
    ws = wb["PAP"]
    pap_rows = []
    for r in range(119, 126):
        pap_rows.append({
            "Concepto de Costo (S/)": limpiar_texto(ws.cell(r, 2).value),
            "Plan 1: Persecución": limpiar_num(ws.cell(r, 3).value, 2),
            "Plan 2: Nivelación": limpiar_num(ws.cell(r, 4).value, 2),
            "Plan 3: Subcontratación": limpiar_num(ws.cell(r, 5).value, 2),
        })
    datos["pap_resumen"] = pd.DataFrame(pap_rows)
    datos["pap_elegido"] = limpiar_texto(ws["D128"].value)
    datos["pap_costo_min"] = limpiar_num(ws["C131"].value, 2)

    # 7. PMP – POR SEMANA, MES Y PRODUCTO (Hoja: PMP)
    ws = wb["PMP"]
    pmp_rows = []
    bloques = [
        ("Queso Suizo Redondo 1 kg", range(17, 106, 8)),
        ("Queso suizo con orégano 1 kg", range(115, 204, 8)),
    ]
    for prod, inicio_filas in bloques:
        for r in inicio_filas:
            mes_nombre = limpiar_texto(ws.cell(r, 1).value)
            fila_pmp = r + 4  # Fila "PMP (producción planificada)"
            pmp_rows.append({
                "Producto": prod,
                "Mes": mes_nombre,
                "Semana 1": int(limpiar_num(ws.cell(fila_pmp, 2).value, 0)),
                "Semana 2": int(limpiar_num(ws.cell(fila_pmp, 3).value, 0)),
                "Semana 3": int(limpiar_num(ws.cell(fila_pmp, 4).value, 0)),
                "Semana 4": int(limpiar_num(ws.cell(fila_pmp, 5).value, 0)),
                "Total Mensual (kg)": int(limpiar_num(ws.cell(fila_pmp, 6).value, 0)),
            })
    datos["pmp"] = pd.DataFrame(pmp_rows)

    # 8. BOM – LISTA DE MATERIALES Y ÁRBOL (Hoja: BOM)
    ws = wb["BOM"]

    def leer_bom(r_ini, r_fin, r_arbol_ini, r_arbol_fin, celda_costo):
        rows = []
        for r in range(r_ini, r_fin + 1):
            rows.append({
                "Código": limpiar_texto(ws.cell(r, 2).value),
                "Nivel": int(limpiar_num(ws.cell(r, 3).value, 0)),
                "Descripción": limpiar_texto(ws.cell(r, 4).value),
                "Padre": limpiar_texto(ws.cell(r, 5).value),
                "Cant. / Padre": limpiar_num(ws.cell(r, 6).value, 4),
                "Unidad": limpiar_texto(ws.cell(r, 7).value),
                "Stock Inicial": limpiar_num(ws.cell(r, 8).value, 2),
                "Stock Seguridad": limpiar_num(ws.cell(r, 9).value, 2),
                "Lead Time (sem)": int(limpiar_num(ws.cell(r, 10).value, 0)),
                "Tamaño Lote": limpiar_texto(ws.cell(r, 11).value),
                "Costo Unit. (S/)": limpiar_num(ws.cell(r, 12).value, 2),
                "Costo / kg (S/)": limpiar_num(ws.cell(r, 13).value, 4),
            })
        arbol = [
            limpiar_texto(ws.cell(r, 15).value, "")
            for r in range(r_arbol_ini, r_arbol_fin + 1)
            if ws.cell(r, 15).value is not None
        ]
        return pd.DataFrame(rows), arbol, limpiar_num(ws[celda_costo].value, 4)

    bom1_df, arbol1, costo1 = leer_bom(5, 15, 4, 14, "M16")
    bom2_df, arbol2, costo2 = leer_bom(21, 32, 20, 31, "M33")
    datos["bom"] = {
        "Queso Suizo Redondo 1 kg": {"tabla": bom1_df, "arbol": arbol1, "costo_kg": costo1},
        "Queso suizo con orégano 1 kg": {"tabla": bom2_df, "arbol": arbol2, "costo_kg": costo2},
    }

    # 9. MRP II – TLO, PUESTOS DE TRABAJO Y HOJA DE RUTA (Hoja: MRP II)
    ws = wb["MRP II"]
    tlo_rows = []
    for r in range(3, 20):
        tlo_rows.append({
            "Material": limpiar_texto(ws.cell(r, 1).value),
            "Sem 0": limpiar_num(ws.cell(r, 2).value, 2),
            "Sem 1": limpiar_num(ws.cell(r, 3).value, 2),
            "Sem 2": limpiar_num(ws.cell(r, 4).value, 2),
            "Sem 3": limpiar_num(ws.cell(r, 5).value, 2),
            "Sem 4": limpiar_num(ws.cell(r, 6).value, 2),
            "Sem 5": limpiar_num(ws.cell(r, 7).value, 2),
            "Sem 6": limpiar_num(ws.cell(r, 8).value, 2),
            "Sem 7": limpiar_num(ws.cell(r, 9).value, 2),
            "Sem 8": limpiar_num(ws.cell(r, 10).value, 2),
            "Total": limpiar_num(ws.cell(r, 11).value, 2),
            "Unidad": limpiar_texto(ws.cell(r, 12).value),
        })
    datos["tlo"] = pd.DataFrame(tlo_rows)

    puestos_rows = []
    for r in range(24, 31):
        puestos_rows.append({
            "Puesto": limpiar_texto(ws.cell(r, 1).value),
            "Descripción": limpiar_texto(ws.cell(r, 2).value),
            "Operarios": int(limpiar_num(ws.cell(r, 3).value, 0)),
            "Máquinas": int(limpiar_num(ws.cell(r, 4).value, 0)),
            "Equipo": limpiar_texto(ws.cell(r, 5).value),
            "Cap. (h/turno)": int(limpiar_num(ws.cell(r, 6).value, 0)),
            "T. Prep. (min)": int(limpiar_num(ws.cell(r, 7).value, 0)),
            "Costo/h (S/)": limpiar_num(ws.cell(r, 8).value, 2),
            "Turnos/día": int(limpiar_num(ws.cell(r, 9).value, 0)),
            "Días/sem": int(limpiar_num(ws.cell(r, 10).value, 0)),
        })
    datos["puestos"] = pd.DataFrame(puestos_rows)

    ruta_rows = []
    for r in range(37, 59):
        ruta_rows.append({
            "Sec.": int(limpiar_num(ws.cell(r, 9).value, 0)),
            "Actividad": limpiar_texto(ws.cell(r, 1).value),
            "Producto / Componente": limpiar_texto(ws.cell(r, 2).value),
            "Nivel BOM": int(limpiar_num(ws.cell(r, 3).value, 0)),
            "Cód. PT": limpiar_texto(ws.cell(r, 4).value),
            "Puesto": limpiar_texto(ws.cell(r, 5).value),
            "T. Operario (min/u)": limpiar_num(ws.cell(r, 7).value, 3),
            "T. Máquina (min/u)": limpiar_num(ws.cell(r, 8).value, 3),
            "Aplica a": limpiar_texto(ws.cell(r, 10).value),
        })
    datos["hoja_ruta"] = pd.DataFrame(ruta_rows)

    # 10. BOC – TABLA DE CAPACIDADES (Hoja: BOC | A2:O21)
    ws = wb["BOC"]
    estaciones_boc = [
        ("PT01 Recepción", 2, 3),
        ("PT02 Pasteuriz.", 4, 5),
        ("PT03 Coagul.", 6, 7),
        ("PT04 Desuer.", 8, 9),
        ("PT05 Moldeado", 10, 11),
        ("PT06 Madurac.", 12, 13),
        ("PT07 Embols.", 14, 15),
    ]
    boc_rows = []
    for r in range(5, 22):
        fila = {"Producto / Componente": limpiar_texto(ws.cell(r, 1).value)}
        for est, ch, ce in estaciones_boc:
            vh = ws.cell(r, ch).value
            ve = ws.cell(r, ce).value
            fila[f"{est} (H)"] = round(float(vh), 3) if isinstance(vh, (int, float)) else 0.0
            fila[f"{est} (Eq)"] = round(float(ve), 3) if isinstance(ve, (int, float)) else 0.0
        boc_rows.append(fila)
    datos["boc"] = pd.DataFrame(boc_rows)

    # 11. CRP – REQUERIMIENTOS DE CAPACIDAD (Hoja: CRP | A2:P34)
    ws = wb["CRP"]
    estaciones_crp = [
        ("PT01 Recepción", 3, 4),
        ("PT02 Pasteurización", 5, 6),
        ("PT03 Coagulación", 7, 8),
        ("PT04 Desuerado", 9, 10),
        ("PT05 Moldeado", 11, 12),
        ("PT06 Maduración", 13, 14),
        ("PT07 Embolsado", 15, 16),
    ]
    crp_disp = []
    crp_horas_rows = []
    crp_eval_rows = []

    # Disponibilidad (fila 4) y uso promedio Sem 1-8
    for est, ch, ce in estaciones_crp:
        disp_h = limpiar_num(ws.cell(4, ch).value, 1)
        disp_e = limpiar_num(ws.cell(4, ce).value, 1)
        horas_h_sem = [limpiar_num(ws.cell(r + 1, ch).value, 2) for r in range(9, 31, 3)]
        horas_e_sem = [limpiar_num(ws.cell(r + 1, ce).value, 2) for r in range(9, 31, 3)]
        max_h = max(horas_h_sem) if horas_h_sem else 0.0
        max_e = max(horas_e_sem) if horas_e_sem else 0.0
        crp_disp.append({
            "Puesto de Trabajo": est,
            "Disp. Hombre (h/sem)": disp_h,
            "Req. Máx. Hombre (h/sem)": max_h,
            "% Uso Hombre": round((max_h / disp_h * 100), 1) if disp_h > 0 else 0.0,
            "Disp. Equipo (h/sem)": disp_e,
            "Req. Máx. Equipo (h/sem)": max_e,
            "% Uso Equipo": round((max_e / disp_e * 100), 1) if disp_e > 0 else 0.0,
            "¿Hay Capacidad?": "Sí",
        })

    for r in range(6, 31, 3):
        sem = limpiar_texto(ws.cell(r, 1).value)
        fila_h = {"Semana": sem}
        fila_ok = {"Semana": sem}
        for est, ch, ce in estaciones_crp:
            cod = est.split()[0]
            fila_h[f"{cod} H (h)"] = limpiar_num(ws.cell(r + 1, ch).value, 2)
            fila_h[f"{cod} Eq (h)"] = limpiar_num(ws.cell(r + 1, ce).value, 2)
            fila_ok[f"{cod} H"] = limpiar_texto(ws.cell(r + 2, ch).value)
            fila_ok[f"{cod} Eq"] = limpiar_texto(ws.cell(r + 2, ce).value)
        crp_horas_rows.append(fila_h)
        crp_eval_rows.append(fila_ok)

    datos["crp_resumen"] = pd.DataFrame(crp_disp)
    datos["crp_horas"] = pd.DataFrame(crp_horas_rows)
    datos["crp_validacion"] = pd.DataFrame(crp_eval_rows)
    datos["crp_conclusion"] = limpiar_texto(ws["C34"].value)

    # 12. DRP (Hojas: DRP - Queso Suizo y DRP - Queso Orégano)
    def leer_drp(sheet_name):
        w = wb[sheet_name]
        envios = []
        for r in range(72, 76):
            envios.append({
                "Ruta / Destino": limpiar_texto(w.cell(r, 1).value),
                "Sem 0": int(limpiar_num(w.cell(r, 2).value, 0)),
                "Sem 1": int(limpiar_num(w.cell(r, 3).value, 0)),
                "Sem 2": int(limpiar_num(w.cell(r, 4).value, 0)),
                "Sem 3": int(limpiar_num(w.cell(r, 5).value, 0)),
                "Sem 4": int(limpiar_num(w.cell(r, 6).value, 0)),
                "Sem 5": int(limpiar_num(w.cell(r, 7).value, 0)),
                "Sem 6": int(limpiar_num(w.cell(r, 8).value, 0)),
                "Sem 7": int(limpiar_num(w.cell(r, 9).value, 0)),
                "Sem 8": int(limpiar_num(w.cell(r, 10).value, 0)),
                "Total (kg)": int(limpiar_num(w.cell(r, 11).value, 0)),
            })
        costos = []
        for r in range(65, 69):
            costos.append({
                "Ruta": limpiar_texto(w.cell(r, 1).value),
                "Costo Unit. (S/ kg)": limpiar_num(w.cell(r, 2).value, 2),
                "Unidades Enviadas (kg)": int(limpiar_num(w.cell(r, 3).value, 0)),
                "Costo Total (S/)": limpiar_num(w.cell(r, 4).value, 2),
            })
        return pd.DataFrame(envios), pd.DataFrame(costos)

    drp1_env, drp1_cos = leer_drp("DRP - Queso Suizo")
    drp2_env, drp2_cos = leer_drp("DRP - Queso Orégano")
    datos["drp"] = {
        "Queso Suizo Redondo 1 kg": {"envios": drp1_env, "costos": drp1_cos},
        "Queso suizo con orégano 1 kg": {"envios": drp2_env, "costos": drp2_cos},
    }

    # 13. MAESTRO DE MATERIALES (Hoja: Maestro De Materiales | A3:I18)
    ws = wb["Maestro De Materiales"]
    mat_rows = []
    for r in range(4, ws.max_row + 1):
        cod = ws.cell(r, 1).value
        if cod is None or str(cod).strip() == "":
            continue
        mat_rows.append({
            "Código": limpiar_texto(cod),
            "Descripción": limpiar_texto(ws.cell(r, 2).value),
            "Unidad": limpiar_texto(ws.cell(r, 3).value),
            "Stock Disponible": limpiar_num(ws.cell(r, 4).value, 2),
            "Lead Time (sem)": int(limpiar_num(ws.cell(r, 5).value, 0)),
            "Tamaño de Lote": limpiar_texto(ws.cell(r, 6).value),
            "Proveedor / Fabricación": limpiar_texto(ws.cell(r, 7).value),
            "Costo Unit. (S/)": limpiar_num(ws.cell(r, 8).value, 2),
            "Nivel": int(limpiar_num(ws.cell(r, 9).value, 0)),
        })
    datos["materiales_base"] = pd.DataFrame(mat_rows)

    # 14. ÓRDENES DE COMPRA Y SERVICIO (Hoja: Órdenes de compra y serv. | A4:I28)
    ws = wb["Órdenes de compra y serv."]
    oc_rows = []
    for r in range(5, 29):
        num = ws.cell(r, 1).value
        if num is None or "TOTAL" in str(num).upper():
            continue
        fval = ws.cell(r, 8).value
        fstr = fval.strftime("%Y-%m-%d") if hasattr(fval, "strftime") else limpiar_texto(fval)
        oc_rows.append({
            "Número de orden": limpiar_texto(num),
            "Proveedor": limpiar_texto(ws.cell(r, 2).value),
            "Tipo": limpiar_texto(ws.cell(r, 3).value),
            "Producto o servicio": limpiar_texto(ws.cell(r, 4).value),
            "Monto (S/)": limpiar_num(ws.cell(r, 5).value, 2),
            "Área usuaria": limpiar_texto(ws.cell(r, 6).value),
            "Estado": limpiar_texto(ws.cell(r, 7).value),
            "Fecha emisión": fstr,
        })
    datos["compras"] = pd.DataFrame(oc_rows)

    # 15. LISTA DE PROVEEDORES (Hoja: Lista de proveedores | A4:J16)
    ws = wb["Lista de proveedores"]
    prov_rows = []
    for r in range(5, 17):
        nom = ws.cell(r, 1).value
        if nom is None or str(nom).strip() == "":
            continue
        prov_rows.append({
            "Nombre proveedor": limpiar_texto(nom),
            "Tipo de producto o servicio": limpiar_texto(ws.cell(r, 2).value),
            "Celular": limpiar_texto(ws.cell(r, 3).value),
            "Correo": limpiar_texto(ws.cell(r, 4).value),
            "Nombre del contacto": limpiar_texto(ws.cell(r, 5).value),
            "Calificación (1–5)": limpiar_num(ws.cell(r, 6).value, 2),
            "Categoría": limpiar_texto(ws.cell(r, 9).value),
            "Desempeño": limpiar_texto(ws.cell(r, 10).value),
        })
    datos["proveedores"] = pd.DataFrame(prov_rows)

    wb.close()
    return datos


# ==============================================================================
# PERSISTENCIA SEGURA DE NUEVOS REGISTROS (LEADS Y MATERIALES)
# ==============================================================================
def cargar_registros_adicionales(hoja: str) -> pd.DataFrame:
    if not os.path.exists(EXCEL_NUEVOS):
        return pd.DataFrame()
    try:
        return pd.read_excel(EXCEL_NUEVOS, sheet_name=hoja)
    except Exception:
        return pd.DataFrame()


def guardar_registro_adicional(hoja: str, nuevo_dict: dict):
    hojas_actuales = {}
    if os.path.exists(EXCEL_NUEVOS):
        xls = pd.ExcelFile(EXCEL_NUEVOS)
        for s in xls.sheet_names:
            hojas_actuales[s] = pd.read_excel(EXCEL_NUEVOS, sheet_name=s)

    df_actual = hojas_actuales.get(hoja, pd.DataFrame())
    df_actual = pd.concat([df_actual, pd.DataFrame([nuevo_dict])], ignore_index=True)
    hojas_actuales[hoja] = df_actual

    with pd.ExcelWriter(EXCEL_NUEVOS, engine="openpyxl") as writer:
        for s, df in hojas_actuales.items():
            df.to_excel(writer, sheet_name=s, index=False)


def obtener_clientes_completos(datos) -> pd.DataFrame:
    base = datos["clientes_base"].copy()
    extra = cargar_registros_adicionales("Nuevos_Clientes")
    if not extra.empty:
        return pd.concat([base, extra], ignore_index=True)
    return base


def obtener_materiales_completos(datos) -> pd.DataFrame:
    base = datos["materiales_base"].copy()
    extra = cargar_registros_adicionales("Nuevos_Materiales")
    if not extra.empty:
        return pd.concat([base, extra], ignore_index=True)
    return base


# ==============================================================================
# VERIFICACIÓN DE ARCHIVO EXCEL
# ==============================================================================
datos = cargar_datos_excel(EXCEL_BASE)
if datos is None:
    st.error(
        f"No se encontró el archivo **{EXCEL_BASE}** en la misma carpeta que `app.py`. "
        "Coloca ambos archivos juntos y recarga la página."
    )
    st.stop()


# ==============================================================================
# PANTALLA DE INICIO (MENÚ PRINCIPAL)
# ==============================================================================
if st.session_state.modulo == "INICIO":
    emp = datos["empresa"]
    st.markdown(
        f"""
        <div class="main-header">
            <h1>🧀 ERP_{emp['nombre_comercial']}</h1>
            <p>{emp['razon_social']}  |  RUC: {emp['ruc']}  |  {emp['ubicacion']}</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.subheader("Menú Principal de Módulos")
    st.caption("Seleccione un módulo para consultar indicadores, reportes operativos o registrar nuevos datos.")

    c1, c2, c3 = st.columns(3, gap="medium")
    with c1:
        st.info("**Módulo 1: Información**\n\nDatos de la empresa, productos principales y proceso DAP.")
        st.button("🏢 Abrir Módulo 1: Información", use_container_width=True, type="primary", on_click=ir_a, args=("M1",))
    with c2:
        st.info("**Módulo 2: CRM**\n\nGestión de Leads (registro y estado) y Atención al Cliente (NPS).")
        st.button("👥 Abrir Módulo 2: CRM", use_container_width=True, type="primary", on_click=ir_a, args=("M2",))
    with c3:
        st.info("**Módulo 3: Producción**\n\nPronósticos, PAP, PMP, BOM, MRP (TLO/BOC/CRP/Rutas) y DRP.")
        st.button("🏭 Abrir Módulo 3: Producción", use_container_width=True, type="primary", on_click=ir_a, args=("M3",))

    st.write("")
    c4, c5, c6 = st.columns(3, gap="medium")
    with c4:
        st.info("**Módulo 4: Inventarios**\n\nConsulta de stock del Maestro de Materiales y registro de insumos.")
        st.button("📦 Abrir Módulo 4: Inventarios", use_container_width=True, type="primary", on_click=ir_a, args=("M4",))
    with c5:
        st.info("**Módulo 5: Compras y Proveedores**\n\nÓrdenes de compra/servicio y directorio evaluado de proveedores.")
        st.button("🛒 Abrir Módulo 5: Compras y Prov.", use_container_width=True, type="primary", on_click=ir_a, args=("M5",))
    with c6:
        st.info("**Módulo 6: Dashboard Gerencial**\n\nPanel integrado con 4 indicadores clave de gestión y gráficos.")
        st.button("📊 Abrir Módulo 6: Dashboard", use_container_width=True, type="primary", on_click=ir_a, args=("M6",))


# ==============================================================================
# MÓDULO 1: INFORMACIÓN
# ==============================================================================
elif st.session_state.modulo == "M1":
    boton_volver()
    st.markdown('<div class="module-banner"><h2>🏢 Módulo 1: Información de la Empresa y Productos</h2></div>', unsafe_allow_html=True)

    emp = datos["empresa"]
    tab_emp, tab_prod = st.tabs(["📌 Datos Generales de la Empresa", "🧀 Productos Principales y Proceso de Fabricación"])

    with tab_emp:
        col1, col2 = st.columns(2)
        with col1:
            st.markdown(f"**Nombre Comercial:** {emp['nombre_comercial']}")
            st.markdown(f"**Razón Social:** {emp['razon_social']}")
            st.markdown(f"**N.° de RUC:** {emp['ruc']}")
            st.markdown(f"**Representante Legal:** {emp['dueno']}")
        with col2:
            st.markdown(f"**Ubicación:** {emp['ubicacion']}")
            st.markdown(f"**Sector / Giro:** {emp['sector']}")
            st.markdown(f"**Productos Principales:** {emp['productos_principales']}")
        st.divider()
        st.markdown("**Descripción de la Empresa:**")
        st.write(emp["descripcion"])

    with tab_prod:
        sub_p1, sub_p2 = st.tabs(["Producto 1: Queso Suizo Redondo 1 kg", "Producto 2: Queso suizo con orégano 1 kg"])
        for sub_tab, key in [(sub_p1, "p1"), (sub_p2, "p2")]:
            p = datos["productos"][key]
            with sub_tab:
                c_img, c_info = st.columns([1, 2])
                with c_img:
                    if p["imagen"]:
                        st.image(p["imagen"], caption=p["nombre"], use_container_width=True)
                with c_info:
                    st.markdown(f"### {p['nombre']}")
                    st.markdown(f"**Características y uso:** {p['uso']}")
                    st.markdown(f"**Resumen del proceso (DAP):** {p['resumen']}")
                    st.metric("Tiempo total del proceso por lote (95 kg)", f"{p['tiempo_total']} min")
                st.markdown("**Proceso de Fabricación (Diagrama de Análisis del Proceso – DAP):**")
                st.dataframe(p["dap"], use_container_width=True, hide_index=True)


# ==============================================================================
# MÓDULO 2: CRM
# ==============================================================================
elif st.session_state.modulo == "M2":
    boton_volver()
    st.markdown('<div class="module-banner"><h2>👥 Módulo 2: CRM – Gestión de Leads y Atención al Cliente (ATC)</h2></div>', unsafe_allow_html=True)

    df_cli = obtener_clientes_completos(datos)
    df_atc = datos["atc"]

    tab_leads, tab_reg, tab_nps = st.tabs([
        "📋 Gestión de Lead – Estado de Clientes",
        "➕ Gestión de Lead – Registrar Cliente Potencial",
        "⭐ ATC – Calificación NPS",
    ])

    with tab_leads:
        k1, k2, k3, k4 = st.columns(4)
        total_leads = len(df_cli)
        total_ventas = int((df_cli["Estado"] == "Venta").sum())
        tasa_conv = (total_ventas / total_leads * 100) if total_leads else 0
        k1.metric("Total Leads", total_leads)
        k2.metric("Ventas Cerradas", total_ventas)
        k3.metric("Tasa de Conversión", f"{tasa_conv:.1f}%")
        k4.metric("En Seguimiento (Cot./Cont./Pend.)", int(df_cli["Estado"].isin(["Cotizado", "Contactado", "Pendiente"]).sum()))

        f1, f2, f3 = st.columns(3)
        est_sel = f1.multiselect("Filtrar por Estado", sorted(df_cli["Estado"].unique()), default=sorted(df_cli["Estado"].unique()))
        ase_sel = f2.multiselect("Filtrar por Asesor", sorted(df_cli["Asesor"].unique()), default=sorted(df_cli["Asesor"].unique()))
        prod_sel = f3.multiselect("Filtrar por Producto", sorted(df_cli["Producto"].unique()), default=sorted(df_cli["Producto"].unique()))

        df_fil = df_cli[
            df_cli["Estado"].isin(est_sel)
            & df_cli["Asesor"].isin(ase_sel)
            & df_cli["Producto"].isin(prod_sel)
        ][["ID", "Cliente", "Asesor", "Producto", "Estado", "Fecha", "Canal", "Cantidad (kg)"]]

        st.dataframe(df_fil, use_container_width=True, hide_index=True)

    with tab_reg:
        st.markdown("#### Registrar Nuevo Cliente Potencial (Lead)")
        siguiente_num = len(df_cli) + 1
        nuevo_id = f"CLI-{siguiente_num:03d}"

        with st.form("form_nuevo_lead", clear_on_submit=True):
            c1, c2, c3 = st.columns(3)
            nombre = c1.text_input("Nombre *")
            apellido = c2.text_input("Apellido *")
            celular = c3.text_input("Celular *", placeholder="9XXXXXXXX")

            c4, c5, c6 = st.columns(3)
            fecha_reg = c4.date_input("Fecha", value=date.today())
            canal = c5.selectbox("Canal de contacto", ["WhatsApp Business", "Llamada directa", "Facebook / Instagram", "Referido comercial", "Feria / Visita campo"])
            producto = c6.selectbox("Producto de interés", ["Queso Suizo Redondo 1 kg", "Queso suizo con orégano 1 kg"])

            c7, c8, c9 = st.columns(3)
            asesor = c7.selectbox("Asesor asignado", sorted(df_cli["Asesor"].unique()))
            estado = c8.selectbox("Estado", ["Pendiente", "Contactado", "Cotizado", "Venta", "Descartado"])
            cantidad = c9.number_input("Cantidad estimada (kg)", min_value=1.0, value=50.0, step=10.0)

            c10, c11 = st.columns(2)
            ciudad = c10.selectbox("Ciudad / Mercado", ["Cajamarca", "Trujillo", "Lima", "Otro"])
            negocio = c11.text_input("Negocio / Rubro", placeholder="Ej. Minimarket, Restaurante, Hotel")

            enviado = st.form_submit_button("💾 Registrar Cliente Potencial", type="primary")
            if enviado:
                if not nombre.strip() or not apellido.strip():
                    st.warning("Complete al menos Nombre y Apellido para registrar el cliente.")
                else:
                    nuevo_reg = {
                        "ID": nuevo_id,
                        "Nombre": nombre.strip(),
                        "Apellido": apellido.strip(),
                        "Cliente": f"{nombre.strip()} {apellido.strip()}",
                        "Celular": celular.strip() if celular.strip() else "—",
                        "Fecha": fecha_reg.strftime("%Y-%m-%d"),
                        "Canal": canal,
                        "Producto": producto,
                        "Asesor": asesor,
                        "Estado": estado,
                        "Cantidad (kg)": float(cantidad),
                        "Ciudad": ciudad,
                        "Negocio / Rubro": negocio.strip() if negocio.strip() else "—",
                    }
                    guardar_registro_adicional("Nuevos_Clientes", nuevo_reg)
                    st.success(f"Cliente **{nuevo_id} – {nuevo_reg['Cliente']}** registrado correctamente y sincronizado con el ERP.")
                    st.rerun()

    with tab_nps:
        promotores = int((df_atc["Calificación NPS"] >= 9).sum())
        pasivos = int(((df_atc["Calificación NPS"] >= 7) & (df_atc["Calificación NPS"] <= 8)).sum())
        detractores = int((df_atc["Calificación NPS"] <= 6).sum())
        total_atc = len(df_atc)
        nps_score = ((promotores - detractores) / total_atc * 100) if total_atc else 0
        prom_cal = df_atc["Calificación NPS"].mean()

        n1, n2, n3, n4 = st.columns(4)
        n1.metric("NPS Score", f"{nps_score:.1f}%")
        n2.metric("Calificación Promedio", f"{prom_cal:.2f} / 10")
        n3.metric("Promotores (9–10)", f"{promotores} ({promotores/total_atc*100:.0f}%)")
        n4.metric("Detractores (0–6)", f"{detractores} ({detractores/total_atc*100:.0f}%)")

        st.dataframe(
            df_atc[["ID", "Nombre cliente", "Fecha venta", "Asesor", "Calificación NPS", "Categoría NPS"]],
            use_container_width=True,
            hide_index=True,
        )


# ==============================================================================
# MÓDULO 3: PRODUCCIÓN
# ==============================================================================
elif st.session_state.modulo == "M3":
    boton_volver()
    st.markdown('<div class="module-banner"><h2>🏭 Módulo 3: Producción – Planeamiento y Control</h2></div>', unsafe_allow_html=True)

    t_pron, t_pap, t_pmp, t_bom, t_mrp, t_drp = st.tabs([
        "📈 Pronósticos", "🧮 PAP", "📅 PMP", "🌳 BOM", "⚙️ MRP / Capacidades", "🚚 DRP"
    ])

    # 3.1 PRONÓSTICOS
    with t_pron:
        st.markdown("#### Históricos de Ventas 2025 (kg)")
        st.dataframe(datos["historico_2025"], use_container_width=True, hide_index=True)

        st.markdown("#### Pronósticos de Ventas 2026 – Método de Holt (kg)")
        st.dataframe(datos["pronostico_2026"], use_container_width=True, hide_index=True)

        meses_cols = [c for c in datos["pronostico_2026"].columns if c not in ("Producto", "Total")]
        df_plot = datos["pronostico_2026"][datos["pronostico_2026"]["Producto"] != "Total"].melt(
            id_vars="Producto", value_vars=meses_cols, var_name="Mes", value_name="Kg Pronosticados"
        )
        fig = px.line(df_plot, x="Mes", y="Kg Pronosticados", color="Producto", markers=True, title="Tendencia del Pronóstico de Ventas 2026 (kg)")
        st.plotly_chart(fig, use_container_width=True)

        with st.expander("Ver criterio de selección del modelo de pronóstico (menor DAM)"):
            st.dataframe(datos["modelos_holt"], use_container_width=True, hide_index=True)

    # 3.2 PAP (SOLO TOTALES DE ESTRATEGIAS)
    with t_pap:
        st.markdown("#### Resumen Comparativo de Costos Totales – Plan Agregado de Producción (PAP)")
        c1, c2 = st.columns(2)
        c1.metric("Estrategia Seleccionada (Óptima)", datos["pap_elegido"])
        c2.metric("Costo Total Mínimo Anual", f"S/ {datos['pap_costo_min']:,.2f}")

        st.dataframe(datos["pap_resumen"], use_container_width=True, hide_index=True)

        fila_tot = datos["pap_resumen"].iloc[-1]
        df_pap_bar = pd.DataFrame({
            "Estrategia": ["Plan 1: Persecución", "Plan 2: Nivelación", "Plan 3: Subcontratación"],
            "Costo Total (S/)": [
                fila_tot["Plan 1: Persecución"],
                fila_tot["Plan 2: Nivelación"],
                fila_tot["Plan 3: Subcontratación"],
            ],
        })
        fig_pap = px.bar(
            df_pap_bar, x="Estrategia", y="Costo Total (S/)", text_auto=",.2f",
            color="Estrategia", title="Comparación de Costo Total por Estrategia PAP (S/)"
        )
        st.plotly_chart(fig_pap, use_container_width=True)

    # 3.3 PMP
    with t_pmp:
        st.markdown("#### Plan Maestro de Producción (PMP) por Semana, Mes y Producto")
        df_pmp = datos["pmp"]
        f1, f2 = st.columns(2)
        prod_pmp = f1.selectbox("Seleccionar Producto", ["Todos"] + list(df_pmp["Producto"].unique()))
        mes_pmp = f2.selectbox("Seleccionar Mes", ["Todos"] + list(df_pmp["Mes"].unique()))

        df_pmp_fil = df_pmp.copy()
        if prod_pmp != "Todos":
            df_pmp_fil = df_pmp_fil[df_pmp_fil["Producto"] == prod_pmp]
        if mes_pmp != "Todos":
            df_pmp_fil = df_pmp_fil[df_pmp_fil["Mes"] == mes_pmp]

        st.dataframe(df_pmp_fil, use_container_width=True, hide_index=True)
        fig_pmp = px.bar(
            df_pmp_fil, x="Mes", y="Total Mensual (kg)", color="Producto", barmode="group",
            title="Producción Planificada Mensual – PMP (kg)"
        )
        st.plotly_chart(fig_pmp, use_container_width=True)

    # 3.4 BOM
    with t_bom:
        prod_bom = st.selectbox("Seleccionar Producto para consultar BOM:", list(datos["bom"].keys()))
        info_bom = datos["bom"][prod_bom]
        st.metric("Costo Directo de Materiales por kg", f"S/ {info_bom['costo_kg']:.4f}")

        st.markdown("##### Lista de Materiales (3 Niveles)")
        st.dataframe(info_bom["tabla"], use_container_width=True, hide_index=True)

        st.markdown("##### Árbol del Producto")
        st.code("\n".join(info_bom["arbol"]), language="text")

    # 3.5 MRP (MATERIALES Y CAPACIDADES)
    with t_mrp:
        mrp_mat, mrp_cap, mrp_pt, mrp_ruta = st.tabs([
            "📄 Materiales (TLO)",
            "⚡ Capacidades (BOC y CRP)",
            "🧰 Lista de Puestos de Trabajo",
            "🗺️ Hoja de Ruta",
        ])

        with mrp_mat:
            st.markdown("#### Tabla de Lanzamiento de Órdenes (TLO – Semanas 0 a 8)")
            st.dataframe(datos["tlo"], use_container_width=True, hide_index=True)

        with mrp_cap:
            st.markdown("#### CRP – Resumen de Requerimientos y Validación de Capacidad")
            st.success(f"**Validación CRP:** {datos['crp_conclusion']}")
            st.dataframe(datos["crp_resumen"], use_container_width=True, hide_index=True)

            with st.expander("Ver detalle semanal de Horas Requeridas (CRP Sem 00 – Sem 08)"):
                st.dataframe(datos["crp_horas"], use_container_width=True, hide_index=True)
            with st.expander("Ver matriz de verificación semanal (¿Hay Capacidad?)"):
                st.dataframe(datos["crp_validacion"], use_container_width=True, hide_index=True)

            st.divider()
            st.markdown("#### BOC – Tabla de Capacidades (minutos por unidad: Hombre / Equipo)")
            st.dataframe(datos["boc"], use_container_width=True, hide_index=True)

        with mrp_pt:
            st.markdown("#### Lista de Puestos de Trabajo")
            st.dataframe(datos["puestos"], use_container_width=True, hide_index=True)

        with mrp_ruta:
            st.markdown("#### Hoja de Ruta de Fabricación")
            filtro_ruta = st.selectbox("Filtrar ruta por aplicación:", ["Todos", "Ambos quesos", "Queso Suizo", "Queso suizo con orégano"])
            df_r = datos["hoja_ruta"]
            if filtro_ruta != "Todos":
                df_r = df_r[df_r["Aplica a"] == filtro_ruta]
            st.dataframe(df_r, use_container_width=True, hide_index=True)

    # 3.6 DRP
    with t_drp:
        prod_drp = st.selectbox("Seleccionar Producto para consultar DRP:", list(datos["drp"].keys()))
        info_drp = datos["drp"][prod_drp]

        st.markdown("#### Resumen de Envíos Semanales por Ruta (kg)")
        st.dataframe(info_drp["envios"], use_container_width=True, hide_index=True)

        sems_drp = [f"Sem {i}" for i in range(0, 9)]
        df_drp_plot = info_drp["envios"].melt(id_vars="Ruta / Destino", value_vars=sems_drp, var_name="Semana", value_name="Envío (kg)")
        fig_drp = px.bar(df_drp_plot, x="Semana", y="Envío (kg)", color="Ruta / Destino", barmode="group", title=f"Programa Semanal de Envíos DRP – {prod_drp}")
        st.plotly_chart(fig_drp, use_container_width=True)

        st.markdown("#### Resumen de Costos de Transporte (8 semanas)")
        st.dataframe(info_drp["costos"], use_container_width=True, hide_index=True)


# ==============================================================================
# MÓDULO 4: INVENTARIOS
# ==============================================================================
elif st.session_state.modulo == "M4":
    boton_volver()
    st.markdown('<div class="module-banner"><h2>📦 Módulo 4: Inventarios – Maestro de Materiales</h2></div>', unsafe_allow_html=True)

    df_mat = obtener_materiales_completos(datos)
    df_mat["Valor Stock (S/)"] = (df_mat["Stock Disponible"] * df_mat["Costo Unit. (S/)"]).round(2)

    tab_stock, tab_reg_mat = st.tabs(["🔍 Consultar Stock", "➕ Registrar Nuevos Materiales"])

    with tab_stock:
        k1, k2, k3 = st.columns(3)
        k1.metric("Ítems en Maestro", len(df_mat))
        k2.metric("Ítems con Stock > 0", int((df_mat["Stock Disponible"] > 0).sum()))
        k3.metric("Valorización Total de Inventario", f"S/ {df_mat['Valor Stock (S/)'].sum():,.2f}")

        c1, c2 = st.columns(2)
        busqueda = c1.text_input("Buscar por código o descripción:", placeholder="Ej. Leche, BOL001, Sal...")
        nivel_sel = c2.multiselect("Filtrar por Nivel BOM", sorted(df_mat["Nivel"].unique()), default=sorted(df_mat["Nivel"].unique()))

        df_m_fil = df_mat[df_mat["Nivel"].isin(nivel_sel)]
        if busqueda.strip():
            mask = (
                df_m_fil["Código"].str.contains(busqueda, case=False, na=False)
                | df_m_fil["Descripción"].str.contains(busqueda, case=False, na=False)
            )
            df_m_fil = df_m_fil[mask]

        st.dataframe(df_m_fil, use_container_width=True, hide_index=True)

    with tab_reg_mat:
        st.markdown("#### Registrar Nuevo Material o Insumo")
        with st.form("form_nuevo_material", clear_on_submit=True):
            c1, c2, c3 = st.columns(3)
            codigo = c1.text_input("Código *", placeholder="Ej. INS-001")
            descripcion = c2.text_input("Descripción *", placeholder="Ej. Cinta fechadora")
            unidad = c3.selectbox("Unidad", ["KG", "LITROS", "UND", "JGO", "CAJA"])

            c4, c5, c6 = st.columns(3)
            stock_ini = c4.number_input("Inventario inicial (stock)", min_value=0.0, value=10.0, step=1.0)
            lead_time = c5.number_input("Lead time (semanas)", min_value=0, value=1, step=1)
            lote = c6.text_input("Tamaño de lote", value="LxL")

            c7, c8, c9 = st.columns(3)
            proveedor = c7.text_input("Proveedor / Fabricación", value="Proveedor externo")
            costo = c8.number_input("Costo aproximado (S/ por unidad)", min_value=0.0, value=10.0, step=0.5)
            nivel = c9.selectbox("Nivel BOM", [2, 1, 0])

            guardar = st.form_submit_button("💾 Guardar Material en Inventario", type="primary")
            if guardar:
                if not codigo.strip() or not descripcion.strip():
                    st.warning("Ingrese Código y Descripción del material.")
                elif codigo.strip().upper() in df_mat["Código"].str.upper().values:
                    st.error("Ese código ya existe en el Maestro de Materiales.")
                else:
                    nuevo_mat = {
                        "Código": codigo.strip().upper(),
                        "Descripción": descripcion.strip(),
                        "Unidad": unidad,
                        "Stock Disponible": float(stock_ini),
                        "Lead Time (sem)": int(lead_time),
                        "Tamaño de Lote": lote.strip() if lote.strip() else "LxL",
                        "Proveedor / Fabricación": proveedor.strip() if proveedor.strip() else "Proveedor externo",
                        "Costo Unit. (S/)": round(float(costo), 2),
                        "Nivel": int(nivel),
                    }
                    guardar_registro_adicional("Nuevos_Materiales", nuevo_mat)
                    st.success(f"Material **{nuevo_mat['Código']} – {nuevo_mat['Descripción']}** registrado correctamente.")
                    st.rerun()


# ==============================================================================
# MÓDULO 5: COMPRAS Y PROVEEDORES
# ==============================================================================
elif st.session_state.modulo == "M5":
    boton_volver()
    st.markdown('<div class="module-banner"><h2>🛒 Módulo 5: Compras y Proveedores</h2></div>', unsafe_allow_html=True)

    df_oc = datos["compras"]
    df_prov = datos["proveedores"]

    tab_oc, tab_prov = st.tabs(["🧾 Órdenes de Compra y Servicio", "🤝 Lista de Proveedores"])

    with tab_oc:
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Total Órdenes", len(df_oc))
        c2.metric("Monto Total (S/)", f"S/ {df_oc['Monto (S/)'].sum():,.2f}")
        c3.metric("Órdenes Ejecutadas", int((df_oc["Estado"] == "Ejecutado").sum()))
        c4.metric("Monto Ejecutado (S/)", f"S/ {df_oc[df_oc['Estado'] == 'Ejecutado']['Monto (S/)'].sum():,.2f}")

        f1, f2, f3 = st.columns(3)
        tipo_sel = f1.multiselect("Tipo", sorted(df_oc["Tipo"].unique()), default=sorted(df_oc["Tipo"].unique()))
        estado_sel = f2.multiselect("Estado", sorted(df_oc["Estado"].unique()), default=sorted(df_oc["Estado"].unique()))
        area_sel = f3.multiselect("Área usuaria", sorted(df_oc["Área usuaria"].unique()), default=sorted(df_oc["Área usuaria"].unique()))

        df_oc_fil = df_oc[
            df_oc["Tipo"].isin(tipo_sel)
            & df_oc["Estado"].isin(estado_sel)
            & df_oc["Área usuaria"].isin(area_sel)
        ]
        st.dataframe(df_oc_fil, use_container_width=True, hide_index=True)

    with tab_prov:
        p1, p2, p3 = st.columns(3)
        p1.metric("Proveedores Activos", len(df_prov))
        p2.metric("Calificación Promedio", f"{df_prov['Calificación (1–5)'].mean():.2f} / 5.00")
        p3.metric("Proveedores Excelentes", int((df_prov["Desempeño"] == "Excelente").sum()))

        cat_sel = st.multiselect("Filtrar por Categoría", sorted(df_prov["Categoría"].unique()), default=sorted(df_prov["Categoría"].unique()))
        st.dataframe(
            df_prov[df_prov["Categoría"].isin(cat_sel)][
                ["Nombre proveedor", "Tipo de producto o servicio", "Celular", "Correo", "Nombre del contacto", "Calificación (1–5)", "Desempeño"]
            ],
            use_container_width=True,
            hide_index=True,
        )


# ==============================================================================
# MÓDULO 6: DASHBOARD GERENCIAL (4 INDICADORES CONSISTENTES CON EXCEL)
# ==============================================================================
elif st.session_state.modulo == "M6":
    boton_volver()
    st.markdown('<div class="module-banner"><h2>📊 Módulo 6: Dashboard de Indicadores Clave (KPIs)</h2></div>', unsafe_allow_html=True)

    df_cli = obtener_clientes_completos(datos)
    df_atc = datos["atc"]
    df_crp = datos["crp_resumen"]
    df_oc = datos["compras"]
    df_prov = datos["proveedores"]

    # Cálculo consistente de los 4 KPIs
    promotores = (df_atc["Calificación NPS"] >= 9).sum()
    detractores = (df_atc["Calificación NPS"] <= 6).sum()
    nps_val = (promotores - detractores) / len(df_atc) * 100
    tasa_conv = (df_cli["Estado"] == "Venta").sum() / len(df_cli) * 100

    pap_optimo = datos["pap_costo_min"]
    pap_subc = float(datos["pap_resumen"].iloc[-1]["Plan 3: Subcontratación"])
    ahorro_pap = pap_subc - pap_optimo

    uso_max_crp = df_crp["% Uso Hombre"].max()
    puesto_cuello = df_crp.loc[df_crp["% Uso Hombre"].idxmax(), "Puesto de Trabajo"]

    ordenes_validas = (df_oc["Estado"] != "Rechazado").sum()
    ordenes_ejec = (df_oc["Estado"] == "Ejecutado").sum()
    tasa_cump_oc = (ordenes_ejec / ordenes_validas * 100) if ordenes_validas else 0
    calif_prov = df_prov["Calificación (1–5)"].mean()

    # Tarjetas superiores con Nombre y Unidad de Medida
    k1, k2, k3, k4 = st.columns(4)
    k1.metric("KPI 1 (Mód. 2 – CRM): NPS", f"{nps_val:.1f} %", f"Conv. Leads: {tasa_conv:.1f}%")
    k2.metric("KPI 2 (Mód. 3 – PAP): Costo Óptimo", f"S/ {pap_optimo:,.2f}", f"Ahorro S/ {ahorro_pap:,.2f} vs Subc.")
    k3.metric("KPI 3 (Mód. 3 – CRP): Uso Máx. Capacidad", f"{uso_max_crp:.1f} %", f"Estación pico: {puesto_cuello.split()[0]}")
    k4.metric("KPI 4 (Mód. 5 – Compras): Cumplim. OC", f"{tasa_cump_oc:.1f} %", f"Calif. Prov: {calif_prov:.2f}/5")

    st.divider()

    # Gráficos 2x2
    g1, g2 = st.columns(2)

    with g1:
        # Indicador 1: Módulo 2 (CRM - NPS)
        nps_counts = df_atc["Categoría NPS"].value_counts().reset_index()
        nps_counts.columns = ["Categoría NPS", "Clientes"]
        fig1 = px.pie(
            nps_counts, names="Categoría NPS", values="Clientes", hole=0.45,
            color="Categoría NPS",
            color_discrete_map={"Promotor": "#2E7D32", "Pasivo": "#F9A825", "Detractor": "#C62828"},
            title="Indicador 1 (Mód. 2): Distribución NPS (Unidad: % de clientes)",
        )
        fig1.update_traces(textinfo="percent+label")
        st.plotly_chart(fig1, use_container_width=True)

    with g2:
        # Indicador 2: Módulo 3 (PAP)
        fila_tot = datos["pap_resumen"].iloc[-1]
        df_pap_g = pd.DataFrame({
            "Estrategia": ["Persecución (Elegida)", "Nivelación", "Subcontratación"],
            "Costo Anual (S/)": [
                fila_tot["Plan 1: Persecución"],
                fila_tot["Plan 2: Nivelación"],
                fila_tot["Plan 3: Subcontratación"],
            ],
        })
        fig2 = px.bar(
            df_pap_g, x="Estrategia", y="Costo Anual (S/)", text_auto=",.2f",
            color="Estrategia",
            color_discrete_sequence=["#1B365D", "#4A7C9B", "#B0BEC5"],
            title="Indicador 2 (Mód. 3): Costo Total PAP por Estrategia (Unidad: S/)",
        )
        fig2.update_layout(showlegend=False)
        st.plotly_chart(fig2, use_container_width=True)

    g3, g4 = st.columns(2)

    with g3:
        # Indicador 3: Módulo 3 (CRP - % Utilización de capacidad)
        fig3 = go.Figure()
        fig3.add_trace(go.Bar(
            y=df_crp["Puesto de Trabajo"], x=df_crp["% Uso Hombre"],
            name="% Uso Hombre", orientation="h", marker_color="#1B365D",
            text=df_crp["% Uso Hombre"].apply(lambda x: f"{x:.1f}%"), textposition="outside",
        ))
        fig3.add_vline(x=100, line_dash="dash", line_color="#C62828", annotation_text="Límite 100%")
        fig3.update_layout(
            title="Indicador 3 (Mód. 3): Utilización de Capacidad CRP (Unidad: % h/sem)",
            xaxis_title="% de Capacidad Utilizada", xaxis_range=[0, 115],
        )
        st.plotly_chart(fig3, use_container_width=True)

    with g4:
        # Indicador 4: Módulo 5 (Compras por Estado)
        oc_estado = df_oc.groupby("Estado", as_index=False).agg(Monto=("Monto (S/)", "sum"), Ordenes=("Número de orden", "count"))
        fig4 = px.bar(
            oc_estado, x="Estado", y="Monto", text=oc_estado.apply(lambda r: f"S/ {r['Monto']:,.0f}<br>({r['Ordenes']} órd.)", axis=1),
            color="Estado",
            color_discrete_map={"Ejecutado": "#2E7D32", "Aprobado": "#1565C0", "En proceso": "#EF6C00", "Rechazado": "#C62828"},
            title="Indicador 4 (Mód. 5): Compras y Servicios por Estado (Unidad: S/ y %)",
        )
        fig4.update_layout(showlegend=False, yaxis_title="Monto Total (S/)")
        st.plotly_chart(fig4, use_container_width=True)