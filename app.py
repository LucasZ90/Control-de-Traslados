import calendar
from datetime import date, datetime
import io
import json
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
import streamlit as st
from supabase import create_client

# Configuración de la página en español
st.set_page_config(
    page_title="Gestión de Traslados - Diálisis", page_icon="🚗", layout="centered"
)

# --- CONEXIÓN A SUPABASE ---
try:
  supabase_url = st.secrets["SUPABASE_URL"].strip().rstrip("/")
  supabase_key = st.secrets["SUPABASE_KEY"].strip()
  supabase = create_client(supabase_url, supabase_key)
except Exception as e:
  st.error(
      "⚠️ Error de configuración: Faltan las credenciales de Supabase en los"
      f" Secrets de Streamlit. Detalle: {e}"
  )
  st.stop()

# --- ESTILOS VISUALES MINIMALISTAS ---
st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700&display=swap');

    html, body, [class*="css"], .stApp {
        font-family: 'Plus Jakarta Sans', sans-serif !important;
        background-color: #0D1117;
        color: #E6EDF3;
    }

    h1 {
        font-size: 1.6rem !important;
        font-weight: 700 !important;
        color: #F0F6FC !important;
        margin-bottom: 0.2rem !important;
        letter-spacing: -0.02em;
    }

    h2, h3 {
        font-size: 1.15rem !important;
        font-weight: 600 !important;
        color: #C9D1D9 !important;
        margin-top: 1rem !important;
        margin-bottom: 0.5rem !important;
    }

    [data-testid="stVerticalBlockBorderWrapper"] {
        background-color: #161B22 !important;
        border: 1px solid #30363D !important;
        border-radius: 12px !important;
        padding: 0.8rem 1rem !important;
        margin-bottom: 0.6rem !important;
        box-shadow: 0 2px 8px rgba(0,0,0,0.2);
    }

    div.stButton > button {
        border-radius: 8px !important;
        font-weight: 600 !important;
        padding: 0.35rem 0.2rem !important;
        font-size: 0.82rem !important;
        border: 1px solid #30363D !important;
        background-color: #21262D !important;
        color: #C9D1D9 !important;
        transition: all 0.2s ease-in-out;
    }

    div.stButton > button:hover {
        border-color: #58A6FF !important;
        color: #58A6FF !important;
        background-color: #161B22 !important;
    }

    .chip-link {
        display: inline-block;
        background-color: #21262D;
        border: 1px solid #30363D;
        border-radius: 20px;
        padding: 2px 10px;
        font-size: 0.78rem;
        color: #58A6FF !important;
        text-decoration: none;
        margin-right: 6px;
        margin-bottom: 4px;
        font-weight: 500;
    }

    .streamlit-expanderHeader {
        font-weight: 600 !important;
        font-size: 0.95rem !important;
        color: #F0F6FC !important;
    }

    [data-testid="column"] {
        width: fit-content !important;
        flex: 1 !important;
        min-width: 0 !important;
    }
    </style>
""",
    unsafe_allow_html=True,
)

TARIFA_COMPLETO_DEFAULT = 5000
TARIFA_MEDIO_DEFAULT = 2500
TURNOS_DISPONIBLES = ["05:40", "08:40"]

NOMBRES_MESES = {
    1: "Enero",
    2: "Febrero",
    3: "Marzo",
    4: "Abril",
    5: "Mayo",
    6: "Junio",
    7: "Julio",
    8: "Agosto",
    9: "Septiembre",
    10: "Octubre",
    11: "Noviembre",
    12: "Diciembre",
}

DEFAULT_MWF = [
    {"nombre": "Duarte Catalina", "turno": "05:40", "maps_link": "", "contactos": []},
    {"nombre": "Ledesma Tatiana", "turno": "05:40", "maps_link": "", "contactos": []},
    {"nombre": "Mendoza Ramón", "turno": "05:40", "maps_link": "", "contactos": []},
    {"nombre": "Meza Adriana", "turno": "08:40", "maps_link": "", "contactos": []},
    {"nombre": "Paiva Oscar", "turno": "08:40", "maps_link": "", "contactos": []},
]

DEFAULT_TTS = [
    {"nombre": "Cantero Miguel", "turno": "05:40", "maps_link": "", "contactos": []},
    {"nombre": "Martinez José", "turno": "05:40", "maps_link": "", "contactos": []},
    {"nombre": "Píriz Maximiliano", "turno": "05:40", "maps_link": "", "contactos": []},
    {"nombre": "Ramírez Orlando", "turno": "08:40", "maps_link": "", "contactos": []},
    {"nombre": "Villalba Nelida", "turno": "08:40", "maps_link": "", "contactos": []},
    {"nombre": "Cardozo José", "turno": "08:40", "maps_link": "", "contactos": []},
]


def safe_key_part(raw_val, fallback="item"):
  val = str(raw_val or "").strip()
  if not val:
    val = fallback
  return "".join(ch if ch.isalnum() or ch in ("_", "-") else "_" for ch in val)


@st.cache_data(ttl=600)
def cargar_tarifas_db():
  completo, medio = TARIFA_COMPLETO_DEFAULT, TARIFA_MEDIO_DEFAULT
  try:
    res = (
        supabase.table("configuracion")
        .select("clave,valor")
        .in_("clave", ["tarifa_completo", "tarifa_medio"])
        .execute()
    )
    for row in res.data or []:
      clave = row.get("clave")
      try:
        val = int(float(row.get("valor", 0)))
      except (TypeError, ValueError):
        continue
      if clave == "tarifa_completo" and val >= 0:
        completo = val
      elif clave == "tarifa_medio" and val >= 0:
        medio = val
    if not res.data:
      try:
        supabase.table("configuracion").upsert([
            {"clave": "tarifa_completo", "valor": str(completo)},
            {"clave": "tarifa_medio", "valor": str(medio)},
        ]).execute()
      except Exception:
        pass
  except Exception:
    pass
  return completo, medio


def guardar_tarifas_db(tarifa_completo, tarifa_medio):
  try:
    supabase.table("configuracion").upsert(
        [
            {"clave": "tarifa_completo", "valor": str(int(tarifa_completo))},
            {"clave": "tarifa_medio", "valor": str(int(tarifa_medio))},
        ],
        on_conflict="clave",
    ).execute()
    st.cache_data.clear()
    return True, None
  except Exception as e:
    return False, str(e)


@st.cache_data(ttl=600)
def cargar_pacientes_db():
  try:
    response = supabase.table("pacientes").select("*").execute()
    data = response.data
    if not data:
      for p in DEFAULT_MWF:
        supabase.table("pacientes").insert({
            "grupo": "MWF",
            "nombre": p["nombre"],
            "turno": p["turno"],
            "maps_link": p["maps_link"],
            "contactos": p["contactos"],
        }).execute()
      for p in DEFAULT_TTS:
        supabase.table("pacientes").insert({
            "grupo": "TTS",
            "nombre": p["nombre"],
            "turno": p["turno"],
            "maps_link": p["maps_link"],
            "contactos": p["contactos"],
        }).execute()
      response = supabase.table("pacientes").select("*").execute()
      data = response.data
    return data if data else []
  except Exception:
    fallback = []
    for i, p in enumerate(DEFAULT_MWF):
      fallback.append({**p, "id": f"def_mwf_{i}", "grupo": "MWF"})
    for i, p in enumerate(DEFAULT_TTS):
      fallback.append({**p, "id": f"def_tts_{i}", "grupo": "TTS"})
    return fallback


def guardar_paciente_db(p_id, grupo, nombre, turno, maps_link, contactos):
  try:
    payload = {
        "grupo": grupo,
        "nombre": nombre,
        "turno": turno,
        "maps_link": maps_link,
        "contactos": contactos,
    }
    if p_id and not str(p_id).startswith("def_"):
      supabase.table("pacientes").update(payload).eq("id", p_id).execute()
    else:
      supabase.table("pacientes").insert(payload).execute()
    st.cache_data.clear()
    return True, None
  except Exception as e:
    return False, str(e)


def eliminar_paciente_db(p_id):
  try:
    if p_id and not str(p_id).startswith("def_"):
      supabase.table("pacientes").delete().eq("id", p_id).execute()
    st.cache_data.clear()
    return True, None
  except Exception as e:
    return False, str(e)


@st.cache_data(ttl=300)
def cargar_registros_db():
  try:
    response = supabase.table("registros").select("*").execute()
    data = response.data
    datos = {}
    if data:
      for row in data:
        f_str = row.get("fecha")
        nombre = row.get("nombre")
        if not f_str or not nombre:
          continue
        try:
          if datetime.strptime(f_str, "%d/%m/%Y").date() >= date(2026, 10, 14):
            if f_str not in datos:
              datos[f_str] = {}
            datos[f_str][nombre] = {
                "ida": bool(row.get("ida", False)),
                "vuelta": bool(row.get("vuelta", False)),
                "listo": bool(row.get("listo", False)),
                "estado": row.get("estado", "Ausente (No viajó)"),
                "valor": int(row.get("valor", 0) or 0),
                "turno_dia": row.get("turno_dia", "05:40"),
            }
        except ValueError:
          pass
    return datos
  except Exception:
    return {}


def guardar_registro_db(fecha_str, nombre, info):
  try:
    existing = (
        supabase.table("registros")
        .select("id")
        .eq("fecha", fecha_str)
        .eq("nombre", nombre)
        .execute()
    )
    payload = {
        "fecha": fecha_str,
        "nombre": nombre,
        "ida": info["ida"],
        "vuelta": info["vuelta"],
        "listo": info["listo"],
        "estado": info["estado"],
        "valor": info["valor"],
        "turno_dia": info.get("turno_dia", "05:40"),
    }
    if existing.data:
      supabase.table("registros").update(payload).eq(
          "id", existing.data[0]["id"]
      ).execute()
    else:
      supabase.table("registros").insert(payload).execute()
    st.cache_data.clear()
  except Exception as e:
    st.error(f"Error al guardar registro: {e}")


def eliminar_registro_db(fecha_str, nombre):
  try:
    supabase.table("registros").delete().eq("fecha", fecha_str).eq(
        "nombre", nombre
    ).execute()
    st.cache_data.clear()
  except Exception as e:
    st.error(f"Error al eliminar registro: {e}")


def recalcular_registros_desde_fecha(
    fecha_desde, tarifa_completo, tarifa_medio
):
  actualizados = 0
  try:
    res = supabase.table("registros").select("*").execute()
    for row in res.data or []:
      f_str = row.get("fecha")
      if not f_str:
        continue
      try:
        dt_f = datetime.strptime(f_str, "%d/%m/%Y").date()
      except ValueError:
        continue
      if dt_f < fecha_desde:
        continue
      ida = bool(row.get("ida", False))
      vuelta = bool(row.get("vuelta", False))
      if ida and vuelta:
        estado, valor = "Completo (Ida y Vuelta)", int(tarifa_completo)
      elif ida or vuelta:
        estado, valor = "Medio (Un solo tramo)", int(tarifa_medio)
      else:
        estado, valor = "Ausente (No viajó)", 0
      if int(row.get("valor") or 0) != valor or row.get("estado") != estado:
        supabase.table("registros").update(
            {"estado": estado, "valor": valor}
        ).eq("id", row["id"]).execute()
        actualizados += 1
    st.cache_data.clear()
    return True, actualizados, None
  except Exception as e:
    return False, actualizados, str(e)


def actualizar_valores_paciente(info, tarifa_completo, tarifa_medio):
  reg_ida = info.get("ida", False)
  reg_vuelta = info.get("vuelta", False)
  if reg_ida and reg_vuelta:
    info["estado"] = "Completo (Ida y Vuelta)"
    info["valor"] = int(tarifa_completo)
    info["listo"] = True
  elif reg_ida or reg_vuelta:
    info["estado"] = "Medio (Un solo tramo)"
    info["valor"] = int(tarifa_medio)
    info["listo"] = False
  else:
    info["estado"] = "Ausente (No viajó)"
    info["valor"] = 0
    info["listo"] = False


def normalizar_contactos(raw_contactos):
  if isinstance(raw_contactos, list):
    return raw_contactos
  if isinstance(raw_contactos, str) and raw_contactos.strip():
    try:
      parsed = json.loads(raw_contactos)
      if isinstance(parsed, list):
        return parsed
    except Exception:
      return [{"numero": raw_contactos.strip(), "relacion": "Paciente"}]
  return []


def generar_excel_bytes(datos, es_diario=False):
  wb = openpyxl.Workbook()
  ws = wb.active
  ws.title = "Resumen Diario" if es_diario else "Resumen Mensual"

  encabezados = ["Fecha", "Paciente", "Estado", "Valor ($)"]
  ws.append(encabezados)

  header_fill = PatternFill(
      start_color="1F4E78", end_color="1F4E78", fill_type="solid"
  )
  header_font = Font(color="FFFFFF", bold=True, size=11)
  thin_border = Border(
      left=Side(style="thin", color="D3D3D3"),
      right=Side(style="thin", color="D3D3D3"),
      top=Side(style="thin", color="D3D3D3"),
      bottom=Side(style="thin", color="D3D3D3"),
  )

  for col_num in range(1, 5):
    cell = ws.cell(row=1, column=col_num)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = thin_border

  fila_actual = 2
  for fecha, pacientes_dia in sorted(
      datos.items(), key=lambda x: datetime.strptime(x[0], "%d/%m/%Y")
  ):
    for nombre, info in pacientes_dia.items():
      ws.cell(row=fila_actual, column=1, value=fecha).border = thin_border
      ws.cell(row=fila_actual, column=2, value=nombre).border = thin_border
      ws.cell(row=fila_actual, column=3, value=info["estado"]).border = (
          thin_border
      )
      valor_num = int(info["valor"] or 0)
      celda_val = ws.cell(row=fila_actual, column=4, value=valor_num)
      celda_val.border = thin_border
      celda_val.number_format = '"$"#,##0'
      fila_actual += 1

  ws.cell(row=fila_actual, column=3, value="TOTAL GENERAL:").font = Font(
      bold=True
  )
  fin_sum = max(2, fila_actual - 1)
  celda_total = ws.cell(
      row=fila_actual, column=4, value=f"=SUM(D2:D{fin_sum})"
  )
  celda_total.font = Font(bold=True, color="1F4E78")
  celda_total.border = thin_border
  celda_total.number_format = '"$"#,##0'

  for col, width in {"A": 15, "B": 25, "C": 30, "D": 15}.items():
    ws.column_dimensions[col].width = width

  output = io.BytesIO()
  wb.save(output)
  output.seek(0)
  return output.getvalue()


def generar_excel_historial_detallado(historial_detalle):
  wb = openpyxl.Workbook()
  ws = wb.active
  ws.title = "Historial Detallado"

  encabezados = ["Paciente", "Fecha", "Estado / Tipo de Viaje", "Valor ($)"]
  ws.append(encabezados)

  header_fill = PatternFill(
      start_color="1F4E78", end_color="1F4E78", fill_type="solid"
  )
  header_font = Font(color="FFFFFF", bold=True, size=11)
  thin_border = Border(
      left=Side(style="thin", color="D3D3D3"),
      right=Side(style="thin", color="D3D3D3"),
      top=Side(style="thin", color="D3D3D3"),
      bottom=Side(style="thin", color="D3D3D3"),
  )

  for col_num in range(1, 5):
    cell = ws.cell(row=1, column=col_num)
    cell.fill = header_fill
    cell.font = header_font
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = thin_border

  fila_actual = 2
  for item in historial_detalle:
    ws.cell(row=fila_actual, column=1, value=item["nombre"]).border = (
        thin_border
    )
    ws.cell(row=fila_actual, column=2, value=item["fecha"]).border = thin_border
    ws.cell(row=fila_actual, column=3, value=item["estado"]).border = (
        thin_border
    )
    celda_val = ws.cell(row=fila_actual, column=4, value=item["valor"])
    celda_val.border = thin_border
    celda_val.number_format = '"$"#,##0'
    fila_actual += 1

  if historial_detalle:
    ws.cell(row=fila_actual, column=3, value="TOTAL:").font = Font(bold=True)
    celda_tot = ws.cell(
        row=fila_actual, column=4, value=f"=SUM(D2:D{fila_actual-1})"
    )
    celda_tot.font = Font(bold=True, color="1F4E78")
    celda_tot.border = thin_border
    celda_tot.number_format = '"$"#,##0'

  for col, width in {"A": 25, "B": 15, "C": 30, "D": 15}.items():
    ws.column_dimensions[col].width = width

  output = io.BytesIO()
  wb.save(output)
  output.seek(0)
  return output.getvalue()


def generar_pdf_historial_detallado(historial_detalle, titulo_reporte):
  buffer = io.BytesIO()
  doc = SimpleDocTemplate(
      buffer,
      pagesize=letter,
      rightMargin=30,
      leftMargin=30,
      topMargin=30,
      bottomMargin=30,
  )
  styles = getSampleStyleSheet()
  title_style = ParagraphStyle(
      "TitleStyle",
      parent=styles["Heading1"],
      fontName="Helvetica-Bold",
      fontSize=15,
      textColor=colors.HexColor("#1F4E78"),
      spaceAfter=10,
  )
  normal_style = ParagraphStyle(
      "NormalStyle",
      parent=styles["Normal"],
      fontName="Helvetica",
      fontSize=10,
      textColor=colors.HexColor("#333333"),
  )

  elements = [
      Paragraph("Gestión de Traslados - Diálisis", title_style),
      Paragraph(titulo_reporte, normal_style),
      Paragraph(
          f"Fecha de emisión: {datetime.now().strftime('%d/%m/%Y')}",
          normal_style,
      ),
      Spacer(1, 15),
  ]

  total_val = sum(int(item.get("valor", 0) or 0) for item in historial_detalle)
  table_data = [["Paciente", "Fecha", "Estado / Tipo de Viaje", "Valor"]]
  for item in historial_detalle:
    table_data.append(
        [item["nombre"], item["fecha"], item["estado"], f"${item['valor']:,}"]
    )
  table_data.append(["", "", "TOTAL", f"${total_val:,}"])

  t = Table(table_data, colWidths=[150, 90, 200, 100])
  t.setStyle(
      TableStyle([
          ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
          ("TEXTCOLOR", (0, 0), (-1, 0), colors.whitesmoke),
          ("ALIGN", (0, 0), (-1, -1), "CENTER"),
          ("ALIGN", (0, 1), (0, -1), "LEFT"),
          ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
          ("FONTSIZE", (0, 0), (-1, 0), 10),
          ("BOTTOMPADDING", (0, 0), (-1, 0), 6),
          ("BACKGROUND", (0, 1), (-1, -2), colors.HexColor("#F9F9F9")),
          ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#D9E1F2")),
          ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
          ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#D3D3D3")),
          ("FONTNAME", (0, 1), (-1, -2), "Helvetica"),
          ("FONTSIZE", (0, 1), (-1, -1), 9),
          ("TOPPADDING", (0, 1), (-1, -1), 5),
          ("BOTTOMPADDING", (0, 1), (-1, -1), 5),
      ])
  )
  elements.append(t)
  doc.build(elements)
  buffer.seek(0)
  return buffer.getvalue()


def generar_excel_planilla_matricial(
    datos_registros, todos_pacs, anio_sel, mes_sel, tarifa_completo
):
  wb = openpyxl.Workbook()
  ws = wb.active

  nombre_mes_str = NOMBRES_MESES.get(mes_sel, "Mes")
  ws.title = f"Planilla {nombre_mes_str}"

  # Impresión horizontal en una sola hoja de ancho con márgenes estrechos
  ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
  ws.page_setup.paperSize = ws.PAPERSIZE_A4
  ws.sheet_properties.pageSetUpPr.fitToPage = True
  ws.page_setup.fitToWidth = 1
  ws.page_setup.fitToHeight = 0
  ws.page_margins.left = 0.25
  ws.page_margins.right = 0.25
  ws.page_margins.top = 0.35
  ws.page_margins.bottom = 0.35
  ws.page_margins.header = 0.15
  ws.page_margins.footer = 0.15

  header_fill = PatternFill(
      start_color="1F4E78", end_color="1F4E78", fill_type="solid"
  )
  total_fill = PatternFill(
      start_color="D9E1F2", end_color="D9E1F2", fill_type="solid"
  )
  header_font = Font(color="FFFFFF", bold=True, size=9)
  total_font = Font(bold=True, size=9, color="1F4E78")

  thin_border = Border(
      left=Side(style="thin", color="D3D3D3"),
      right=Side(style="thin", color="D3D3D3"),
      top=Side(style="thin", color="D3D3D3"),
      bottom=Side(style="thin", color="D3D3D3"),
  )

  mwf_nombres = [p["nombre"] for p in todos_pacs if p.get("grupo") == "MWF"]
  tts_nombres = [p["nombre"] for p in todos_pacs if p.get("grupo") == "TTS"]

  dias_mes_total = calendar.monthrange(anio_sel, mes_sel)[1]
  fechas_g, dias_g = [], []
  letras_dias = {0: "L", 1: "M", 2: "M", 3: "J", 4: "V", 5: "S", 6: "D"}

  for dia in range(1, dias_mes_total + 1):
    dt_obj = date(anio_sel, mes_sel, dia)
    if dt_obj.weekday() != 6:
      fechas_g.append(dia)
      dias_g.append(letras_dias[dt_obj.weekday()])

  col_total_viajes = len(fechas_g) + 3
  col_total_pesos = len(fechas_g) + 4

  def construir_bloque(fila_inicio, titulo_grupo, nombres_grupo, lbl_total):
    ws.cell(
        row=fila_inicio, column=1, value=f"{nombre_mes_str.upper()}-{anio_sel}"
    ).font = Font(bold=True, size=9)

    c_f = ws.cell(row=fila_inicio, column=2, value="Fecha")
    c_f.fill, c_f.font, c_f.border = header_fill, header_font, thin_border
    c_f.alignment = Alignment(horizontal="center")

    for idx, d in enumerate(dias_g, start=3):
      cell = ws.cell(row=fila_inicio, column=idx, value=d)
      cell.fill, cell.font, cell.border = header_fill, header_font, thin_border
      cell.alignment = Alignment(horizontal="center")

    for col_i, txt in (
        (col_total_viajes, "Viajes"),
        (col_total_pesos, "Pesos ($)"),
    ):
      c_h = ws.cell(row=fila_inicio, column=col_i, value=txt)
      c_h.fill, c_h.font, c_h.border = header_fill, header_font, thin_border
      c_h.alignment = Alignment(horizontal="center")

    fila_dias = fila_inicio + 1
    c_g = ws.cell(row=fila_dias, column=2, value=titulo_grupo)
    c_g.fill, c_g.font, c_g.border = header_fill, header_font, thin_border

    for idx, f in enumerate(fechas_g, start=3):
      cell = ws.cell(row=fila_dias, column=idx, value=f)
      cell.fill, cell.font, cell.border = header_fill, header_font, thin_border
      cell.alignment = Alignment(horizontal="center")

    for col_i in (col_total_viajes, col_total_pesos):
      c_ex = ws.cell(row=fila_dias, column=col_i, value="")
      c_ex.fill, c_ex.border = header_fill, thin_border

    fila = fila_dias + 1
    inicio_datos = fila

    for nombre in nombres_grupo:
      c_n = ws.cell(row=fila, column=2, value=nombre)
      c_n.border, c_n.font = thin_border, Font(size=9)

      for idx, f in enumerate(fechas_g, start=3):
        f_str = f"{f:02d}/{mes_sel:02d}/{anio_sel}"
        val_num = None
        if f_str in datos_registros and nombre in datos_registros[f_str]:
          info_reg = datos_registros[f_str][nombre]
          ida = info_reg.get("ida", False)
          vuelta = info_reg.get("vuelta", False)
          if ida and vuelta:
            val_num = 1
          elif ida or vuelta:
            val_num = 0.5
        c = ws.cell(row=fila, column=idx, value=val_num)
        c.border, c.font = thin_border, Font(size=9)
        c.alignment = Alignment(horizontal="center")
        if val_num is not None:
          c.number_format = "0.0"

      col_ini = openpyxl.utils.get_column_letter(3)
      col_fin = openpyxl.utils.get_column_letter(len(fechas_g) + 2)
      col_tv_let = openpyxl.utils.get_column_letter(col_total_viajes)

      c_v = ws.cell(
          row=fila,
          column=col_total_viajes,
          value=f"=SUM({col_ini}{fila}:{col_fin}{fila})",
      )
      c_v.border, c_v.font = thin_border, Font(bold=True, size=9)
      c_v.alignment, c_v.number_format = Alignment(horizontal="center"), "0.0"

      c_p = ws.cell(
          row=fila,
          column=col_total_pesos,
          value=f"={col_tv_let}{fila}*{int(tarifa_completo)}",
      )
      c_p.border, c_p.font = thin_border, Font(bold=True, size=9)
      c_p.alignment, c_p.number_format = Alignment(horizontal="right"), '"$"#,##0'
      fila += 1

    fin_datos = max(inicio_datos, fila - 1)
    c_tl = ws.cell(row=fila, column=2, value=lbl_total)
    c_tl.fill, c_tl.font, c_tl.border = total_fill, total_font, thin_border

    for idx in range(3, len(fechas_g) + 3):
      col_let = openpyxl.utils.get_column_letter(idx)
      c_d = ws.cell(
          row=fila,
          column=idx,
          value=f"=SUM({col_let}{inicio_datos}:{col_let}{fin_datos})",
      )
      c_d.fill, c_d.font, c_d.border = total_fill, total_font, thin_border
      c_d.alignment, c_d.number_format = Alignment(horizontal="center"), "0.0"

    col_tv_let = openpyxl.utils.get_column_letter(col_total_viajes)
    c_tv = ws.cell(
        row=fila,
        column=col_total_viajes,
        value=f"=SUM({col_tv_let}{inicio_datos}:{col_tv_let}{fin_datos})",
    )
    c_tv.fill, c_tv.font, c_tv.border = total_fill, total_font, thin_border
    c_tv.alignment, c_tv.number_format = Alignment(horizontal="center"), "0.0"

    col_tp_let = openpyxl.utils.get_column_letter(col_total_pesos)
    c_tp = ws.cell(
        row=fila,
        column=col_total_pesos,
        value=f"=SUM({col_tp_let}{inicio_datos}:{col_tp_let}{fin_datos})",
    )
    c_tp.fill, c_tp.font, c_tp.border = total_fill, total_font, thin_border
    c_tp.alignment, c_tp.number_format = Alignment(horizontal="right"), '"$"#,##0'

    return fila, f"{col_tp_let}{fila}"

  fila_tot_g1, coord_g1 = construir_bloque(
      1, "Grupo 1 (L-M-V)", mwf_nombres, "TOTAL GRUPO 1"
  )
  fila_tot_g2, coord_g2 = construir_bloque(
      fila_tot_g1 + 3, "Grupo 2 (M-J-S)", tts_nombres, "TOTAL GRUPO 2"
  )

  fila_gt = fila_tot_g2 + 2
  col_mid_start = 3 + max(1, len(fechas_g) // 4)
  col_mid_end = min(col_total_pesos, col_mid_start + 9)
  ws.merge_cells(
      start_row=fila_gt,
      start_column=col_mid_start,
      end_row=fila_gt,
      end_column=col_mid_end,
  )
  celda_gt = ws.cell(
      row=fila_gt,
      column=col_mid_start,
      value=f'="TOTAL GENERAL: "&TEXT({coord_g1}+{coord_g2},"$#,##0")',
  )
  celda_gt.font = Font(bold=True, size=14, color="1F4E78")
  celda_gt.fill = PatternFill(
      start_color="BDD7EE", end_color="BDD7EE", fill_type="solid"
  )
  celda_gt.alignment = Alignment(horizontal="center", vertical="center")
  ws.row_dimensions[fila_gt].height = 28

  ws.column_dimensions["A"].width = 3
  ws.column_dimensions["B"].width = 24
  for col_idx in range(3, col_total_pesos + 1):
    col_letra = openpyxl.utils.get_column_letter(col_idx)
    if col_idx == col_total_viajes:
      ws.column_dimensions[col_letra].width = 10
    elif col_idx == col_total_pesos:
      ws.column_dimensions[col_letra].width = 14
    else:
      ws.column_dimensions[col_letra].width = 3.8

  output = io.BytesIO()
  wb.save(output)
  output.seek(0)
  return output.getvalue()


# Título principal limpio
st.title("Gestión de Traslados")

if "menu_actual" not in st.session_state:
  st.session_state["menu_actual"] = "Registrar / Actualizar Viajes"

col_nav1, col_nav2, col_nav3, col_nav4 = st.columns(4)
with col_nav1:
  if st.button("📋 Registrar", use_container_width=True, key="nav_registrar"):
    st.session_state["menu_actual"] = "Registrar / Actualizar Viajes"
with col_nav2:
  if st.button("📊 Resumen", use_container_width=True, key="nav_resumen"):
    st.session_state["menu_actual"] = "Resumen Mensual"
with col_nav3:
  if st.button("📂 Historial", use_container_width=True, key="nav_historial"):
    st.session_state["menu_actual"] = "Historial de Pacientes"
with col_nav4:
  if st.button("📅 Planilla", use_container_width=True, key="nav_planilla"):
    st.session_state["menu_actual"] = "Planilla Matricial"

menu = st.session_state["menu_actual"]

tarifa_completo, tarifa_medio = cargar_tarifas_db()
datos = cargar_registros_db()
todos_pacientes = cargar_pacientes_db()

if menu == "Registrar / Actualizar Viajes":
  with st.expander("💰 Editor de Tarifa", expanded=False):
    st.caption(
        f"Tarifa vigente: Completo ${tarifa_completo:,} · Medio"
        f" ${tarifa_medio:,}"
    )
    c_tc, c_tm = st.columns(2)
    nuevo_completo = c_tc.number_input(
        "Ida y vuelta ($)",
        min_value=0,
        step=500,
        value=int(tarifa_completo),
        key="input_tarifa_completo",
    )
    nuevo_medio = c_tm.number_input(
        "Un solo tramo ($)",
        min_value=0,
        step=500,
        value=int(tarifa_medio),
        key="input_tarifa_medio",
    )
    recalcular_desde = st.date_input(
        "Recalcular registros existentes desde",
        value=date.today(),
        key="fecha_recalcular_tarifa",
    )
    recalcular_check = st.checkbox(
        "Aplicar nuevas tarifas a registros guardados desde esa fecha",
        value=False,
        key="chk_recalcular_tarifa",
    )
    if st.button(
        "💾 Guardar Tarifa",
        type="primary",
        use_container_width=True,
        key="btn_guardar_tarifa",
    ):
      ok, err = guardar_tarifas_db(nuevo_completo, nuevo_medio)
      if not ok:
        st.error(
            f"No se pudo guardar en Supabase (revisá tabla `configuracion`): {err}"
        )
      else:
        msg = "Tarifa actualizada."
        if recalcular_check:
          ok_r, cant_r, err_r = recalcular_registros_desde_fecha(
              recalcular_desde, nuevo_completo, nuevo_medio
          )
          if ok_r:
            msg += f" Se recalcularon {cant_r} registro(s)."
          else:
            st.warning(f"Tarifa guardada, pero falló el recálculo: {err_r}")
        st.success(msg)
        st.rerun()

  with st.expander("➕ Agregar Nuevo Paciente al Sistema"):
    nuevo_nombre = st.text_input(
        "Nombre y Apellido del Paciente", key="nuevo_nombre_paciente"
    )
    nuevo_grupo = st.selectbox(
        "Grupo por Defecto",
        [
            "Grupo 1 (Lunes, Miércoles, Viernes)",
            "Grupo 2 (Martes, Jueves, Sábados)",
        ],
        key="nuevo_grupo_paciente",
    )
    nuevo_turno = st.selectbox(
        "Horario Habitual", TURNOS_DISPONIBLES, key="nuevo_turno_paciente"
    )
    nuevo_maps = st.text_input(
        "Enlace de Google Maps (Opcional)", key="nuevo_maps_paciente"
    )
    nuevo_tel = st.text_input(
        "Número de Teléfono Principal (Opcional)", key="nuevo_tel_paciente"
    )
    nueva_rel_tel = st.text_input(
        "Relación de este teléfono (Ej: Paciente, Hijo/a)",
        value="Paciente",
        key="nuevo_rel_paciente",
    )

    if st.button(
        "💾 Guardar Nuevo Paciente",
        type="primary",
        use_container_width=True,
        key="btn_guardar_nuevo_paciente",
    ):
      if nuevo_nombre.strip() == "":
        st.error("Por favor, escribe el nombre del paciente.")
      else:
        lista_contactos = []
        if nuevo_tel.strip():
          lista_contactos.append({
              "numero": nuevo_tel.strip(),
              "relacion": nueva_rel_tel.strip() or "Paciente",
          })
        nuevo_grupo_val = "MWF" if "Grupo 1" in nuevo_grupo else "TTS"
        ok, err = guardar_paciente_db(
            None,
            nuevo_grupo_val,
            nuevo_nombre.strip(),
            nuevo_turno,
            nuevo_maps.strip(),
            lista_contactos,
        )
        if ok:
          st.success(f"¡Paciente '{nuevo_nombre}' agregado con éxito!")
          st.rerun()
        else:
          st.error(f"Error al guardar nuevo paciente: {err}")

  fecha_seleccionada = st.date_input(
      "Selecciona la fecha", datetime.now(), key="fecha_registro_dia"
  )
  fecha_str = fecha_seleccionada.strftime("%d/%m/%Y")
  fecha_key = safe_key_part(fecha_str, "fecha")

  if fecha_seleccionada < date(2026, 10, 14):
    st.error(
        "⚠️ Los registros de traslados comienzan a partir del 14 de octubre de"
        " 2026."
    )
  elif fecha_seleccionada.weekday() == 6:
    st.warning("⚠️ Los domingos no hay servicio programado.")
  else:
    if fecha_str not in datos:
      datos[fecha_str] = {}

    with st.expander(
        "⚙️ Seleccionar pacientes y turnos de hoy", expanded=False
    ):
      st.write("Marca únicamente los pacientes que viajan hoy y ajusta su turno:")
      for idx_p, p in enumerate(todos_pacientes):
        p_nombre = p["nombre"]
        p_key = safe_key_part(p.get("id") or p_nombre, f"pac_{idx_p}")
        ya_marcado_hoy = p_nombre in datos[fecha_str]

        cols_sel = st.columns([3, 2])
        seleccionado = cols_sel[0].checkbox(
            f"{p_nombre} ({p.get('turno', '05:40')})",
            value=ya_marcado_hoy,
            key=f"chk_sel_{fecha_key}_{p_key}",
        )
        turno_actual_dia = (
            datos[fecha_str][p_nombre].get("turno_dia", p.get("turno", "05:40"))
            if ya_marcado_hoy
            else p.get("turno", "05:40")
        )
        idx_turno = (
            TURNOS_DISPONIBLES.index(turno_actual_dia)
            if turno_actual_dia in TURNOS_DISPONIBLES
            else 0
        )
        turno_dia = cols_sel[1].selectbox(
            "Turno",
            TURNOS_DISPONIBLES,
            index=idx_turno,
            key=f"sel_turno_{fecha_key}_{p_key}",
            label_visibility="collapsed",
        )

        if seleccionado and not ya_marcado_hoy:
          info_nuevo = {
              "ida": False,
              "vuelta": False,
              "listo": False,
              "estado": "Ausente (No viajó)",
              "valor": 0,
              "turno_dia": turno_dia,
          }
          datos[fecha_str][p_nombre] = info_nuevo
          guardar_registro_db(fecha_str, p_nombre, info_nuevo)
          st.rerun()
        elif not seleccionado and ya_marcado_hoy:
          del datos[fecha_str][p_nombre]
          eliminar_registro_db(fecha_str, p_nombre)
          st.rerun()
        elif seleccionado and ya_marcado_hoy and turno_dia != turno_actual_dia:
          datos[fecha_str][p_nombre]["turno_dia"] = turno_dia
          guardar_registro_db(fecha_str, p_nombre, datos[fecha_str][p_nombre])
          st.rerun()

    pacientes_dia = datos[fecha_str]

    def esta_finalizado(p_nombre):
      info = pacientes_dia.get(p_nombre, {})
      return (info.get("ida", False) and info.get("vuelta", False)) or info.get(
          "listo", False
      )

    pendientes_totales = sum(
        1 for nom in pacientes_dia if not esta_finalizado(nom)
    )
    st.metric(label="👥 Pacientes Pendientes Hoy", value=pendientes_totales)

    if not pacientes_dia:
      st.info("No hay pacientes asignados para esta fecha.")
    else:
      for turno in TURNOS_DISPONIBLES:
        turno_key = safe_key_part(turno, "turno")
        lista_turno = [
            (nombre, info)
            for nombre, info in pacientes_dia.items()
            if info.get("turno_dia", "05:40") == turno
        ]
        if not lista_turno:
          continue
        lista_turno.sort(
            key=lambda item: (1 if item[1].get("listo", False) else 0, item[0])
        )
        st.subheader(f"🕒 Turno {turno}")
        for idx_t, (nombre, info) in enumerate(lista_turno):
          pac_meta = next(
              (x for x in todos_pacientes if x["nombre"] == nombre), {}
          )
          p_key = safe_key_part(pac_meta.get("id") or nombre, f"item_{idx_t}")
          reg_ida = bool(info.get("ida", False))
          reg_vuelta = bool(info.get("vuelta", False))
          is_listo = bool(info.get("listo", False))

          with st.container(border=True):
            estado_icono = (
                "🟢"
                if (reg_ida and reg_vuelta)
                else ("🟡" if (reg_ida or reg_vuelta or is_listo) else "⚪")
            )
            finalizado_txt = " *[Finalizado]*" if is_listo else ""
            st.markdown(f"**{estado_icono} {nombre}**{finalizado_txt}")

            links_html = ""
            maps_link = pac_meta.get("maps_link", "")
            if maps_link:
              links_html += (
                  f'<a class="chip-link" href="{maps_link}"'
                  ' target="_blank">📍 Maps</a>'
              )
            for c in normalizar_contactos(pac_meta.get("contactos", [])):
              num = c.get("numero", "")
              rel = c.get("relacion", "Tel")
              if num:
                links_html += (
                    f'<a class="chip-link" href="tel:{num}">📞 {rel}:'
                    f" {num}</a>"
                )
            if links_html:
              st.markdown(links_html, unsafe_allow_html=True)

            col_b1, col_b2, col_b3 = st.columns([2.2, 2.2, 1.6])

            label_ida = "✅ Ida" if reg_ida else "❌ Ida"
            if col_b1.button(
                label_ida,
                key=f"t_{turno_key}_i_{p_key}_{fecha_key}",
                use_container_width=True,
                disabled=is_listo,
            ):
              info["ida"] = not reg_ida
              actualizar_valores_paciente(info, tarifa_completo, tarifa_medio)
              guardar_registro_db(fecha_str, nombre, info)
              st.rerun()

            label_vuelta = "✅ Vuelta" if reg_vuelta else "❌ Vuelta"
            if col_b2.button(
                label_vuelta,
                key=f"t_{turno_key}_v_{p_key}_{fecha_key}",
                use_container_width=True,
                disabled=is_listo,
            ):
              info["vuelta"] = not reg_vuelta
              actualizar_valores_paciente(info, tarifa_completo, tarifa_medio)
              guardar_registro_db(fecha_str, nombre, info)
              st.rerun()

            if not is_listo:
              if col_b3.button(
                  "🏁 Fin",
                  key=f"t_{turno_key}_f_{p_key}_{fecha_key}",
                  use_container_width=True,
              ):
                info["listo"] = True
                guardar_registro_db(fecha_str, nombre, info)
                st.rerun()
            else:
              if col_b3.button(
                  "🔄 Abrir",
                  key=f"t_{turno_key}_r_{p_key}_{fecha_key}",
                  use_container_width=True,
              ):
                info["listo"] = False
                guardar_registro_db(fecha_str, nombre, info)
                st.rerun()

            st.caption(f"{info.get('estado', '')} — ${info.get('valor', 0):,}")

      datos_dia_export = {fecha_str: pacientes_dia}
      excel_diario = generar_excel_bytes(datos_dia_export, es_diario=True)
      st.download_button(
          "📥 Descargar Excel Diario",
          data=excel_diario,
          file_name=f"traslados_{fecha_str.replace('/', '-')}.xlsx",
          mime=(
              "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
          ),
          use_container_width=True,
          key=f"dl_excel_diario_{fecha_key}",
      )

elif menu == "Resumen Mensual":
  st.subheader("📊 Resumen Mensual")
  hoy = date.today()
  col_m, col_a = st.columns(2)
  mes_sel = col_m.selectbox(
      "Mes",
      list(range(1, 13)),
      index=hoy.month - 1,
      format_func=lambda m: NOMBRES_MESES[m],
      key="res_mes",
  )
  anio_sel = col_a.number_input(
      "Año",
      min_value=2026,
      max_value=2035,
      value=max(2026, hoy.year),
      step=1,
      key="res_anio",
  )

  datos_mes = {}
  total_mes = 0
  for f_str, pacs in datos.items():
    try:
      dt_f = datetime.strptime(f_str, "%d/%m/%Y").date()
      if dt_f.year == anio_sel and dt_f.month == mes_sel:
        datos_mes[f_str] = pacs
        for _, info in pacs.items():
          total_mes += int(info.get("valor", 0) or 0)
    except ValueError:
      continue

  st.metric("Recaudación del Mes", f"${total_mes:,}")
  if datos_mes:
    excel_mes = generar_excel_bytes(datos_mes, es_diario=False)
    st.download_button(
        "📥 Descargar Excel Mensual",
        data=excel_mes,
        file_name=f"resumen_{mes_sel:02d}_{anio_sel}.xlsx",
        mime=(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        ),
        use_container_width=True,
        key=f"dl_excel_mes_{mes_sel}_{anio_sel}",
    )
  else:
    st.info("No hay registros para el mes seleccionado.")

elif menu == "Historial de Pacientes":
  st.subheader("📂 Historial de Pacientes")
  nombres_pac = sorted({p["nombre"] for p in todos_pacientes if p.get("nombre")})
  if not nombres_pac:
    st.info("No hay pacientes cargados.")
  else:
    meses_disponibles = {}
    for f_str in datos.keys():
      try:
        dt_f = datetime.strptime(f_str, "%d/%m/%Y").date()
        clave = f"{dt_f.year}-{dt_f.month:02d}"
        meses_disponibles[clave] = f"{NOMBRES_MESES[dt_f.month]} {dt_f.year}"
      except ValueError:
        continue

    opciones_mes = ["Todos los meses"] + [
        meses_disponibles[k]
        for k in sorted(meses_disponibles.keys(), reverse=True)
    ]
    etiqueta_a_clave = {v: k for k, v in meses_disponibles.items()}

    col_p, col_m = st.columns([3, 2])
    pac_sel = col_p.selectbox(
        "Selecciona un paciente", nombres_pac, key="hist_pac_sel"
    )
    mes_filtro_label = col_m.selectbox(
        "Filtrar por mes", opciones_mes, key="hist_mes_sel"
    )
    clave_mes_sel = etiqueta_a_clave.get(mes_filtro_label)

    detalle = []
    total_viajes_monto = 0
    for f_str, pacs in sorted(
        datos.items(), key=lambda x: datetime.strptime(x[0], "%d/%m/%Y")
    ):
      try:
        dt_f = datetime.strptime(f_str, "%d/%m/%Y").date()
      except ValueError:
        continue

      if clave_mes_sel and f"{dt_f.year}-{dt_f.month:02d}" != clave_mes_sel:
        continue

      if pac_sel in pacs:
        info = pacs[pac_sel]
        valor_num = int(info.get("valor", 0) or 0)
        total_viajes_monto += valor_num
        detalle.append({
            "nombre": pac_sel,
            "fecha": f_str,
            "estado": info.get("estado", ""),
            "valor": valor_num,
        })

    if detalle:
      m1, m2 = st.columns(2)
      m1.metric("Viajes en el filtro", len(detalle))
      m2.metric("Monto acumulado", f"${total_viajes_monto:,}")

      st.dataframe(detalle, use_container_width=True, hide_index=True)
      sufijo_mes = (
          f"_{clave_mes_sel}" if clave_mes_sel else "_todos_los_meses"
      )
      pac_key = safe_key_part(pac_sel, "pac")
      mes_key = safe_key_part(clave_mes_sel or "all", "all")
      titulo_pdf = (
          f"Historial de {pac_sel} ({mes_filtro_label})"
          if clave_mes_sel
          else f"Historial de {pac_sel} (Todos los meses)"
      )
      c_ex, c_pd = st.columns(2)
      c_ex.download_button(
          "📥 Excel",
          data=generar_excel_historial_detallado(detalle),
          file_name=f"historial_{pac_sel.replace(' ', '_')}{sufijo_mes}.xlsx",
          mime=(
              "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
          ),
          use_container_width=True,
          key=f"dl_hist_excel_{pac_key}_{mes_key}",
      )
      c_pd.download_button(
          "📄 PDF",
          data=generar_pdf_historial_detallado(detalle, titulo_pdf),
          file_name=f"historial_{pac_sel.replace(' ', '_')}{sufijo_mes}.pdf",
          mime="application/pdf",
          use_container_width=True,
          key=f"dl_hist_pdf_{pac_key}_{mes_key}",
      )
    else:
      st.info(
          f"No hay viajes registrados para {pac_sel} en"
          f" {mes_filtro_label.lower()}."
      )

elif menu == "Planilla Matricial":
  st.subheader("📅 Planilla Matricial Mensual")
  hoy = date.today()
  col_m, col_a = st.columns(2)
  mes_sel = col_m.selectbox(
      "Mes",
      list(range(1, 13)),
      index=hoy.month - 1,
      format_func=lambda m: NOMBRES_MESES[m],
      key="mat_mes",
  )
  anio_sel = col_a.number_input(
      "Año",
      min_value=2026,
      max_value=2035,
      value=max(2026, hoy.year),
      step=1,
      key="mat_anio",
  )

  excel_mat = generar_excel_planilla_matricial(
      datos, todos_pacientes, int(anio_sel), int(mes_sel), tarifa_completo
  )
  st.download_button(
      "📥 Descargar Planilla Matricial (.xlsx)",
      data=excel_mat,
      file_name=f"planilla_matricial_{mes_sel:02d}_{anio_sel}.xlsx",
      mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      type="primary",
      use_container_width=True,
      key=f"dl_mat_{int(mes_sel)}_{int(anio_sel)}",
  )
