import streamlit as st
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os
from datetime import datetime
import io

# ── Configuración de página ───────────────────────────────────
st.set_page_config(
    page_title="Generador de RFPs – Mercado Libre",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# ── CSS personalizado ─────────────────────────────────────────
st.markdown("""
<style>
    .main-header {
        background: linear-gradient(135deg, #1F4E79, #2E75B6);
        color: white;
        padding: 24px 32px;
        border-radius: 12px;
        margin-bottom: 24px;
    }
    .main-header h1 { margin: 0; font-size: 28px; }
    .main-header p  { margin: 6px 0 0; opacity: .85; font-size: 14px; }
    .section-title {
        background: #EBF3FB;
        border-left: 4px solid #1F4E79;
        padding: 10px 16px;
        border-radius: 4px;
        font-weight: bold;
        color: #1F4E79;
        margin: 20px 0 12px;
    }
    .rfp-card {
        border: 2px solid #CBD5E1;
        border-radius: 10px;
        padding: 16px;
        margin: 8px 0;
        cursor: pointer;
        transition: all .2s;
    }
    .note-box {
        background: #FFF9E6;
        border-left: 4px solid #FFD966;
        padding: 10px 14px;
        border-radius: 4px;
        font-size: 13px;
        color: #92400E;
        margin: 10px 0;
    }
    .warn-box {
        background: #FEF2F2;
        border-left: 4px solid #EF4444;
        padding: 10px 14px;
        border-radius: 4px;
        font-size: 13px;
        color: #991B1B;
        margin: 10px 0;
    }
    .ok-box {
        background: #D1FAE5;
        border-left: 4px solid #10B981;
        padding: 12px 16px;
        border-radius: 6px;
        font-size: 14px;
        color: #065F46;
        margin: 12px 0;
    }
    div[data-testid="stCheckbox"] { margin: 6px 0; }
    .stButton > button {
        background: #1F4E79 !important;
        color: white !important;
        border: none !important;
        border-radius: 8px !important;
        padding: 12px 32px !important;
        font-size: 15px !important;
        font-weight: bold !important;
        width: 100%;
    }
    .stButton > button:hover { background: #2E75B6 !important; }
</style>
""", unsafe_allow_html=True)

# ── Utilidades DOCX ───────────────────────────────────────────
def set_bg(cell, hex_c):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_c)
    tcPr.append(shd)

def ctxt(cell, txt, bold=False, col=None, sz=10, al=WD_ALIGN_PARAGRAPH.LEFT):
    cell.text = ''
    p = cell.paragraphs[0]
    p.alignment = al
    r = p.add_run(txt)
    r.bold = bold
    r.font.size = Pt(sz)
    r.font.name = 'Arial'
    if col:
        r.font.color.rgb = RGBColor.from_string(col)

def h1(doc, t):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    r = p.add_run(t)
    r.bold = True; r.font.size = Pt(13); r.font.name = 'Arial'
    r.font.color.rgb = RGBColor.from_string('1F4E79')

def h2(doc, t):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    r = p.add_run(t)
    r.bold = True; r.font.size = Pt(11); r.font.name = 'Arial'
    r.font.color.rgb = RGBColor.from_string('2E75B6')

def par(doc, t, bd=False):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    r = p.add_run(t)
    r.bold = bd; r.font.size = Pt(10); r.font.name = 'Arial'

def bul(doc, t):
    p = doc.add_paragraph(style='List Bullet')
    r = p.add_run(t)
    r.font.size = Pt(10); r.font.name = 'Arial'

def instr(doc, t):
    p = doc.add_paragraph()
    r = p.add_run('⚑ INSTRUCCIÓN: ' + t)
    r.bold = True; r.font.size = Pt(9); r.font.name = 'Arial'
    r.font.color.rgb = RGBColor.from_string('C00000')

def nota(doc, t):
    p = doc.add_paragraph()
    r = p.add_run('✔ NOTA: ' + t)
    r.italic = True; r.font.size = Pt(9); r.font.name = 'Arial'
    r.font.color.rgb = RGBColor.from_string('375623')

def campo(doc, lab, val):
    p = doc.add_paragraph()
    r1 = p.add_run(lab + ': '); r1.bold = True; r1.font.size = Pt(10); r1.font.name = 'Arial'
    r2 = p.add_run(val if val else '___'); r2.font.size = Pt(10); r2.font.name = 'Arial'

def tbl(doc, hdrs, rows, ch='1F4E79', ct='FFFFFF'):
    t = doc.add_table(rows=1+len(rows), cols=len(hdrs))
    t.style = 'Table Grid'
    for j, h in enumerate(hdrs):
        c = t.cell(0, j); set_bg(c, ch); ctxt(c, h, True, ct, 9, WD_ALIGN_PARAGRAPH.CENTER)
    for i, row in enumerate(rows):
        f = 'EBF3FB' if i % 2 == 0 else 'FFFFFF'
        for j, v in enumerate(row):
            c = t.cell(i+1, j); set_bg(c, f); ctxt(c, str(v), sz=9)
    doc.add_paragraph()

def tbl_banner(doc, txt, color):
    t = doc.add_table(rows=1, cols=1); t.style = 'Table Grid'
    set_bg(t.cell(0,0), color)
    ctxt(t.cell(0,0), txt, True, 'FFFFFF', 10, WD_ALIGN_PARAGRAPH.CENTER)

def head(doc, tit, site, fech, anal, apro):
    t = doc.add_table(rows=2, cols=4); t.style = 'Table Grid'
    c0 = t.cell(0,0); c0.merge(t.cell(1,0))
    set_bg(c0, '1F4E79')
    ctxt(c0, 'RFP – ' + tit + '\n' + site, True, 'FFFFFF', 11, WD_ALIGN_PARAGRAPH.CENTER)
    for j, (lb, rv) in enumerate([['Revisión:','A'], ['Fecha:', fech or '___'],
                                    ['Analista:', anal or '___'], ['Aprobado:', apro or '___']]):
        col = j + 1
        if col < 4:
            set_bg(t.cell(0, col), '2E75B6')
            ctxt(t.cell(0, col), lb, True, 'FFFFFF', 9, WD_ALIGN_PARAGRAPH.CENTER)
            ctxt(t.cell(1, col), rv, sz=9, al=WD_ALIGN_PARAGRAPH.CENTER)
    doc.add_paragraph()

def calendario(doc):
    h1(doc, 'Calendario de Fechas')
    tbl(doc, ['Hito', 'Fecha'],
        [['Entrega de RFP a proveedores', '_____'],
         ['Sesión de preguntas y respuestas', '_____'],
         ['Recorrido en campo', '_____'],
         ['Envío máximo de dudas', '_____'],
         ['Entrega de propuestas', '_____'],
         ['Asignación de ganador', '_____'],
         ['Elaboración de PO / Contrato', '_____'],
         ['Inicio de trabajos', '_____'],
         ['Terminación de trabajos', '_____'],
         ['Entrega de UVIE', '_____']])

def seguridad(doc):
    h1(doc, 'Requisitos de Seguridad – Ingreso al Site Meli')
    nota(doc, 'Sección fija – NO modificar. Aplica a todos los sites Meli.')
    for r in ['Registro patronal de la empresa contratista.',
              'Listado del personal con números de contacto.',
              'Copia de identificación oficial.',
              'Pago del SUA actualizado mensualmente.',
              'Constancia DC-3 conforme a los trabajos.',
              'Análisis de riesgos de actividades.',
              'Acreditación del supervisor de seguridad para trabajos de alto riesgo.',
              'Constancia de aptitud médica (máx. 72 horas).',
              'Prueba antidoping máx. 72 horas (5 elementos).',
              'Aprobar curso de inducción Meli.',
              'EPP básico: zapatos dieléctricos, chaleco naranja, casco blanco, guantes, lentes.',
              'Toda la documentación cargada y validada en plataforma Certronic.']:
        bul(doc, r)

def comercial(doc):
    h1(doc, 'Condiciones Comerciales y de Pago')
    nota(doc, 'Sección fija – NO modificar.')
    h2(doc, 'Forma de Pago')
    par(doc, 'MERCADO LIBRE MÉXICO: sin anticipo. Ingeniería pagada 60 días tras diseño aceptado. Obra a 60 días con estimaciones (máx. 4). Factoraje Citi Banamex disponible.')
    h2(doc, 'Fondo de Garantía')
    par(doc, 'Retención 10% por estimación. Garantía: 12 meses.')
    h2(doc, 'Seguros y Garantías')
    par(doc, 'Fianza 10% del precio total. Seguro responsabilidad civil mín. USD 1,000,000 por ocurrencia.')

def firma(doc, tipo, site):
    doc.add_paragraph()
    p = doc.add_paragraph()
    r = p.add_run(f'Aceptación de participación en RFP – {tipo} – {site}')
    r.bold = True; r.font.size = Pt(10); r.font.name = 'Arial'
    for l in ['Nombre de Empresa: _________________________',
              'Representante: _________________________',
              'Fecha: _________________________']:
        par(doc, l)
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run('------------- Fin del documento -------------')
    r.bold = True

def margen(doc):
    for s in doc.sections:
        s.top_margin = Cm(2); s.bottom_margin = Cm(2)
        s.left_margin = Cm(2.5); s.right_margin = Cm(2.5)

# ── Generadores de RFP ────────────────────────────────────────
def gen_sorter(d):
    doc = Document(); margen(doc)
    head(doc, 'SORTER & AUTOMATION\nAlimentación Eléctrica',
         d['site'], d['fecha'], d['analista'], d['aprobador'])
    calendario(doc)
    h1(doc, '1. Datos Generales del Site')
    for k, v in [('Site', d['site']), ('Dirección', d['dir']), ('Ciudad/Estado/CP', d['ciudad']),
                 ('Analista', d['analista']), ('Gerente de Proyecto', d['gerente']),
                 ('Tipo operación', d['tipo_op']), ('Tipo de site', d['tipo_site'])]:
        campo(doc, k, v)
    h1(doc, '2. Infraestructura Eléctrica Existente – Levantamiento Obligatorio')
    instr(doc, 'Completar con levantamiento físico ANTES de enviar. Adjuntar fotos y plano DWG.')
    h2(doc, '2.1 Fuente de Alimentación')
    instr(doc, 'Capacidad en KVA reales (nameplate), NO amperaje del ITM.')
    tbl(doc, ['#', 'Nombre/ID', 'Ubicación', 'Tipo', 'Voltaje(V)', 'Espacios', 'KVA equipos'],
        [['1','','','','','',''], ['2','','','','','',''], ['3','','','','','','']])
    h2(doc, '2.2 Circuitos Requeridos')
    instr(doc, 'KVA del equipo: nameplate – NO estimar. Distancia REAL medida en sitio.')
    tbl(doc, ['#', 'Tablero origen', 'Destino', 'KVA(nameplate)', 'Dist.real(m)', 'Calibre'],
        [['1','','','','',''], ['2','','','','',''], ['3','','','','',''],
         ['4','','','','',''], ['5','','','','',''], ['6','','','','',''],
         ['TOTAL','','Suma KVA','','','']])
    nota(doc, 'Cable estándar Meli: Aluminio armado THW-LS/THHW-LS, 90°C, 600V.')
    h2(doc, '2.3 Trayectorias y Canalización')
    instr(doc, 'Una escalerilla disponible puede eliminar hasta el 30% del costo.')
    tbl(doc, ['Trayecto', 'Dist(m)', 'Canalización existente', '¿Espacio?', '%libre', '¿Requiere nueva?'],
        [['','','','','',''], ['','','','','',''], ['','','','','','']])
    h1(doc, '3. Introducción')
    par(doc, f"Mercado Libre está llevando a cabo la {d['tipo_site'] or '___'} de su centro de distribución {d['site']} ubicado en {d['dir'] or '___'}, para lo cual se solicita el DESARROLLO E IMPLEMENTACIÓN DE INGENIERÍA ELÉCTRICA PARA ALIMENTACIÓN ELÉCTRICA SORTER & AUTOMATION DE {d['site']}.")
    h1(doc, '4. Objetivos')
    for b in ['Cálculos de capacidad en memoria de cálculo firmada por DRO.',
              'Turnos nocturnos inicio 5:00AM.',
              'Instalación tablero eléctrico [modelo/marca/amperaje] desde [tablero origen]. Dist:[___m]. Cable aluminio armado THW-LS/THHW-LS.',
              'Alimentación tablero Automation: [___A/___KVA], 480V 3F+N+T, dist:[___m].',
              'Alimentación tablero Sorter: [___A/___KVA], 480V 3F+T, dist:[___m].',
              'Etiquetado, diagrama unifilar y cuadro de cargas.',
              'Estudio de Arc Flash y coordinación de protecciones.',
              'Dictamen UVIE aprobado por Unidad de Verificación acreditada.']:
        bul(doc, b)
    h1(doc, '5. Especificaciones Técnicas Mínimas')
    nota(doc, 'Estándar Meli – no negociable.')
    tbl(doc, ['Componente', 'Especificación Mínima Estándar Meli'],
        [['Cable', 'Aluminio armado THW-LS/THHW-LS, 90°C, 600V. Calibre según cálculo.'],
         ['Interruptores', 'Schneider Electric I-line/PowerPact o equivalente aprobado.'],
         ['Charola', 'Tipo escalera o canal. Ancho según diseño.'],
         ['Tierras', 'Resistencia máxima 5 Ohm.'],
         ['Unifilar', 'AutoCAD firmado por DRO. DWG y PDF.']], '2E75B6')
    h1(doc, '6. Reglas de la Licitación')
    par(doc, 'Propuestas en español. Fecha límite: ___________ a las ___ horas. Ariba y/o correo.')
    for b in ['Mercado Libre se reserva el derecho a declarar el concurso desierto.',
              'Propuestas sin desglose por circuito serán descalificadas.',
              'Al entregar, el proveedor acepta el 100% de los términos.']:
        bul(doc, b)
    seguridad(doc); comercial(doc)
    firma(doc, 'Sorter & Automation', d['site'])
    return doc

def gen_trabajos(d):
    doc = Document(); margen(doc)
    head(doc, 'TRABAJOS ELÉCTRICOS OPERATIVOS', d['site'], d['fecha'], d['analista'], d['aprobador'])
    calendario(doc)
    h1(doc, '1. Datos Generales del Site')
    for k, v in [('Site', d['site']), ('Dirección', d['dir']), ('Ciudad/Estado/CP', d['ciudad']),
                 ('Analista', d['analista']), ('Gerente', d['gerente']), ('Tipo operación', d['tipo_op'])]:
        campo(doc, k, v)
    h1(doc, '2. Infraestructura Eléctrica Existente – Levantamiento Obligatorio')
    instr(doc, 'Completar con levantamiento físico ANTES de enviar.')
    h2(doc, '2.1 Tableros de Distribución')
    instr(doc, 'Capacidad en KVA reales de equipos, NO amperaje del ITM principal.')
    tbl(doc, ['#', 'Nombre/ID', 'Zona', 'Tipo', 'Voltaje(V)', 'Espacios', 'KVA equipos', 'Obs.'],
        [['1','','IB','','','','',''], ['2','','OB','','','','',''],
         ['3','','Gral','','','','',''], ['4','','','','','','','']])
    h2(doc, '2.2 Trayectorias y Canalización')
    instr(doc, 'Una charola disponible puede eliminar hasta el 30% del costo.')
    tbl(doc, ['Trayecto', 'Zona', 'Tipo canalización', '¿Espacio?', '%libre', '¿Nueva?', 'Metros'],
        [['','IB','','','','',''], ['','OB','','','','',''], ['','Gral','','','','','']])
    h1(doc, '3. Tabla Maestra de Circuitos por Zona')
    instr(doc, 'Esta tabla es el CORAZÓN del RFP. KVA del equipo: nameplate – NO estimar.')
    nota(doc, 'El proveedor DEBE presentar desglose con esta misma estructura.')
    hm = ['#', 'Tipo equipo/circuito', 'Cant.', 'Tablero origen', 'KVA/W(nameplate)', 'Dist(m)', 'Canalización', 'Obs.']
    tbl_banner(doc, 'ZONA INBOUND (IB)', '2E75B6')
    tbl(doc, hm, [['1','Transformador [___KVA] marca [___]','','','','','',''],
                  ['2','IDF – contacto NEMA L5-30','','','','','',''],
                  ['3','Tablero LENEL / control acceso','','','','','',''],
                  ['4','Contacto Line-Drive','','','','','',''],
                  ['5','Mesa operativa – contacto duplex','','','','','',''],
                  ['6','Punto hidratación – contacto duplex','','','','','',''],
                  ['SUBTOTAL IB','','','','Suma KVA IB','','','']])
    tbl_banner(doc, 'ZONA OUTBOUND (OB)', '375623')
    tbl(doc, hm, [['1','Transformador [___KVA] marca [___]','','','','','',''],
                  ['2','IDF – contacto NEMA L5-30','','','','','',''],
                  ['3','Tablero LENEL','','','','','',''],
                  ['4','Alimentación línea mecanizada (480V)','','','','','',''],
                  ['5','Contacto duplex exterior','','','','','',''],
                  ['SUBTOTAL OB','','','','Suma KVA OB','','','']])
    tbl_banner(doc, 'ZONA GENERAL / OTROS', '7F3F98')
    tbl(doc, hm, [['1','UPS / Respaldo energía','','','','','',''],
                  ['2','Iluminación emergencia','','','','','',''],
                  ['SUBTOTAL GENERAL','','','','Suma KVA Gral','','','']])
    tbl_banner(doc, 'TOTAL SITE: _______ KVA', '1F4E79')
    doc.add_paragraph()
    h1(doc, '4. Introducción')
    par(doc, f"Mercado Libre está llevando a cabo la {d['tipo_site'] or '___'} de su centro de distribución {d['site']} ubicado en {d['dir'] or '___'}, para lo cual se solicita el DESARROLLO E IMPLEMENTACIÓN DE INGENIERÍA ELÉCTRICA OPERATIVA DE {d['site']}.")
    h1(doc, '5. Especificaciones Técnicas Mínimas')
    nota(doc, 'Estándar Meli – no negociable.')
    tbl(doc, ['Componente', 'Especificación'],
        [['Norma', 'NOM-001-SEDE-2012 vigente.'],
         ['Cable', 'Aluminio armado THW-LS/THHW-LS, 90°C, 600V.'],
         ['Interruptores', 'SQD (Square D/Schneider) o equivalente aprobado.'],
         ['Contactos', 'NEMA L5-30 para IDF. NEMA 5-20 duplex para mesas e hidratación.'],
         ['Tierras', 'Resistencia máxima 5 Ohm.'],
         ['Unifilar', 'AutoCAD firmado por DRO. DWG y PDF.']], '2E75B6')
    h1(doc, '6. Reglas de la Licitación')
    par(doc, 'Propuestas en español. Fecha límite: ___________ a través de Ariba y/o correo.')
    for b in ['Propuestas sin desglose por zona y circuito serán descalificadas.',
              'Al entregar, el proveedor acepta el 100% de los términos.']:
        bul(doc, b)
    seguridad(doc); comercial(doc)
    firma(doc, 'Trabajos Eléctricos Operativos', d['site'])
    return doc

def gen_generadores(d):
    doc = Document(); margen(doc)
    head(doc, 'GENERADOR ELÉCTRICO DE RESPALDO\nSuministro, Instalación y Puesta en Marcha',
         d['site'], d['fecha'], d['analista'], d['aprobador'])
    calendario(doc)
    h1(doc, '1. Datos Generales del Site')
    for k, v in [('Site', d['site']), ('Dirección', d['dir']), ('Ciudad/Estado/CP', d['ciudad']),
                 ('Analista', d['analista']), ('Gerente', d['gerente']),
                 ('# Generadores', d['num_gen']), ('Exterior/Interior', d['ubic_gen'])]:
        campo(doc, k, v)
    h1(doc, '2. Levantamiento Eléctrico Obligatorio')
    instr(doc, 'CRÍTICO: El generador respalda la CARGA REAL por el ATS, NO la capacidad del ITM del tablero general.')
    nota(doc, 'Ejemplo: TG tiene ITM 1,600A (800KVA) pero cargas críticas reales son 105KVA. Generador = 105KVA – NO 800KVA. Esa diferencia puede ser el 80% del costo.')
    h2(doc, '2.1 Tableros Generales a Respaldar')
    num = int(d['num_gen']) if d['num_gen'].isdigit() else 3
    tbl(doc, ['ID', 'Nombre Tablero', 'Voltaje(V)', 'ITM principal(A)–solo ref.',
              'Cargas respaldadas (circuitos críticos)', 'KVA REAL – MEDIR', '¿ATS existente?'],
        [['TG-0'+str(i+1),'','','','','',''] for i in range(num)])
    h2(doc, '2.2 Canalización y Trayectorias')
    instr(doc, 'Una charola disponible puede eliminar hasta el 30% del costo.')
    tbl(doc, ['Trayecto', 'Dist.real(m)', 'Canalización existente', '¿Espacio?', '%libre', '¿Nueva?'],
        [['Generador → ATS','','','','',''],
         ['ATS → Tablero General','','','','',''],
         ['Generador/ATS → SCADA/IDF (señal)','','','','','']])
    h2(doc, '2.3 Área Física Disponible')
    tbl(doc, ['Pregunta', 'Respuesta'],
        [['¿Área en exterior o interior?',''],
         ['¿Parque industrial tiene restricciones de ruido (dB)?',''],
         ['¿Se requiere caseta / recinto acústico?',''],
         ['¿Existe plancha de concreto o se debe fabricar?',''],
         ['¿Existe dique de contención para combustible?',''],
         ['¿Existe acometida 127V para precalentador?',''],
         ['¿Se requiere reja de acero para delimitar el área?','']], '2E75B6')
    h1(doc, '3. Tabla de Generadores y Cargas Respaldadas')
    instr(doc, 'KVA del generador: viene de columna KVA REAL de Sección 2.1.')
    nota(doc, 'ESTÁNDAR INCLUIDO – NO cotizar por separado: ATS integrado + precalentador 127V + caja acústica 3R + tubería combustible + escape con silenciador.')
    filas_gen = [['G-0'+str(i+1),'','','','','480V 3F-N-T 60Hz','','Sí/No','Sí/No','Sí/No','Sí/No','Sí/No',''] for i in range(num)]
    filas_gen.append(['TOTAL','','ΣKVAreal','ΣKVAgen','','','','','','','','',''])
    tbl(doc, ['ID','TG respaldado','KVA reales','KVA generador','KW S/P','Voltaje',
              'Hrs respaldo','Tanque día','Caseta','Base concreto','Reja acero','Señal UTP','Obs.'],
        filas_gen)
    h1(doc, '4. Introducción')
    par(doc, f"Mercado Libre está llevando a cabo la {d['tipo_site'] or '___'} del centro de distribución {d['site']} ubicado en {d['dir'] or '___'}, para lo cual se solicita el SUMINISTRO, INSTALACIÓN Y PUESTA EN MARCHA DE {d['num_gen']} GENERADOR(ES) ELÉCTRICO(S) DE RESPALDO CON ATS INTEGRADO.")
    h1(doc, '5. Alcance del Trabajo')
    nota(doc, 'FIJO: ATS integrado de fábrica + precalentador 127V + caja acústica 3R + tubería combustible + escape con silenciador. NO cotizar por separado.')
    h2(doc, '5.1 Conexiones Eléctricas')
    instr(doc, 'Llenar distancias con datos REALES del levantamiento Sección 2.2.')
    tbl(doc, ['Tramo de conexión', 'Dist.real(m)', 'Cable estándar Meli', 'Calibre(cálculo)', 'Canalización'],
        [['Generador → ATS','[del levantamiento]','Aluminio armado THW-LS','[según cálculo]','[charola/conduit]'],
         ['ATS → Tablero General','[del levantamiento]','Aluminio armado THW-LS','[según cálculo]','[charola/conduit]'],
         ['Tierra física','','Cable desnudo NOM-001','[según cálculo]','directa'],
         ['Señal UTP/fibra → SCADA','[del levantamiento]','UTP cat6/fibra','[tipo señal]','[conduit/charola]']])
    h2(doc, '5.2 Pruebas de Funcionamiento')
    for b in ['Prueba ausencia de fase(s).', 'Prueba bajo/alto voltaje.',
              'Tiempo transferencia carga: máx. 1:30 min.',
              'Prueba capacidad con banco de resistencias.',
              'Pruebas FAT con evidencia documental.']:
        bul(doc, b)
    h1(doc, '6. Entregables Obligatorios')
    for b in ['Ingeniería eléctrica completa (diseño y cálculo).',
              'Estudio de coordinación de protecciones.',
              'Estudio de ruido y cumplimiento NOM-SEMARNAT-085.',
              'Planos As-Built en AutoCAD y PDF firmados por DRO.',
              'Manuales de operación y mantenimiento.',
              'UVIE aprobado por Unidad de Verificación acreditada.',
              'Juego de llaves de generadores y tableros ATS.',
              'Kit de mantenimiento.',
              'Póliza mantenimiento: mín. 2 mantenimientos/año por 1 año.']:
        bul(doc, b)
    h1(doc, '7. Reglas de la Licitación')
    par(doc, 'Propuestas en español. Fecha límite: ___________ a través de Ariba.')
    for b in ['Propuestas sin desglose por unidad serán descalificadas.',
              'Propuestas con ATS cotizado por separado serán devueltas.',
              'Al entregar, el proveedor acepta el 100% de los términos.']:
        bul(doc, b)
    seguridad(doc); comercial(doc)
    firma(doc, 'Generadores de Respaldo', d['site'])
    return doc

def doc_to_bytes(doc):
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.read()

# ── INTERFAZ STREAMLIT ────────────────────────────────────────
SITES = ['MX02','MX05','MX06','MX07','MX08','MX09','MX10','MX11','MX12',
         'RC03','RC02','MXGT01','MXNL01','MXYU01','MXJC01','XEM02/SC01',
         'XEM03','MXJC02','MXNL02']

st.markdown("""
<div class="main-header">
  <h1>⚡ Generador de RFPs – Mercado Libre</h1>
  <p>Completa los datos del site, selecciona los RFPs que necesitas y descarga los documentos listos</p>
</div>
""", unsafe_allow_html=True)

# ── Sección 1: Datos generales ────────────────────────────────
st.markdown('<div class="section-title">📋 Datos Generales del Site</div>', unsafe_allow_html=True)

col1, col2 = st.columns(2)
with col1:
    site      = st.selectbox('Código del Site *', ['Seleccionar...'] + SITES)
    fecha     = st.date_input('Fecha del RFP', value=datetime.today())
    direccion = st.text_input('Dirección completa *', placeholder='Calle, número, colonia')
    ciudad    = st.text_input('Ciudad / Estado / CP *', placeholder='León, Guanajuato, 37680')
    parque    = st.text_input('Parque Industrial', placeholder='PILBA, Finsa...')
with col2:
    analista  = st.text_input('Analista responsable *', placeholder='Nombre completo')
    correo    = st.text_input('Correo del analista', placeholder='analista@mercadolibre.com.mx')
    gerente   = st.text_input('Gerente de Proyecto', placeholder='Nombre completo')
    aprobador = st.text_input('Aprobado por', placeholder='Nombre del aprobador')
    tipo_op   = st.selectbox('Tipo de operación', ['Seleccionar...', 'Fulfillment', 'Cross-dock',
                                                    'Last mile', 'Centro de Distribución', 'Otro'])
    tipo_site = st.selectbox('¿Site nuevo o remodelación?', ['Seleccionar...', 'construcción',
                                                              'habilitación', 'expansión'])

# ── Sección 2: Selección de RFPs ──────────────────────────────
st.markdown('<div class="section-title">⚙️ ¿Qué RFPs necesitas generar?</div>', unsafe_allow_html=True)
st.markdown('<div class="note-box">💡 Puedes seleccionar más de uno. Se generará un archivo independiente por cada tipo.</div>', unsafe_allow_html=True)

col_a, col_b, col_c = st.columns(3)
with col_a:
    rfp_sorter = st.checkbox('🔌 **Sorter & Automation**\nAlimentación eléctrica para sistemas de automatización')
with col_b:
    rfp_trabajos = st.checkbox('🔧 **Trabajos Eléctricos Operativos**\nTransformadores, IDFs, LENEL, mesas, hidratación')
with col_c:
    rfp_generadores = st.checkbox('🏭 **Generadores de Respaldo**\nSuministro, instalación y puesta en marcha con ATS integrado')

# ── Sección 3: Datos adicionales generadores ──────────────────
if rfp_generadores:
    st.markdown('<div class="section-title">🏭 Datos adicionales – Generadores</div>', unsafe_allow_html=True)
    col_g1, col_g2 = st.columns(2)
    with col_g1:
        num_gen = st.selectbox('Número de generadores', ['1','2','3','4','5'], index=2)
    with col_g2:
        ubic_gen = st.selectbox('¿Exterior o interior?', ['Exterior','Interior','Por definir'])
else:
    num_gen = '3'
    ubic_gen = 'Exterior'

# ── Botón de generación ───────────────────────────────────────
st.markdown('---')
generar = st.button('⚡ Generar RFPs')

if generar:
    errores = []
    if site == 'Seleccionar...':       errores.append('Código del Site')
    if not direccion.strip():          errores.append('Dirección')
    if not analista.strip():           errores.append('Analista responsable')
    if not rfp_sorter and not rfp_trabajos and not rfp_generadores:
        errores.append('Selecciona al menos un tipo de RFP')

    if errores:
        st.markdown(f'<div class="warn-box">❌ Campos requeridos: {", ".join(errores)}</div>',
                    unsafe_allow_html=True)
    else:
        d = {
            'site': site, 'fecha': str(fecha), 'dir': direccion.strip(),
            'ciudad': ciudad.strip(), 'parque': parque.strip(),
            'analista': analista.strip(), 'correo': correo.strip(),
            'gerente': gerente.strip(), 'aprobador': aprobador.strip(),
            'tipo_op': tipo_op, 'tipo_site': tipo_site,
            'num_gen': num_gen, 'ubic_gen': ubic_gen,
        }

        generados = []

        if rfp_sorter:
            with st.spinner('Generando RFP Sorter & Automation...'):
                doc = gen_sorter(d)
                nombre = f"RFP_Sorter_Automation_{site}_{str(fecha)}.docx"
                generados.append((nombre, doc_to_bytes(doc), 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'))

        if rfp_trabajos:
            with st.spinner('Generando RFP Trabajos Eléctricos...'):
                doc = gen_trabajos(d)
                nombre = f"RFP_Trabajos_Electricos_{site}_{str(fecha)}.docx"
                generados.append((nombre, doc_to_bytes(doc), 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'))

        if rfp_generadores:
            with st.spinner('Generando RFP Generadores...'):
                doc = gen_generadores(d)
                nombre = f"RFP_Generadores_{site}_{str(fecha)}.docx"
                generados.append((nombre, doc_to_bytes(doc), 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'))

        st.markdown(f'<div class="ok-box">✅ {len(generados)} RFP(s) generado(s) exitosamente. Descarga cada uno abajo:</div>',
                    unsafe_allow_html=True)

        for nombre, data, mime in generados:
            st.download_button(
                label=f'📄 Descargar {nombre}',
                data=data,
                file_name=nombre,
                mime=mime,
                key=nombre
            )

# ── Footer ────────────────────────────────────────────────────
st.markdown('---')
st.markdown('<p style="text-align:center;color:#94A3B8;font-size:12px">Generador de RFPs – Mercado Libre Ingeniería Eléctrica</p>', unsafe_allow_html=True)
