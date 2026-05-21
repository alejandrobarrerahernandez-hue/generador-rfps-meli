import streamlit as st
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import io
from datetime import datetime

st.set_page_config(
    page_title="Generador de RFPs – Mercado Libre",
    page_icon="⚡",
    layout="centered"
)

st.markdown("""
<style>
/* Fondo general */
.stApp { background-color: #F0F4F8; }

/* Contenedor central más ancho */
.block-container {
    max-width: 860px !important;
    padding: 2rem 2rem 4rem !important;
}

/* Header */
.rfp-header {
    background: linear-gradient(135deg, #1F4E79 0%, #2E75B6 100%);
    color: white;
    padding: 28px 32px;
    border-radius: 14px;
    margin-bottom: 28px;
    text-align: center;
    box-shadow: 0 4px 16px rgba(31,78,121,0.18);
}
.rfp-header h1 { margin: 0; font-size: 26px; letter-spacing: -0.5px; }
.rfp-header p  { margin: 8px 0 0; opacity: .85; font-size: 14px; }
.rfp-header .badge {
    display: inline-block;
    background: rgba(255,217,102,0.25);
    border: 1px solid #FFD966;
    color: #FFD966;
    font-size: 11px;
    padding: 3px 10px;
    border-radius: 20px;
    margin-top: 8px;
    letter-spacing: .5px;
}

/* Tarjetas de sección */
.rfp-card {
    background: white;
    border-radius: 12px;
    padding: 22px 24px;
    margin-bottom: 18px;
    box-shadow: 0 2px 8px rgba(0,0,0,0.06);
    border: 1px solid #E2E8F0;
}
.rfp-card h3 {
    color: #1F4E79;
    font-size: 15px;
    font-weight: 700;
    margin: 0 0 16px;
    padding-bottom: 10px;
    border-bottom: 2px solid #EBF3FB;
    display: flex;
    align-items: center;
    gap: 8px;
}

/* Checkboxes de RFP */
.rfp-options {
    display: grid;
    grid-template-columns: 1fr 1fr 1fr;
    gap: 12px;
    margin: 4px 0;
}
.rfp-opt {
    border: 2px solid #E2E8F0;
    border-radius: 10px;
    padding: 14px 16px;
    background: white;
    transition: all .2s;
}
.rfp-opt:hover { border-color: #2E75B6; background: #EBF3FB; }

/* Notas y alertas */
.note  { background:#FFF9E6; border-left:4px solid #FFD966; padding:10px 14px; border-radius:6px; font-size:13px; color:#92400E; margin:12px 0; }
.warn  { background:#FEF2F2; border-left:4px solid #EF4444; padding:10px 14px; border-radius:6px; font-size:13px; color:#991B1B; margin:12px 0; }
.ok    { background:#D1FAE5; border-left:4px solid #10B981; padding:14px 18px; border-radius:8px; font-size:14px; color:#065F46; margin:14px 0; }

/* Inputs */
div[data-testid="stTextInput"] input,
div[data-testid="stSelectbox"] div[data-baseweb="select"] {
    border-radius: 8px !important;
    border-color: #CBD5E1 !important;
    font-size: 14px !important;
}

/* Botón principal */
.stButton > button {
    background: linear-gradient(135deg, #1F4E79, #2E75B6) !important;
    color: white !important;
    border: none !important;
    border-radius: 10px !important;
    padding: 14px 32px !important;
    font-size: 16px !important;
    font-weight: 700 !important;
    width: 100% !important;
    letter-spacing: .3px !important;
    box-shadow: 0 4px 12px rgba(31,78,121,0.25) !important;
    transition: all .2s !important;
}
.stButton > button:hover {
    background: linear-gradient(135deg, #2E75B6, #1F4E79) !important;
    box-shadow: 0 6px 16px rgba(31,78,121,0.35) !important;
    transform: translateY(-1px) !important;
}

/* Botón de descarga */
.stDownloadButton > button {
    background: white !important;
    color: #1F4E79 !important;
    border: 2px solid #2E75B6 !important;
    border-radius: 8px !important;
    font-weight: 600 !important;
    padding: 10px 20px !important;
    width: 100% !important;
    margin-top: 6px !important;
}
.stDownloadButton > button:hover {
    background: #EBF3FB !important;
}

/* Divisor */
hr { border-color: #E2E8F0 !important; margin: 20px 0 !important; }

/* Labels */
label { font-size: 13px !important; font-weight: 600 !important; color: #374151 !important; }

/* Footer */
.rfp-footer { text-align:center; color:#94A3B8; font-size:12px; margin-top:32px; }
</style>
""", unsafe_allow_html=True)

# ── Utilidades DOCX ───────────────────────────────────────────
def set_bg(cell, hx):
    tc = cell._tc; tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'),'clear'); shd.set(qn('w:color'),'auto'); shd.set(qn('w:fill'),hx)
    tcPr.append(shd)

def ctxt(cell, txt, bold=False, col=None, sz=10, al=WD_ALIGN_PARAGRAPH.LEFT):
    cell.text = ''; p = cell.paragraphs[0]; p.alignment = al
    r = p.add_run(txt); r.bold=bold; r.font.size=Pt(sz); r.font.name='Arial'
    if col: r.font.color.rgb = RGBColor.from_string(col)

def h1(doc,t):
    p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(14)
    r=p.add_run(t); r.bold=True; r.font.size=Pt(13); r.font.name='Arial'
    r.font.color.rgb=RGBColor.from_string('1F4E79')

def h2(doc,t):
    p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(8)
    r=p.add_run(t); r.bold=True; r.font.size=Pt(11); r.font.name='Arial'
    r.font.color.rgb=RGBColor.from_string('2E75B6')

def par(doc,t,bd=False):
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.JUSTIFY
    r=p.add_run(t); r.bold=bd; r.font.size=Pt(10); r.font.name='Arial'

def bul(doc,t):
    p=doc.add_paragraph(style='List Bullet')
    r=p.add_run(t); r.font.size=Pt(10); r.font.name='Arial'

def instr(doc,t):
    p=doc.add_paragraph()
    r=p.add_run('⚑ INSTRUCCIÓN: '+t); r.bold=True; r.font.size=Pt(9); r.font.name='Arial'
    r.font.color.rgb=RGBColor.from_string('C00000')

def nota(doc,t):
    p=doc.add_paragraph()
    r=p.add_run('✔ NOTA: '+t); r.italic=True; r.font.size=Pt(9); r.font.name='Arial'
    r.font.color.rgb=RGBColor.from_string('375623')

def campo(doc,lab,val):
    p=doc.add_paragraph()
    r1=p.add_run(lab+': '); r1.bold=True; r1.font.size=Pt(10); r1.font.name='Arial'
    r2=p.add_run(val if val else '___'); r2.font.size=Pt(10); r2.font.name='Arial'

def tbl(doc,hdrs,rows,ch='1F4E79',ct='FFFFFF'):
    t=doc.add_table(rows=1+len(rows),cols=len(hdrs)); t.style='Table Grid'
    for j,h in enumerate(hdrs):
        c=t.cell(0,j); set_bg(c,ch); ctxt(c,h,True,ct,9,WD_ALIGN_PARAGRAPH.CENTER)
    for i,row in enumerate(rows):
        f='EBF3FB' if i%2==0 else 'FFFFFF'
        for j,v in enumerate(row): c=t.cell(i+1,j); set_bg(c,f); ctxt(c,str(v),sz=9)
    doc.add_paragraph()

def banner(doc,txt,color):
    t=doc.add_table(rows=1,cols=1); t.style='Table Grid'
    set_bg(t.cell(0,0),color); ctxt(t.cell(0,0),txt,True,'FFFFFF',10,WD_ALIGN_PARAGRAPH.CENTER)

def head(doc,tit,site,fech,anal,apro):
    t=doc.add_table(rows=2,cols=4); t.style='Table Grid'
    c0=t.cell(0,0); c0.merge(t.cell(1,0)); set_bg(c0,'1F4E79')
    ctxt(c0,'RFP – '+tit+'\n'+site,True,'FFFFFF',11,WD_ALIGN_PARAGRAPH.CENTER)
    for j,(lb,rv) in enumerate([['Revisión:','A'],['Fecha:',fech or '___'],['Analista:',anal or '___'],['Aprobado:',apro or '___']]):
        col=j+1
        if col<4:
            set_bg(t.cell(0,col),'2E75B6'); ctxt(t.cell(0,col),lb,True,'FFFFFF',9,WD_ALIGN_PARAGRAPH.CENTER)
            ctxt(t.cell(1,col),rv,sz=9,al=WD_ALIGN_PARAGRAPH.CENTER)
    doc.add_paragraph()

def cal(doc):
    h1(doc,'Calendario de Fechas')
    tbl(doc,['Hito','Fecha'],[['Entrega de RFP','_____'],['Sesión P/R','_____'],['Recorrido en campo','_____'],
        ['Envío máx. dudas','_____'],['Entrega propuestas','_____'],['Asignación ganador','_____'],
        ['Elaboración PO','_____'],['Inicio trabajos','_____'],['Terminación trabajos','_____'],['Entrega UVIE','_____']])

def seg(doc):
    h1(doc,'Requisitos de Seguridad'); nota(doc,'Sección fija – NO modificar.')
    for r in ['Registro patronal.','Listado personal con contactos emergencia.','Identificación oficial.',
              'Pago SUA mensual.','Constancia DC-3.','Análisis de riesgos.',
              'Acreditación supervisor seguridad para trabajos de alto riesgo.',
              'Aptitud médica máx.72hrs.','Antidoping máx.72hrs (5 elementos).',
              'Curso inducción Meli.','EPP básico: zapatos dieléctricos, chaleco naranja, casco, guantes, lentes.',
              'Certronic al día.']: bul(doc,r)

def com(doc):
    h1(doc,'Condiciones Comerciales y de Pago'); nota(doc,'Sección fija – NO modificar.')
    h2(doc,'Forma de Pago')
    par(doc,'MERCADO LIBRE MÉXICO: sin anticipo. Ingeniería pagada 60 días tras diseño aceptado. Obra a 60 días con estimaciones (máx.4). Factoraje Citi Banamex disponible.')
    h2(doc,'Fondo de Garantía'); par(doc,'Retención 10% por estimación. Garantía: 12 meses.')
    h2(doc,'Seguros y Garantías'); par(doc,'Fianza 10% del precio total. Seguro RC mín. USD 1,000,000 por ocurrencia.')

def firma(doc,tipo,site):
    doc.add_paragraph(); p=doc.add_paragraph()
    r=p.add_run(f'Aceptación – RFP {tipo} – {site}'); r.bold=True; r.font.size=Pt(10); r.font.name='Arial'
    for l in ['Nombre de Empresa: _________________________','Representante: _________________________','Fecha: _________________________']: par(doc,l)
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    p.add_run('------------- Fin del documento -------------').bold=True

def marg(doc):
    for s in doc.sections:
        s.top_margin=Cm(2); s.bottom_margin=Cm(2); s.left_margin=Cm(2.5); s.right_margin=Cm(2.5)

def gen_sorter(d):
    doc=Document(); marg(doc)
    head(doc,'SORTER & AUTOMATION\nAlimentación Eléctrica',d['site'],d['fecha'],d['analista'],d['aprobador'])
    cal(doc)
    h1(doc,'1. Datos Generales')
    for k,v in [('Site',d['site']),('Dirección',d['dir']),('Ciudad/Estado/CP',d['ciudad']),('Analista',d['analista']),('Gerente',d['gerente']),('Tipo op.',d['tipo_op']),('Tipo site',d['tipo_site'])]: campo(doc,k,v)
    h1(doc,'2. Infraestructura Eléctrica Existente – Levantamiento Obligatorio')
    instr(doc,'Completar con levantamiento físico ANTES de enviar. Adjuntar fotos y plano DWG.')
    h2(doc,'2.1 Fuente de Alimentación'); instr(doc,'Capacidad en KVA reales (nameplate), NO amperaje del ITM.')
    tbl(doc,['#','Nombre/ID','Ubicación','Tipo','Voltaje(V)','Espacios','KVA equipos'],[['1','','','','','',''],['2','','','','','',''],['3','','','','','','']])
    h2(doc,'2.2 Circuitos Requeridos'); instr(doc,'KVA del equipo: nameplate – NO estimar. Distancia REAL medida en sitio.')
    tbl(doc,['#','Tablero origen','Destino','KVA(nameplate)','Dist.real(m)','Calibre'],[['1','','','','',''],['2','','','','',''],['3','','','','',''],['4','','','','',''],['5','','','','',''],['6','','','','',''],['TOTAL','','Suma KVA','','','']])
    nota(doc,'Cable estándar Meli: Aluminio armado THW-LS/THHW-LS, 90°C, 600V.')
    h2(doc,'2.3 Trayectorias'); instr(doc,'Una escalerilla disponible puede eliminar hasta el 30% del costo.')
    tbl(doc,['Trayecto','Dist(m)','Canalización existente','¿Espacio?','%libre','¿Nueva?'],[['','','','','',''],['','','','','',''],['','','','','','']])
    h1(doc,'3. Introducción')
    par(doc,f"Mercado Libre está llevando a cabo la {d['tipo_site'] or '___'} de su centro de distribución {d['site']} ubicado en {d['dir'] or '___'}, para lo cual se solicita el DESARROLLO E IMPLEMENTACIÓN DE INGENIERÍA ELÉCTRICA PARA ALIMENTACIÓN ELÉCTRICA SORTER & AUTOMATION DE {d['site']}.")
    h1(doc,'4. Objetivos')
    for b in ['Cálculos de capacidad en memoria de cálculo firmada por DRO.','Turnos nocturnos inicio 5:00AM.','Instalación tablero [modelo/marca/amperaje] desde [tablero origen]. Dist:[___m]. Cable aluminio armado THW-LS/THHW-LS.','Alimentación tablero Automation: [___A/___KVA], 480V 3F+N+T, dist:[___m].','Alimentación tablero Sorter: [___A/___KVA], 480V 3F+T, dist:[___m].','Etiquetado, diagrama unifilar y cuadro de cargas.','Estudio Arc Flash y coordinación de protecciones.','Dictamen UVIE aprobado.']: bul(doc,b)
    h1(doc,'5. Especificaciones Técnicas Mínimas'); nota(doc,'Estándar Meli – no negociable.')
    tbl(doc,['Componente','Especificación Mínima'],[['Cable','Aluminio armado THW-LS/THHW-LS, 90°C, 600V.'],['Interruptores','Schneider I-line/PowerPact o equivalente.'],['Charola','Escalera o canal, ancho según diseño.'],['Tierras','Resistencia máx. 5 Ohm.'],['Unifilar','AutoCAD firmado por DRO.']],'2E75B6')
    h1(doc,'6. Reglas de la Licitación')
    par(doc,'Propuestas en español. Fecha límite: ___________ a las ___ horas.')
    for b in ['Mercado Libre se reserva el derecho a declarar el concurso desierto.','Propuestas sin desglose por circuito serán descalificadas.','Al entregar, el proveedor acepta el 100% de los términos.']: bul(doc,b)
    seg(doc); com(doc); firma(doc,'Sorter & Automation',d['site'])
    return doc

def gen_trabajos(d):
    doc=Document(); marg(doc)
    head(doc,'TRABAJOS ELÉCTRICOS OPERATIVOS',d['site'],d['fecha'],d['analista'],d['aprobador'])
    cal(doc)
    h1(doc,'1. Datos Generales')
    for k,v in [('Site',d['site']),('Dirección',d['dir']),('Ciudad/Estado/CP',d['ciudad']),('Analista',d['analista']),('Gerente',d['gerente']),('Tipo op.',d['tipo_op'])]: campo(doc,k,v)
    h1(doc,'2. Infraestructura Eléctrica Existente – Levantamiento Obligatorio')
    instr(doc,'Completar con levantamiento físico ANTES de enviar.')
    h2(doc,'2.1 Tableros Disponibles'); instr(doc,'Capacidad en KVA reales, NO amperaje del ITM principal.')
    tbl(doc,['#','Nombre/ID','Zona','Tipo','Voltaje(V)','Espacios','KVA equipos','Obs.'],[['1','','IB','','','','',''],['2','','OB','','','','',''],['3','','Gral','','','','',''],['4','','','','','','','']])
    h2(doc,'2.2 Trayectorias'); instr(doc,'Una charola disponible puede eliminar hasta el 30% del costo.')
    tbl(doc,['Trayecto','Zona','Tipo canalización','¿Espacio?','%libre','¿Nueva?','Metros'],[['','IB','','','','',''],['','OB','','','','',''],['','Gral','','','','','']])
    h1(doc,'3. Tabla Maestra de Circuitos por Zona')
    instr(doc,'Esta tabla es el CORAZÓN del RFP. KVA del equipo: nameplate – NO estimar.')
    nota(doc,'El proveedor DEBE presentar desglose usando esta misma estructura.')
    hm=['#','Tipo equipo/circuito','Cant.','Tablero origen','KVA/W(nameplate)','Dist(m)','Canalización','Obs.']
    banner(doc,'ZONA INBOUND (IB)','2E75B6')
    tbl(doc,hm,[['1','Transformador [___KVA] marca [___]','','','','','',''],['2','IDF – contacto NEMA L5-30','','','','','',''],['3','Tablero LENEL / control acceso','','','','','',''],['4','Contacto Line-Drive','','','','','',''],['5','Mesa operativa – contacto duplex','','','','','',''],['6','Punto hidratación – contacto duplex','','','','','',''],['SUBTOTAL IB','','','','Suma KVA IB','','','']])
    banner(doc,'ZONA OUTBOUND (OB)','375623')
    tbl(doc,hm,[['1','Transformador [___KVA] marca [___]','','','','','',''],['2','IDF – contacto NEMA L5-30','','','','','',''],['3','Tablero LENEL','','','','','',''],['4','Alimentación línea mecanizada (480V)','','','','','',''],['5','Contacto duplex exterior','','','','','',''],['SUBTOTAL OB','','','','Suma KVA OB','','','']])
    banner(doc,'ZONA GENERAL / OTROS','7F3F98')
    tbl(doc,hm,[['1','UPS / Respaldo energía','','','','','',''],['2','Iluminación emergencia','','','','','',''],['SUBTOTAL GENERAL','','','','Suma KVA Gral','','','']])
    banner(doc,'TOTAL SITE: _______ KVA','1F4E79'); doc.add_paragraph()
    h1(doc,'4. Introducción')
    par(doc,f"Mercado Libre está llevando a cabo la {d['tipo_site'] or '___'} de su centro de distribución {d['site']} ubicado en {d['dir'] or '___'}, para lo cual se solicita el DESARROLLO E IMPLEMENTACIÓN DE INGENIERÍA ELÉCTRICA OPERATIVA DE {d['site']}.")
    h1(doc,'5. Especificaciones Técnicas Mínimas'); nota(doc,'Estándar Meli – no negociable.')
    tbl(doc,['Componente','Especificación'],[['Norma','NOM-001-SEDE-2012 vigente.'],['Cable','Aluminio armado THW-LS/THHW-LS, 90°C, 600V.'],['Interruptores','SQD o equivalente aprobado.'],['Contactos','NEMA L5-30 para IDF. NEMA 5-20 duplex para mesas.'],['Tierras','Resistencia máx. 5 Ohm.'],['Unifilar','AutoCAD firmado por DRO.']],'2E75B6')
    h1(doc,'6. Reglas de la Licitación')
    par(doc,'Propuestas en español. Fecha límite: ___________ a través de Ariba y/o correo.')
    for b in ['Propuestas sin desglose por zona y circuito serán descalificadas.','Al entregar, el proveedor acepta el 100% de los términos.']: bul(doc,b)
    seg(doc); com(doc); firma(doc,'Trabajos Eléctricos Operativos',d['site'])
    return doc

def gen_generadores(d):
    doc=Document(); marg(doc)
    head(doc,'GENERADOR ELÉCTRICO DE RESPALDO\nSuministro, Instalación y Puesta en Marcha',d['site'],d['fecha'],d['analista'],d['aprobador'])
    cal(doc)
    h1(doc,'1. Datos Generales')
    num=int(d['num_gen']) if d['num_gen'].isdigit() else 3
    for k,v in [('Site',d['site']),('Dirección',d['dir']),('Ciudad/Estado/CP',d['ciudad']),('Analista',d['analista']),('Gerente',d['gerente']),('# Generadores',d['num_gen']),('Exterior/Interior',d['ubic_gen'])]: campo(doc,k,v)
    h1(doc,'2. Levantamiento Eléctrico Obligatorio')
    instr(doc,'CRÍTICO: El generador respalda la CARGA REAL por el ATS, NO la capacidad del ITM del tablero.')
    nota(doc,'Ejemplo: TG tiene ITM 1,600A (800KVA) pero cargas críticas = 105KVA. Generador = 105KVA – NO 800KVA.')
    h2(doc,'2.1 Tableros Generales a Respaldar')
    tbl(doc,['ID','Nombre Tablero','Voltaje(V)','ITM principal(A)–solo ref.','Cargas respaldadas','KVA REAL – MEDIR','¿ATS existente?'],[['TG-0'+str(i+1),'','','','','',''] for i in range(num)])
    h2(doc,'2.2 Canalización y Trayectorias'); instr(doc,'Una charola disponible puede eliminar hasta el 30% del costo.')
    tbl(doc,['Trayecto','Dist.real(m)','Canalización existente','¿Espacio?','%libre','¿Nueva?'],[['Generador → ATS','','','','',''],['ATS → Tablero General','','','','',''],['Generador/ATS → SCADA/IDF','','','','','']])
    h2(doc,'2.3 Área Física')
    tbl(doc,['Pregunta','Respuesta'],[['¿Exterior o interior?',''],['¿Restricciones ruido (dB)?',''],['¿Se requiere caseta?',''],['¿Existe plancha de concreto?',''],['¿Existe dique contención?',''],['¿Acometida 127V precalentador?',''],['¿Se requiere reja acero?','']],'2E75B6')
    h1(doc,'3. Tabla de Generadores y Cargas Respaldadas')
    instr(doc,'KVA del generador: viene de columna KVA REAL de Sección 2.1.')
    nota(doc,'ESTÁNDAR INCLUIDO – NO cotizar por separado: ATS + precalentador 127V + caja acústica 3R + tubería combustible + escape con silenciador.')
    filas=[['G-0'+str(i+1),'','','','','480V 3F-N-T 60Hz','','Sí/No','Sí/No','Sí/No','Sí/No','Sí/No',''] for i in range(num)]
    filas.append(['TOTAL','','ΣKVAreal','ΣKVAgen','','','','','','','','',''])
    tbl(doc,['ID','TG respaldado','KVA reales','KVA generador','KW S/P','Voltaje','Hrs respaldo','Tanque día','Caseta','Base concreto','Reja acero','Señal UTP','Obs.'],filas)
    h1(doc,'4. Introducción')
    par(doc,f"Mercado Libre está llevando a cabo la {d['tipo_site'] or '___'} del centro de distribución {d['site']} ubicado en {d['dir'] or '___'}, para lo cual se solicita el SUMINISTRO, INSTALACIÓN Y PUESTA EN MARCHA DE {d['num_gen']} GENERADOR(ES) ELÉCTRICO(S) DE RESPALDO CON ATS INTEGRADO.")
    h1(doc,'5. Alcance del Trabajo')
    nota(doc,'FIJO: ATS integrado + precalentador 127V + caja acústica 3R + tubería combustible + escape con silenciador. NO cotizar por separado.')
    h2(doc,'5.1 Conexiones Eléctricas'); instr(doc,'Llenar distancias con datos REALES del levantamiento Sección 2.2.')
    tbl(doc,['Tramo','Dist.real(m)','Cable estándar Meli','Calibre(cálculo)','Canalización'],[['Generador → ATS','[levantamiento]','Aluminio armado THW-LS','[cálculo]','[charola/conduit]'],['ATS → Tablero General','[levantamiento]','Aluminio armado THW-LS','[cálculo]','[charola/conduit]'],['Tierra física','','Cable desnudo NOM-001','[cálculo]','directa'],['Señal UTP/fibra → SCADA','[levantamiento]','UTP cat6/fibra','[tipo señal]','[conduit]']])
    h1(doc,'6. Entregables Obligatorios')
    for b in ['Ingeniería eléctrica completa.','Coordinación de protecciones.','Estudio ruido NOM-SEMARNAT-085.','Planos As-Built AutoCAD firmados DRO.','Manuales operación y mantenimiento.','UVIE aprobado.','Llaves generadores y tableros ATS.','Kit de mantenimiento.','Póliza: mín. 2 mantenimientos/año por 1 año.']: bul(doc,b)
    h1(doc,'7. Reglas de la Licitación')
    par(doc,'Propuestas en español. Fecha límite: ___________ a través de Ariba.')
    for b in ['Propuestas sin desglose por unidad serán descalificadas.','ATS cotizado por separado = propuesta devuelta.','Al entregar, el proveedor acepta el 100% de los términos.']: bul(doc,b)
    seg(doc); com(doc); firma(doc,'Generadores de Respaldo',d['site'])
    return doc

def to_bytes(doc):
    buf=io.BytesIO(); doc.save(buf); buf.seek(0); return buf.read()

# ═══════════════════════════════════════════════════
SITES=['MX02','MX05','MX06','MX07','MX08','MX09','MX10','MX11','MX12',
       'RC03','RC02','MXGT01','MXNL01','MXYU01','MXJC01','XEM02/SC01','XEM03','MXJC02','MXNL02']

# ── HEADER ────────────────────────────────────────
st.markdown("""
<div class="rfp-header">
  <h1>⚡ Generador de RFPs</h1>
  <p>Mercado Libre · Ingeniería Eléctrica</p>
  <div class="badge">HERRAMIENTA INTERNA · ANALISTAS DE PLANTA</div>
</div>
""", unsafe_allow_html=True)

# ── SECCIÓN 1: Datos del Site ─────────────────────
st.markdown('<div class="rfp-card"><h3>📋 Datos Generales del Site</h3>', unsafe_allow_html=True)

c1, c2 = st.columns(2)
with c1:
    site      = st.selectbox('Código del Site *', ['Seleccionar...'] + SITES)
    fecha     = st.date_input('Fecha del RFP', value=datetime.today())
    direccion = st.text_input('Dirección completa *', placeholder='Calle, número, colonia')
    ciudad    = st.text_input('Ciudad / Estado / CP', placeholder='León, Guanajuato, 37680')
    parque    = st.text_input('Parque Industrial', placeholder='PILBA, Finsa...')
with c2:
    analista  = st.text_input('Analista responsable *', placeholder='Nombre completo')
    correo    = st.text_input('Correo del analista', placeholder='analista@mercadolibre.com.mx')
    gerente   = st.text_input('Gerente de Proyecto', placeholder='Nombre completo')
    aprobador = st.text_input('Aprobado por', placeholder='Nombre del aprobador')
    tipo_op   = st.selectbox('Tipo de operación', ['Seleccionar...','Fulfillment','Cross-dock','Last mile','Centro de Distribución','Otro'])
    tipo_site = st.selectbox('Tipo de site', ['Seleccionar...','construcción','habilitación','expansión'])

st.markdown('</div>', unsafe_allow_html=True)

# ── SECCIÓN 2: Selección de RFPs ─────────────────
st.markdown('<div class="rfp-card"><h3>⚙️ ¿Qué RFPs necesitas generar?</h3>', unsafe_allow_html=True)
st.markdown('<div class="note">💡 Puedes seleccionar más de uno — se genera un archivo independiente por cada tipo.</div>', unsafe_allow_html=True)

ca, cb, cc = st.columns(3)
with ca:
    rfp_s = st.checkbox('🔌 **Sorter & Automation**', help='Alimentación eléctrica para sistemas de automatización y sorter')
with cb:
    rfp_t = st.checkbox('🔧 **Trabajos Eléctricos**', help='Transformadores, IDFs, LENEL, mesas, hidratación por zona IB/OB')
with cc:
    rfp_g = st.checkbox('🏭 **Generadores de Respaldo**', help='Suministro, instalación y puesta en marcha con ATS integrado')

st.markdown('</div>', unsafe_allow_html=True)

# ── SECCIÓN 3: Datos generadores (condicional) ────
if rfp_g:
    st.markdown('<div class="rfp-card"><h3>🏭 Datos adicionales – Generadores</h3>', unsafe_allow_html=True)
    cg1, cg2 = st.columns(2)
    with cg1:
        num_gen  = st.selectbox('Número de generadores', ['1','2','3','4','5'], index=2)
    with cg2:
        ubic_gen = st.selectbox('¿Exterior o interior?', ['Exterior','Interior','Por definir'])
    st.markdown('</div>', unsafe_allow_html=True)
else:
    num_gen = '3'; ubic_gen = 'Exterior'

# ── BOTÓN ─────────────────────────────────────────
st.markdown('<br>', unsafe_allow_html=True)
generar = st.button('⚡ Generar RFPs')

if generar:
    err = []
    if site == 'Seleccionar...':                    err.append('Código del Site')
    if not direccion.strip():                       err.append('Dirección')
    if not analista.strip():                        err.append('Analista responsable')
    if not rfp_s and not rfp_t and not rfp_g:       err.append('Selecciona al menos un tipo de RFP')

    if err:
        st.markdown(f'<div class="warn">❌ Campos requeridos: {", ".join(err)}</div>', unsafe_allow_html=True)
    else:
        d = {'site':site, 'fecha':str(fecha), 'dir':direccion.strip(), 'ciudad':ciudad.strip(),
             'parque':parque.strip(), 'analista':analista.strip(), 'correo':correo.strip(),
             'gerente':gerente.strip(), 'aprobador':aprobador.strip(),
             'tipo_op':tipo_op, 'tipo_site':tipo_site, 'num_gen':num_gen, 'ubic_gen':ubic_gen}
        gens = []
        if rfp_s:
            with st.spinner('Generando Sorter & Automation...'): doc = gen_sorter(d)
            gens.append((f"RFP_Sorter_{site}_{str(fecha)}.docx", to_bytes(doc)))
        if rfp_t:
            with st.spinner('Generando Trabajos Eléctricos...'): doc = gen_trabajos(d)
            gens.append((f"RFP_Trabajos_{site}_{str(fecha)}.docx", to_bytes(doc)))
        if rfp_g:
            with st.spinner('Generando Generadores...'): doc = gen_generadores(d)
            gens.append((f"RFP_Generadores_{site}_{str(fecha)}.docx", to_bytes(doc)))

        st.markdown(f'<div class="ok">✅ {len(gens)} RFP(s) generado(s) correctamente. Descarga cada uno abajo:</div>',
                    unsafe_allow_html=True)
        for nombre, data in gens:
            st.download_button(
                label=f'📄 Descargar {nombre}',
                data=data,
                file_name=nombre,
                mime='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
                key=nombre
            )

st.markdown('<div class="rfp-footer">Generador de RFPs · Mercado Libre Ingeniería Eléctrica · Uso interno</div>', unsafe_allow_html=True)
