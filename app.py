import streamlit as st
import pandas as pd
from datetime import datetime
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
import io

st.set_page_config(page_title="Generador de Hojas de Resguardo - DDUyMA", page_icon="📝", layout="wide")

# Base de datos de personal precargada
PERSONAL_DB = [
    {"nombre": "SANCHEZ PREVE ROSENDO", "cargo": "DIRECTOR DE DESARROLLO URBANO Y MEDIO AMBIENTE", "depto": "OFICINA DE LA DIRECCION DE DESARROLLO URBANO Y MEDIO AMBIENTE"},
    {"nombre": "ARGUELLES CASTRO VERONICA BERENICE", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "OFICINA DE LA DIRECCION DE DESARROLLO URBANO Y MEDIO AMBIENTE"},
    {"nombre": "MAY MASS REYNA ANTONIA", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "OFICINA DE LA DIRECCION DE DESARROLLO URBANO Y MEDIO AMBIENTE"},
    {"nombre": "PAREDES MISS RUBEN HILARIO", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "OFICINA DE LA DIRECCION DE DESARROLLO URBANO Y MEDIO AMBIENTE"},
    {"nombre": "R DE LA GALA CHABLE JORGE MARTIN", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "OFICINA DE LA DIRECCION DE DESARROLLO URBANO Y MEDIO AMBIENTE"},
    {"nombre": "BROWN OCAÑA CITLALLI ESTEFANIA", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO ADMINISTRATIVO"},
    {"nombre": "CRUZ PAT LIAN VADHIR", "cargo": "ANALISTA ADMINISTRATIVO", "depto": "DEPARTAMENTO ADMINISTRATIVO"},
    {"nombre": "ALONZO HERRERA FRANCISCO JAVIER", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO ADMINISTRATIVO"},
    {"nombre": "EUAN CHABLE MARCO ANTONIO", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO ADMINISTRATIVO"},
    {"nombre": "NAVARRO PACHECO LEIDY CONSUELO", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO ADMINISTRATIVO"},
    {"nombre": "CETINA ARGUELLES RENAN DE ATOCHA", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO JURIDICO"},
    {"nombre": "BRITO AKE GABRIELA BEATRIZ", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO JURIDICO"},
    {"nombre": "VALLE QUEVEDO KARINA DEL CARMEN", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO JURIDICO"},
    {"nombre": "QUEN UC ZOILA REINA DE LOS ANGELES", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO JURIDICO"},
    {"nombre": "PEREZ ANGULO SAMANTHA FERNANDA", "cargo": "SUBDIRECTORA TECNICA", "depto": "SUBDIRECCION TECNICA DE DESARROLLO URBANO Y MEDIO AMBIENTE"},
    {"nombre": "SEGOVIA KOYOC IRMA GUADALUPE", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "SUBDIRECCION TECNICA DE DESARROLLO URBANO Y MEDIO AMBIENTE"},
    {"nombre": "REJON CETINA JESSICA", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "SUBDIRECCION TECNICA DE DESARROLLO URBANO Y MEDIO AMBIENTE"},
    {"nombre": "HERNANDEZ FERNANDEZ SUSUKI ENID", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE INSPECCION"},
    {"nombre": "CANUL MISS BRENDA ELENA", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE INSPECCION"},
    {"nombre": "CHAN MIAN JUAN NOEL", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE INSPECCION"},
    {"nombre": "DZUL QUE ROMAN JESUS", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE INSPECCION"},
    {"nombre": "CAHUICH MANRRERO LUIS ALBERTO", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE INSPECCION"},
    {"nombre": "SARAVIA PACHECO AXEL ALONSO", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE INSPECCION"},
    {"nombre": "CONTRERAS SALAZAR FRANCISCO XAVIER", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE INSPECCION"},
    {"nombre": "COBOS ZAPATA DELTA PATRICIA", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE INSPECCION"},
    {"nombre": "CAHUICH CHE DIANA BEATRIZ", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO OPERATIVO"},
    {"nombre": "BURAD SANCHEZ KARIME DEL CARMEN", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE VIABILIDAD Y CULTURA AMBIENTAL"},
    {"nombre": "FUENTES RIVERO VICTORIA GUADALUPE", "cargo": "SUBDIRECTORA", "depto": "SUBDIRECCION DE DESARROLLO URBANO"},
    {"nombre": "TE MORENO MARTINA DEL CARMEN", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "SUBDIRECCION DE DESARROLLO URBANO"},
    {"nombre": "ABREU ARTEAGA PAULA ESTELA", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE NOMENCLATURA Y SEÑALIZACION"},
    {"nombre": "BOLIVAR RODRIGUEZ DANIEL ENRIQUE", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE NOMENCLATURA Y SEÑALIZACION"},
    {"nombre": "ESPINOSA UC JUAN GABRIEL", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE NOMENCLATURA Y SEÑALIZACION"},
    {"nombre": "HERRERA CHI AGUSTIN HIGINIO", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE NOMENCLATURA Y SEÑALIZACION"},
    {"nombre": "CAMARA LARA JOSE ADRIAN", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE NOMENCLATURA Y SEÑALIZACION"},
    {"nombre": "UC MAY JOSE MARTIN", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE NOMENCLATURA Y SEÑALIZACION"},
    {"nombre": "AGUILAR BALAM ADRIANA MARGARITA", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE NOMENCLATURA Y SEÑALIZACION"},
    {"nombre": "CUANDON ALONZO ZOILA FARIDE", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE NOMENCLATURA Y SEÑALIZACION"},
    {"nombre": "ZETINA BARRIENTOS JORGE PABLO", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE URBANISMO"},
    {"nombre": "PECH MUT FRANCISCO ALBERTO", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE URBANISMO"},
    {"nombre": "SULU CABALLERO PEDRO DAVID", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE URBANISMO"},
    {"nombre": "PEREZ MACIAS HECTOR LEONEL", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE URBANISMO"},
    {"nombre": "ZAZUETA HERNANDEZ MASILEMA DEL ROCIO", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE URBANISMO"},
    {"nombre": "UICAB CORTEZ SALVADOR", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE URBANISMO"},
    {"nombre": "GALLARDO PINO ALEJANDRA", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE URBANISMO"},
    {"nombre": "MAY ACOSTA GREGORIO ALAN", "cargo": "COORDINADOR", "depto": "COORDINACION DE IMAGEN URBANA Y LICENCIAS"},
    {"nombre": "CHAVEZ GARDUZA TATIANA ISABEL", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "COORDINACION DE IMAGEN URBANA Y LICENCIAS"},
    {"nombre": "CU TUZ CARLOS GUADALUPE", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE MOVILIDAD URBANA Y ZONA HISTORICA"},
    {"nombre": "ALCOCER PAVON FARID ADAN", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE MOVILIDAD URBANA Y ZONA HISTORICA"},
    {"nombre": "PACHECO MARTINEZ HELDER DE JESUS", "cargo": "COORDINADOR", "depto": "COORDINACION DE INSPECCION URBANA"},
    {"nombre": "FLORES VERGAR MARIO EDIBERTO", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE INSPECCION URBANA Y NOTIFICACION"},
    {"nombre": "PEREZ MAZIN CARLOS EDUARDO", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE INSPECCION URBANA Y NOTIFICACION"},
    {"nombre": "ARROYO AVILEZ IRAID EDEY", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE INSPECCION URBANA Y NOTIFICACION"},
    {"nombre": "COB CHAVEZ NARCISO DEL JESUS", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE INSPECCION URBANA Y NOTIFICACION"},
    {"nombre": "ORTEGA VILLACIS LUIS ALBERTO", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE INSPECCION URBANA Y NOTIFICACION"},
    {"nombre": "MEDINA PEREZ SANDRA BEATRIZ", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE INSPECCION URBANA Y NOTIFICACION"},
    {"nombre": "RIVERO TUN GLORIA GEOVANA", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE INSPECCION URBANA Y NOTIFICACION"},
    {"nombre": "DE LA CRUZ PEREZ WILLIAN ARLEY", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE INSPECCION URBANA Y NOTIFICACION"},
    {"nombre": "GONZALEZ MARIN ANA ALEXANDRA", "cargo": "SUBDIRECTORA", "depto": "SUBDIRECCION DE MEDIO AMBIENTE"},
    {"nombre": "HAU LEON OMAR IVAN", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "SUBDIRECCION DE MEDIO AMBIENTE"},
    {"nombre": "RODRIGUEZ MADRIGAL JOSUE", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "SUBDIRECCION DE MEDIO AMBIENTE"},
    {"nombre": "GONZALEZ CASTILLO ANGEL SANTIAGO", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "SUBDIRECCION DE MEDIO AMBIENTE"},
    {"nombre": "SALAZAR BADILLO JESUS ESTEBAN", "cargo": "COORDINADOR", "depto": "COORDINACION DE GESTION Y CONTROL OPERATIVO AMBIENTAL"},
    {"nombre": "ESCALANTE NOH EMIGDIO ELIAS", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "COORDINACION DE GESTION Y CONTROL OPERATIVO AMBIENTAL"},
    {"nombre": "CABALLERO LOPEZ JOSE JUAN", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "COORDINACION DE GESTION Y CONTROL OPERATIVO AMBIENTAL"},
    {"nombre": "QUEVEDO CONTRERAS JOSE LUIS", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "COORDINACION DE GESTION Y CONTROL OPERATIVO AMBIENTAL"},
    {"nombre": "BARRIENTOS JIMENEZ JORGE LUIS", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "COORDINACION DE GESTION Y CONTROL OPERATIVO AMBIENTAL"},
    {"nombre": "MEDINA QUIJANO CARLOS ENRIQUE", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "COORDINACION DE GESTION Y CONTROL OPERATIVO AMBIENTAL"},
    {"nombre": "RAMIREZ KU MARTIN FEDERICO", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "COORDINACION DE GESTION Y CONTROL OPERATIVO AMBIENTAL"},
    {"nombre": "VAZQUEZ ESTRELLA JUAN ESTEBAN", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "COORDINACION DE GESTION Y CONTROL OPERATIVO AMBIENTAL"},
    {"nombre": "CAMARA MARTINEZ JORGE MELIK", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "COORDINACION DE GESTION Y CONTROL OPERATIVO AMBIENTAL"},
    {"nombre": "MANZANILLA GONZALEZ ROBERTO FRANCISCO", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE BIENESTAR ANIMAL"},
    {"nombre": "OROPEZA CHAVEZ OMAR", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE BIENESTAR ANIMAL"},
    {"nombre": "DEL ANGEL TAFOYA FAUSTO ROLANDO", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE BIENESTAR ANIMAL"},
    {"nombre": "CORDOVA GARCIA FLORISEL", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE BIENESTAR ANIMAL"},
    {"nombre": "KANTUN CHABLE ERNESTO WILIAN", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE BIENESTAR ANIMAL"},
    {"nombre": "SAGUNDO GONZALEZ VALDEMAR", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE BIENESTAR ANIMAL"},
    {"nombre": "CALDERON COLLI FERNANDO MARTIN", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE BIENESTAR ANIMAL"},
    {"nombre": "PEREZ GOMEZ MANUEL ALEJANDRO", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE BIENESTAR ANIMAL"},
    {"nombre": "BUSTAMANTE CU MIGUEL ANTONIO", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE BIENESTAR ANIMAL"},
    {"nombre": "HERRERA RIVERO MIGUEL ANGEL", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE BIENESTAR ANIMAL"},
    {"nombre": "MARTINEZ CELIS EDITH CONCEPCION", "cargo": "SERVIDOR(A) PÚBLICO(A)", "depto": "DEPARTAMENTO DE BIENESTAR ANIMAL"}
]

st.title("📄 Generador de Hojas de Resguardo Patrimonial")
st.write("Dirección de Desarrollo Urbano y Medio Ambiente — H. Ayuntamiento de Campeche")

# 1. Datos Generales
st.subheader("1. Datos del Servidor Público y Emisión")
c1, c2, c3 = st.columns(3)

nombres_lista = [p["nombre"] for p in PERSONAL_DB]

with c1:
    nombre_sel = st.selectbox("Seleccionar Servidor Público:", nombres_lista)
    persona_info = next((p for p in PERSONAL_DB if p["nombre"] == nombre_sel), {})

with c2:
    num_empleado = st.text_input("Número de Empleado:", value="S/N")
    cargo_input = st.text_input("Cargo del Servidor Público:", value=persona_info.get("cargo", "SERVIDOR(A) PÚBLICO(A)"))

with c3:
    hoy = datetime.now()
    meses = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"]
    dia_str = st.text_input("Día de Emisión:", value=str(hoy.day))
    mes_str = st.selectbox("Mes de Emisión:", meses, index=hoy.month - 1)

st.info(f"📍 **Adscripción:** {persona_info.get('depto', 'DIRECCIÓN DE DESARROLLO URBANO Y MEDIO AMBIENTE')}")

# 2. Captura / Carga de Bienes
st.markdown("---")
st.subheader("2. Bienes a Resguardar")

opcion_bienes = st.radio("¿Cómo deseas ingresar los bienes?", ["Subir Reporte Excel / CSV", "Capturar Manualmente"], horizontal=True)

df_bienes = pd.DataFrame()

if opcion_bienes == "Subir Reporte Excel / CSV":
    archivo = st.file_uploader("Sube el archivo de inventario del servidor público", type=["xlsx", "xls", "csv"])
    if archivo:
        df_bienes = pd.read_csv(archivo) if archivo.name.endswith(".csv") else pd.read_excel(archivo)
        st.write("Vista previa de bienes cargados:")
        st.dataframe(df_bienes, use_container_width=True)
else:
    # Tabla interactiva editable
    df_init = pd.DataFrame([
        {"Tipo de bien": "COMPUTADORA DE ESCRITORIO", "Marca y modelo": "HP PRODESK 400", "Número de serie": "MXL123456", "Número de inventario": "DDU-001-2026", "Accesorios / Observaciones": "INCLUYE TECLADO Y MOUSE"}
    ])
    df_bienes = st.data_editor(df_init, num_rows="dynamic", use_container_width=True)

# 3. Generación del Documento
st.markdown("---")
if st.button("🚀 Generar Hoja de Resguardo", type="primary"):
    if df_bienes.empty:
        st.error("Por favor agrega al menos un bien para generar el resguardo.")
    else:
        # Texto generado para copiar y pegar
        texto_resguardo = f"""En la ciudad de San Francisco de Campeche, Campeche, a {dia_str} de {mes_str} de 2026. Por medio del presente, se hace constar que el(la) C. {nombre_sel}, con número de empleado: {num_empleado}, en su carácter de servidor público adscrito a la Dirección de Desarrollo Urbano y Medio Ambiente, recibe para el desempeño de sus funciones el siguiente bien:

Descripción del bien:
"""
        # Mapeo de columnas dinámico
        bienes_lista = []
        for i, row in df_bienes.iterrows():
            item_num = i + 1
            tipo = row.get("Tipo de bien", row.get("Descripción del Bien", row.get("DESCRIPCION", "")))
            marca = row.get("Marca y modelo", row.get("MARCA", ""))
            serie = row.get("Número de serie", row.get("SERIE", ""))
            inv = row.get("Número de inventario", row.get("sub_clave", row.get("INVENTARIO", "")))
            obs = row.get("Accesorios / Observaciones", row.get("OBSERVACIONES", ""))
            
            bienes_lista.append({
                "no": item_num,
                "tipo": str(tipo),
                "marca": str(marca),
                "serie": str(serie),
                "inv": str(inv),
                "obs": str(obs)
            })
            
            texto_resguardo += f"\n{item_num}. Tipo: {tipo} | Marca/Mod: {marca} | Serie: {serie} | Inv: {inv} | Obs: {obs}"

        texto_declaraciones = """

DECLARACIONES Y RESPONSABILIDADES
El servidor público manifiesta:
Que recibe el bien descrito en condiciones de funcionamiento adecuadas, obligándose a su uso exclusivo para el desempeño de sus funciones.
Que es responsable del cuidado, resguardo y conservación del equipo, comprometiéndose a evitar su uso indebido, daño, pérdida o sustracción.
Que toda la información, archivos, bases de datos, documentos, programas y cualquier otro contenido generado, almacenado o procesado en el equipo con motivo de sus funciones:
Es propiedad de la institución, y forma parte de los asuntos oficiales, aun cuando haya sido elaborada por el propio servidor público
Que se abstendrá de:
Eliminar, alterar, ocultar o destruir información institucional sin autorización expresa.
Sustraer o copiar información para fines personales o ajenos a la institución.
Que, en caso de:
Cambio de adscripción, y/o, Separación del cargo, y/o, Sustitución del equipo, se obliga a entregar el equipo junto con toda la información contenida en el mismo, en condiciones íntegras, completas y accesibles.
Que cualquier incumplimiento a lo anterior podrá dar lugar a las responsabilidades administrativas, civiles o legales que correspondan.

ENTREGA Y RECEPCIÓN
Con la firma del presente, el servidor público acepta las condiciones establishedas y asume la responsabilidad del bien y de la información institucional contenida en el mismo.

RECIBE: C. """ + nombre_sel + " (" + cargo_input + @")
ENTREGA: LIC. ROSENDO SANCHEZ PREVE (DIRECTOR DE DESARROLLO URBANO Y MEDIO AMBIENTE)
Vo. Bo.: LIC. ROSENDO SANCHEZ PREVE (DIRECTOR DE DESARROLLO URBANO Y MEDIO AMBIENTE)

Nota: El presente documento no otorga derecho de propiedad sobre el bien ni sobre la información contenida en el mismo, los cuales pertenecen a la institución.
"""
        texto_completo_final = texto_resguardo + texto_declaraciones

        # Crear documento Word (.docx) formateado
        doc = Document()
        
        # Párrafo Inicial
        p_intro = doc.add_paragraph()
        p_intro.paragraph_format.space_after = Pt(12)
        p_intro.paragraph_format.line_spacing = 1.15
        p_intro.add_run(f"En la ciudad de San Francisco de Campeche, Campeche, a {dia_str} de {mes_str} de 2026. Por medio del presente, se hace constar que el(la) C. ").font.name = 'Arial'
        r_nom = p_intro.add_run(f"{nombre_sel}")
        r_nom.bold = True
        r_nom.font.name = 'Arial'
        p_intro.add_run(f", con número de empleado: ").font.name = 'Arial'
        r_emp = p_intro.add_run(f"{num_empleado}")
        r_emp.bold = True
        r_emp.font.name = 'Arial'
        p_intro.add_run(f", en su carácter de servidor público adscrito a la Dirección de Desarrollo Urbano y Medio Ambiente, recibe para el desempeño de sus funciones el siguiente bien:\n\nDescripción del bien:").font.name = 'Arial'

        # Tabla de Bienes
        table = doc.add_table(rows=1, cols=6)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        hdr_cells = table.rows[0].cells
        headers = ['No.', 'Tipo de bien', 'Marca y modelo', 'Número de serie', 'Número de inventario', 'Accesorios / Observaciones']
        
        for idx, text in enumerate(headers):
            hdr_cells[idx].text = text
            shading_elm = parse_xml(r'<w:shd {} w:fill="1F4E79"/>'.format(nsdecls('w')))
            hdr_cells[idx]._tc.get_or_add_tcPr().append(shading_elm)
            for p in hdr_cells[idx].paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for run in p.runs:
                    run.font.bold = True
                    run.font.color.rgb = RGBColor(255, 255, 255)
                    run.font.name = 'Arial'
                    run.font.size = Pt(9)

        for item in bienes_lista:
            row_cells = table.add_row().cells
            row_cells[0].text = str(item["no"])
            row_cells[1].text = item["tipo"]
            row_cells[2].text = item["marca"]
            row_cells[3].text = item["serie"]
            row_cells[4].text = item["inv"]
            row_cells[5].text = item["obs"]
            for c_idx, cell in enumerate(row_cells):
                for p in cell.paragraphs:
                    p.paragraph_format.space_after = Pt(2)
                    p.paragraph_format.space_before = Pt(2)
                    if c_idx == 0:
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    for run in p.runs:
                        run.font.name = 'Arial'
                        run.font.size = Pt(8.5)

        # Declaraciones
        p_dec = doc.add_paragraph()
        p_dec.paragraph_format.space_before = Pt(14)
        p_dec.paragraph_format.space_after = Pt(6)
        r_dec_title = p_dec.add_run("DECLARACIONES Y RESPONSABILIDADES\nEl servidor público manifiesta:")
        r_dec_title.bold = True
        r_dec_title.font.name = 'Arial'

        dec_textos = [
            "Que recibe el bien descrito en condiciones de funcionamiento adecuadas, obligándose a su uso exclusivo para el desempeño de sus funciones.",
            "Que es responsable del cuidado, resguardo y conservación del equipo, comprometiéndose a evitar su uso indebido, daño, pérdida o sustracción.",
            "Que toda la información, archivos, bases de datos, documentos, programas y cualquier otro contenido generado, almacenado o procesado en el equipo con motivo de sus funciones:\nEs propiedad de la institución, y forma parte de los asuntos oficiales, aun cuando haya sido elaborada por el propio servidor público.",
            "Que se abstendrá de:\n• Eliminar, alterar, ocultar o destruir información institucional sin autorización expresa.\n• Sustraer o copiar información para fines personales o ajenos a la institución.",
            "Que, en caso de:\n• Cambio de adscripción, y/o, Separación del cargo, y/o, Sustitución del equipo, se obliga a entregar el equipo junto con toda la información contenida en el mismo, en condiciones íntegras, completas y accesibles.",
            "Que cualquier incumplimiento a lo anterior podrá dar lugar a las responsabilidades administrativas, civiles o legales que correspondan."
        ]

        for d in dec_textos:
            p_item = doc.add_paragraph()
            p_item.paragraph_format.space_after = Pt(3)
            p_item.paragraph_format.left_indent = Inches(0.2)
            r = p_item.add_run(f"• {d}")
            r.font.name = 'Arial'
            r.font.size = Pt(8.5)

        p_ent = doc.add_paragraph()
        p_ent.paragraph_format.space_before = Pt(10)
        p_ent.paragraph_format.space_after = Pt(20)
        r_ent = p_ent.add_run("ENTREGA Y RECEPCIÓN\nCon la firma del presente, el servidor público acepta las condiciones establecidas y asume la responsabilidad del bien y de la información institucional contenida en el mismo.")
        r_ent.bold = True
        r_ent.font.name = 'Arial'
        r_ent.font.size = Pt(9)

        # Tabla de Firmas
        table_signatures = doc.add_table(rows=2, cols=2)
        table_signatures.alignment = WD_TABLE_ALIGNMENT.CENTER
        
        # Fila 1: RECIBE y ENTREGA
        cell_rec = table_signatures.rows[0].cells[0]
        cell_ent = table_signatures.rows[0].cells[1]
        
        p_rec = cell_rec.paragraphs[0]
        p_rec.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_rec.add_run(f"RECIBE\n\n\n\n_____________________________\nNombre: {nombre_sel}\nCargo: {cargo_input}\nFirma").font.name = 'Arial'

        p_ent_f = cell_ent.paragraphs[0]
        p_ent_f.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_ent_f.add_run("ENTREGA\n\n\n\n_____________________________\nNombre: LIC. ROSENDO SANCHEZ PREVE\nCargo: DIRECTOR DE DESARROLLO URBANO Y MEDIO AMBIENTE\nFirma").font.name = 'Arial'

        # Vo. Bo.
        p_vobo = doc.add_paragraph()
        p_vobo.paragraph_format.space_before = Pt(20)
        p_vobo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_vobo.add_run("Vo. Bo. (Titular del área)\n\n\n_____________________________\nLIC. ROSENDO SANCHEZ PREVE\nDIRECTOR DE DESARROLLO URBANO Y MEDIO AMBIENTE").font.name = 'Arial'

        # Nota final
        p_nota = doc.add_paragraph()
        p_nota.paragraph_format.space_before = Pt(15)
        r_nota = p_nota.add_run("Nota: El presente documento no otorga derecho de propiedad sobre el bien ni sobre la información contenida en el mismo, los cuales pertenecen a la institución.")
        r_nota.font.italic = True
        r_nota.font.size = Pt(8)
        r_nota.font.name = 'Arial'

        # Guardar en memoria
        doc_io = io.BytesIO()
        doc.save(doc_io)
        doc_io.seek(0)

        st.success("¡Hoja de Resguardo generada con éxito!")

        tab_doc, tab_txt = st.tabs(["📄 Descargar Documento Word (.docx)", "📋 Copiar Texto"])

        with tab_doc:
            st.download_button(
                label="📥 Descargar Hoja de Resguardo en Word (.docx)",
                data=doc_io,
                file_name=f"Resguardo_{nombre_sel.replace(' ', '_')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                type="primary"
            )

        with tab_txt:
            st.text_area("Texto formateado listo para copiar:", value=texto_completo_final, height=400)
