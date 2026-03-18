import pandas as pd
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_ORIENT
import os
import io
import zipfile
import streamlit as st
from datetime import datetime

# --- CONFIGURACIÓN Y DICCIONARIO ---
CLASIFICACION_INTERNA = {
    'Ayuntamiento': 'Destacadas', 'Congreso': 'Destacadas', 'Delegación': 'Destacadas',
    'IEEH': 'Destacadas', 'Independiente': 'Destacadas', 'MC': 'Destacadas',
    'Morena': 'Destacadas', 'Otros': 'Destacadas', 'PAN': 'Destacadas',
    'Panalh': 'Destacadas', 'PRD': 'Destacadas', 'Presidencia': 'Destacadas',
    'Pri': 'Destacadas', 'PT': 'Destacadas', 'PVEM': 'Destacadas',
    'Bienestar': 'Gobierno del estado', 'CGCG': 'Gobierno del estado',
    'Contraloría': 'Gobierno del estado', 'Cultura': 'Gobierno del estado',
    'Despacho': 'Gobierno del estado', 'DIFH': 'Gobierno del estado',
    'Finanzas': 'Gobierno del estado', 'Gabinete de Seguridad': 'Gobierno del estado',
    'Gobernador': 'Gobierno del estado', 'Gobierno': 'Gobierno del estado',
    'Hacienda': 'Gobierno del estado', 'Oficialía Mayor': 'Gobierno del estado',
    'Oficialía_Mayor': 'Gobierno del estado', 'PGJEH': 'Gobierno del estado',
    'Planeación': 'Gobierno del estado', 'Saderh': 'Gobierno del estado',
    'Sedagroh': 'Gobierno del estado', 'Sedeco': 'Gobierno del estado',
    'Sedeso': 'Gobierno del estado', 'Segobh': 'Gobierno del estado',
    'Semarnath': 'Gobierno del estado', 'Semot': 'Gobierno del estado',
    'SEPH': 'Gobierno del estado', 'SIPDUS': 'Gobierno del estado',
    'Sopot': 'Gobierno del estado', 'SSH': 'Gobierno del estado',
    'SSPH': 'Gobierno del estado', 'Turismo': 'Gobierno del estado',
    'Upe': 'Gobierno del estado', 'STPSH': 'Gobierno del estado'
}

COL_MEDIO, COL_AUTOR, COL_PROGRAMA = "Radiodifusora", "Autor", "Programa"
COL_FECHA, COL_TITULO, COL_DEP = "Fecha", "Titular", "Dependencia"
COL_ORG, COL_TEMA, COL_MUN, COL_EST = "Organismo", "Tema", "Municipio", "Estatus"

# --- INTERFAZ STREAMLIT ---
st.set_page_config(page_title="Monitoreo de Medios - Hidalgo", layout="wide")
st.title("📊 Generador Automático de Resúmenes")
st.markdown("Sube tu archivo CSV para generar los reportes en formato Word.")

archivo_subido = st.file_uploader("Selecciona el archivo de noticias (CSV)", type=["csv"])

if archivo_subido:
    try:
        df = pd.read_csv(archivo_subido, sep=None, engine='python', encoding='utf-8-sig', on_bad_lines='skip')
        df = df.dropna(how='all')
        df.columns = [str(c).strip().capitalize() for c in df.columns]
        df[COL_FECHA] = pd.to_datetime(df[COL_FECHA], dayfirst=True, errors="coerce")

        # Buffer para el archivo ZIP
        zip_buffer = io.BytesIO()

        with zipfile.ZipFile(zip_buffer, "w") as zf:
            for medio, grupo in df.groupby(COL_MEDIO):
                if pd.isna(medio) or str(medio).strip() == "": continue
                
                doc = Document()
                section = doc.sections[0]
                section.orientation = WD_ORIENT.LANDSCAPE
                section.page_width, section.page_height = section.page_height, section.page_width
                section.top_margin = section.bottom_margin = section.left_margin = section.right_margin = Cm(1.27)

                table = doc.add_table(rows=2, cols=1)
                table.style = 'Table Grid'

                # Encabezado
                val_prog = str(grupo.iloc[0].get(COL_PROGRAMA, "S/P")).upper()
                p_header = table.cell(0, 0).paragraphs[0]
                run_h = p_header.add_run(val_prog)
                run_h.bold = True; run_h.font.name = 'Arial'; run_h.font.size = Pt(12)
                p_header.alignment = WD_ALIGN_PARAGRAPH.CENTER

                # Cuerpo
                val_autor = str(grupo.iloc[0].get(COL_AUTOR, "S/A"))
                f_dt = grupo.iloc[0][COL_FECHA]
                f_str = f_dt.strftime("%d/%m/%Y") if pd.notnull(f_dt) else ""
                cell_body = table.cell(1, 0)
                p_intro = cell_body.paragraphs[0]
                p_intro.add_run(f"{val_prog} - {val_autor} {f_str}: Impactos:").font.size = Pt(10)

                impactos_gob, impactos_dest, negativas = [], [], []
                contador = 1

                for _, row in grupo.iterrows():
                    def clean(val): return str(val).strip() if pd.notnull(val) and str(val).lower() != 'nan' else ""
                    dep = clean(row.get(COL_DEP))
                    partes = [p for p in [dep, clean(row.get(COL_ORG)), clean(row.get(COL_TEMA)), clean(row.get(COL_MUN))] if p]
                    encabezado = f"{contador}. {' - '.join(partes)} - "
                    tit = clean(row.get(COL_TITULO))
                    est = clean(row.get(COL_EST)).lower()

                    tipo = CLASIFICACION_INTERNA.get(dep, "Gobierno del estado")
                    if "negativa" in est: negativas.append((encabezado, tit))
                    elif tipo == "Destacadas": impactos_dest.append((encabezado, tit))
                    else: impactos_gob.append((encabezado, tit))
                    contador += 1

                def escribir_bloque(lista, titulo=None):
                    if not lista: return
                    if titulo:
                        r = cell_body.add_paragraph().add_run(titulo)
                        r.bold = True; r.font.size = Pt(10)
                    for enc, t in lista:
                        p = cell_body.add_paragraph()
                        p.paragraph_format.space_after = Pt(0)
                        r_e = p.add_run(enc); r_e.bold = True; r_e.font.size = Pt(10)
                        r_t = p.add_run(t); r_t.font.size = Pt(10)

                escribir_bloque(impactos_gob)
                if impactos_dest: cell_body.add_paragraph(); escribir_bloque(impactos_dest, "Destacadas:")
                if negativas: cell_body.add_paragraph(); escribir_bloque(negativas, "Negativas:")

                # Guardar el doc en el ZIP
                doc_io = io.BytesIO()
                doc.save(doc_io)
                f_sufijo = f_dt.strftime("%d%m%y") if pd.notnull(f_dt) else "000000"
                medio_nombre = "".join([c for c in str(medio) if c.isalnum() or c==' ']).strip()
                zf.writestr(f"Resumen_{medio_nombre}_{f_sufijo}.docx", doc_io.getvalue())

        st.success(f"✅ ¡Proceso completado con éxito!")
        st.download_button(
            label="⬇️ Descargar todos los archivos (.zip)",
            data=zip_buffer.getvalue(),
            file_name=f"Resumenes_{datetime.now().strftime('%Y%m%d_%H%M')}.zip",
            mime="application/zip"
        )

    except Exception as e:
        st.error(f"Error al procesar el archivo: {e}")