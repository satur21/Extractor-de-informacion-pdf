# app.py — Extractor PDF → Excel (multi-bloque / multi-columna) con Provincia/Comunidad
# Versión robusta: siempre renderiza UI y muestra errores dentro de la página.

import os, io, re, textwrap, traceback, shutil
from typing import List, Dict, Tuple, Optional

import streamlit as st
import pandas as pd

# -------- UI básica siempre visible --------
st.set_page_config(page_title="Extractor PDF → Excel", page_icon="📄", layout="wide")
st.title("📄 Extractor de información desde PDFs → Excel")
st.caption("Automático • Multi-columna • Detección de Provincia y Comunidad")

# -------- Comprobaciones de entorno (se muestran en pantalla) --------
def check_bin(name: str) -> bool:
    return shutil.which(name) is not None

def env_health() -> Dict[str, str]:
    info = {}
    try:
        import pdfplumber
        info["pdfplumber"] = pdfplumber.__version__
    except Exception as e:
        info["pdfplumber"] = f"❌ {e}"

    try:
        import pdf2image
        info["pdf2image"] = pdf2image.__version__
    except Exception as e:
        info["pdf2image"] = f"❌ {e}"

    try:
        import pytesseract
        info["pytesseract"] = pytesseract.get_tesseract_version().__str__()
    except Exception as e:
        info["pytesseract"] = f"❌ {e}"

    info["bin:tesseract"] = "✅" if check_bin("tesseract") else "❌ no encontrado"
    info["bin:pdftoppm"]  = "✅" if check_bin("pdftoppm") else "❌ no encontrado (poppler-utils)"

    return info

with st.expander("🧪 Comprobación de entorno (útil si algo no carga)"):
    env = env_health()
    cols = st.columns(5)
    keys = list(env.keys())
    for i,k in enumerate(keys):
        cols[i % 5].markdown(f"**{k}**: {env[k]}")

# ------------- Sidebar: controles -------------
with st.sidebar:
    st.header("Ajustes")
    files = st.file_uploader("Sube uno o varios PDFs", type=["pdf"], accept_multiple_files=True)
    auto_ocr = st.checkbox("Usar OCR si no hay texto digital", value=True)
    ocr_lang = st.text_input("Idioma OCR (Tesseract)", value="spa")
    run = st.button("▶️ Procesar")
    st.markdown("---")
    st.markdown("**Consejos si ves pantalla negra:**")
    st.markdown("- Revisa arriba el panel *Comprobación de entorno*.")
    st.markdown("- Verifica `packages.txt` ➜ `poppler-utils`, `tesseract-ocr`, `tesseract-ocr-spa`.")
    st.markdown("- Verifica `requirements.txt` ➜ incluye `streamlit`, `pdfplumber`, `pdf2image`, `pytesseract`, `pandas`…")

# =======================
#  LÓGICA DE EXTRACCIÓN
# =======================
# (importamos aquí para poder capturar y mostrar errores en la UI)
try:
    import pdfplumber
    from pdf2image import convert_from_bytes
    import pytesseract
except Exception as e:
    st.error("No se pudieron cargar las dependencias. Revisa `requirements.txt` y `packages.txt`.")
    st.exception(e)
    st.stop()

EMAIL_RE = re.compile(r'\b[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}\b')
CP_RE    = re.compile(r'\b([0-5]\d{4})\b')

cp_prefix_to_province = {
  '01':'Álava','02':'Albacete','03':'Alicante','04':'Almería','05':'Ávila','06':'Badajoz','07':'Illes Balears',
  '08':'Barcelona','09':'Burgos','10':'Cáceres','11':'Cádiz','12':'Castellón','13':'Ciudad Real','14':'Córdoba',
  '15':'A Coruña','16':'Cuenca','17':'Girona','18':'Granada','19':'Guadalajara','20':'Gipuzkoa','21':'Huelva',
  '22':'Huesca','23':'Jaén','24':'León','25':'Lleida','26':'La Rioja','27':'Lugo','28':'Madrid','29':'Málaga',
  '30':'Murcia','31':'Navarra','32':'Ourense','33':'Asturias','34':'Palencia','35':'Las Palmas','36':'Pontevedra',
  '37':'Salamanca','38':'Santa Cruz de Tenerife','39':'Cantabria','40':'Segovia','41':'Sevilla','42':'Soria',
  '43':'Tarragona','44':'Teruel','45':'Toledo','46':'Valencia','47':'Valladolid','48':'Bizkaia','49':'Zamora',
  '50':'Zaragoza','51':'Ceuta','52':'Melilla'
}
province_to_ccaa = {
  'Almería':'Andalucía','Cádiz':'Andalucía','Córdoba':'Andalucía','Granada':'Andalucía','Huelva':'Andalucía',
  'Jaén':'Andalucía','Málaga':'Andalucía','Sevilla':'Andalucía',
  'Huesca':'Aragón','Teruel':'Aragón','Zaragoza':'Aragón',
  'Asturias':'Principado de Asturias',
  'Illes Balears':'Illes Balears',
  'Las Palmas':'Canarias','Santa Cruz de Tenerife':'Canarias',
  'Cantabria':'Cantabria',
  'Ávila':'Castilla y León','Burgos':'Castilla y León','León':'Castilla y León','Palencia':'Castilla y León',
  'Salamanca':'Castilla y León','Segovia':'Castilla y León','Soria':'Castilla y León','Valladolid':'Castilla y León',
  'Zamora':'Castilla y León',
  'Albacete':'Castilla-La Mancha','Ciudad Real':'Castilla-La Mancha','Cuenca':'Castilla-La Mancha',
  'Guadalajara':'Castilla-La Mancha','Toledo':'Castilla-La Mancha',
  'Barcelona':'Cataluña','Girona':'Cataluña','Lleida':'Cataluña','Tarragona':'Cataluña',
  'Alicante':'Comunitat Valenciana','Castellón':'Comunitat Valenciana','Valencia':'Comunitat Valenciana',
  'Badajoz':'Extremadura','Cáceres':'Extremadura',
  'A Coruña':'Galicia','Lugo':'Galicia','Ourense':'Galicia','Pontevedra':'Galicia',
  'La Rioja':'La Rioja',
  'Madrid':'Comunidad de Madrid',
  'Murcia':'Región de Murcia',
  'Navarra':'Comunidad Foral de Navarra',
  'Álava':'País Vasco','Gipuzkoa':'País Vasco','Bizkaia':'País Vasco',
  'Ceuta':'Ceuta','Melilla':'Melilla'
}
province_variants = {
    'Álava': ['Álava','Alava','Araba'],
    'Albacete': ['Albacete'],
    'Alicante': ['Alicante','Alacant'],
    'Almería': ['Almería','Almeria'],
    'Ávila': ['Ávila','Avila'],
    'Badajoz': ['Badajoz'],
    'Illes Balears': ['Illes Balears','Baleares','Islas Baleares','Mallorca','Menorca','Eivissa','Ibiza','Formentera'],
    'Barcelona': ['Barcelona','Barna'],
    'Burgos': ['Burgos'],
    'Cáceres': ['Cáceres','Caceres'],
    'Cádiz': ['Cádiz','Cadiz'],
    'Castellón': ['Castellón','Castello','Castelló'],
    'Ciudad Real': ['Ciudad Real'],
    'Córdoba': ['Córdoba','Cordoba'],
    'A Coruña': ['A Coruña','Coruña','La Coruña'],
    'Cuenca': ['Cuenca'],
    'Girona': ['Girona','Gerona'],
    'Granada': ['Granada'],
    'Guadalajara': ['Guadalajara'],
    'Gipuzkoa': ['Gipuzkoa','Guipúzcoa','Guipuzcoa'],
    'Huelva': ['Huelva'],
    'Huesca': ['Huesca'],
    'Jaén': ['Jaén','Jaen'],
    'León': ['León','Leon'],
    'Lleida': ['Lleida','Lérida','Lerida'],
    'La Rioja': ['La Rioja','Rioja'],
    'Lugo': ['Lugo'],
    'Madrid': ['Madrid'],
    'Málaga': ['Málaga','Malaga'],
    'Murcia': ['Murcia'],
    'Navarra': ['Navarra','Nafarroa'],
    'Ourense': ['Ourense','Orense'],
    'Asturias': ['Asturias'],
    'Palencia': ['Palencia'],
    'Las Palmas': ['Las Palmas','Las Palmas de Gran Canaria','Gran Canaria'],
    'Pontevedra': ['Pontevedra'],
    'Salamanca': ['Salamanca'],
    'Santa Cruz de Tenerife': ['Santa Cruz de Tenerife','Tenerife','La Palma','La Gomera','El Hierro'],
    'Cantabria': ['Cantabria'],
    'Segovia': ['Segovia'],
    'Sevilla': ['Sevilla'],
    'Soria': ['Soria'],
    'Tarragona': ['Tarragona'],
    'Teruel': ['Teruel'],
    'Toledo': ['Toledo'],
    'Valencia': ['Valencia','València'],
    'Valladolid': ['Valladolid'],
    'Bizkaia': ['Bizkaia','Vizcaya'],
    'Zamora': ['Zamora'],
    'Zaragoza': ['Zaragoza'],
    'Ceuta': ['Ceuta'],
    'Melilla': ['Melilla']
}

def clean_whitespace(s: str) -> str:
    s = s.replace('\u200b','').replace('\ufeff','')
    s = re.sub(r'[ \t]+', ' ', s)
    s = re.sub(r'\s+\n', '\n', s)
    s = re.sub(r'\n{3,}', '\n\n', s)
    return s.strip()

def is_allcaps_title(line: str) -> bool:
    raw = line.strip()
    if len(raw) < 8:
        return False
    if raw.upper() in {'RUSTICOS','RÚSTICOS','RUSTICOS.'}:
        return False
    allowed = re.sub(r"[^A-ZÁÉÍÓÚÜÑ0-9&.,'’\-()/ ]", "", raw)
    if allowed != raw:
        return False
    letters = re.findall(r'[A-Za-zÁÉÍÓÚÜÑ]', raw)
    if not letters:
        return False
    upper_ratio = sum(1 for c in letters if c == c.upper())/len(letters)
    return upper_ratio > 0.85

def likely_block_title(lines: List[str], idx: int) -> bool:
    if not is_allcaps_title(lines[idx]):
        return False
    window = ' '.join(lines[idx+1: idx+5]).lower()
    return any(k in window for k in ('federado', 'inaugurado', 'dirección', 'direccion'))

def split_blocks_by_titles(page_text: str) -> List[str]:
    lines = [ln.rstrip() for ln in page_text.splitlines() if ln.strip()]
    starts = [i for i in range(len(lines)) if likely_block_title(lines, i)]
    blocks = []
    if not starts:
        chunks = clean_whitespace(page_text).split('\n\n')
        for ch in chunks:
            c = ch.strip()
            if len(c) > 25 and (re.search(r'(Federado|Inaugurado|Direcci[oó]n)\s*[: ]', c, re.I)):
                blocks.append(c)
        return blocks or ([clean_whitespace(page_text)] if page_text.strip() else [])
    starts.append(len(lines))
    for a,b in zip(starts[:-1], starts[1:]):
        blk = '\n'.join(lines[a:b]).strip()
        if len(blk) > 25:
            blocks.append(blk)
    return blocks

def extract_first_match(patterns: List[re.Pattern], text: str, group=1) -> str:
    for pat in patterns:
        m = pat.search(text)
        if m:
            try:
                return m.group(group).strip()
            except IndexError:
                return ''
    return ''

def normalize_phone(raw: str) -> str:
    if not raw: return ''
    parts = re.split(r'[;,/]| y ', raw)
    parts = [p.strip() for p in parts if p.strip()]
    def clean(p):
        p = re.sub(r'[^\d+]', '', p)
        if p.startswith('0034'):
            p = '+' + p[2:]
        return p
    cleaned = [clean(p) for p in parts]
    cleaned = [c for c in cleaned if c]
    return ' / '.join(dict.fromkeys(cleaned))

def get_name_from_block(block: str) -> str:
    return block.strip().splitlines()[0].strip().upper()

PAT_FED = [
    re.compile(r'Federado(?:\s+en)?\s*[: ]\s*([0-9]{4})', re.I),
    re.compile(r'Inaugurado(?:\s+en)?\s*[: ]\s*([0-9]{4})', re.I),
    re.compile(r'Fundado(?:\s+en)?\s*[: ]\s*([0-9]{4})', re.I),
]
PAT_DIR = [ re.compile(r'Direcci[oó]n\s*:\s*(.+)', re.I) ]
PAT_TELFAX_SAME = [
    re.compile(r'Tel[eé]fono\s*:\s*([^\n\-]+?)\s*-\s*Fax\s*:\s*([^\n]+)', re.I),
    re.compile(r'Tel[eé]fono\s*[: ]\s*([^\n]+?)\s+Fax\s*[: ]\s*([^\n]+)', re.I),
]
PAT_TEL = [
    re.compile(r'Tel[eé]fono\s*[: ]\s*([^\n]+)', re.I),
    re.compile(r'Tlf\.?\s*[: ]\s*([^\n]+)', re.I),
]
PAT_FAX   = [ re.compile(r'Fax\s*[: ]\s*([^\n]+)', re.I) ]
PAT_EMAIL = [
    re.compile(r'Email\s*[: ]\s*([^\s\n]+)', re.I),
    re.compile(r'Correo\s*[: ]\s*([^\s\n]+)', re.I),
]
PAT_PRES = [ re.compile(r'Presidente\s*[: ]\s*(.+)', re.I) ]
PAT_GER  = [ re.compile(r'Gerente\s*[: ]\s*(.+)', re.I) ]

def extract_cp(text: str) -> Optional[str]:
    m = CP_RE.search(text)
    return m.group(1) if m else None

def find_province_in_text(text: str) -> Optional[str]:
    low = text.lower()
    for prov, variants in province_variants.items():
        for v in variants:
            if re.search(r'\b' + re.escape(v.lower()) + r'\b', low):
                return prov
    m = re.search(r'\(([A-Za-zÁÉÍÓÚÜÑáéíóúüñ\s\.]+)\)', text)
    if m:
        cand = m.group(1).strip()
        for prov, variants in province_variants.items():
            for v in variants:
                if cand.lower() == v.lower():
                    return prov
    return None

def province_from_cp(cp: str) -> Optional[str]:
    return cp_prefix_to_province.get(cp[:2]) if cp and len(cp)>=2 else None

def comunidad_from_province(prov: Optional[str]) -> Optional[str]:
    return province_to_ccaa.get(prov) if prov else None

def parse_block(block: str) -> Tuple[Dict, List[str]]:
    errors = []
    text = clean_whitespace(block)
    nombre = get_name_from_block(text)
    federado = extract_first_match(PAT_FED, text)
    if federado and not re.match(r'^(18|19|20)\d{2}$', federado): errors.append('Federado (año sospechoso)')

    direccion = extract_first_match(PAT_DIR, text)
    if direccion and not any(lbl in direccion.lower() for lbl in ['tel', 'fax', 'email', 'presidente', 'gerente']):
        lines = text.splitlines()
        for i, ln in enumerate(lines):
            if re.search(r'Direcci[oó]n\s*:', ln, re.I):
                if i+1 < len(lines):
                    nxt = lines[i+1].strip()
                    if nxt and not re.match(r'^(Tel|Tlf|Fax|Email|Correo|Presidente|Gerente)\b', nxt, re.I):
                        direccion = (direccion + ' ' + nxt).strip()
                break

    tel, fax = '', ''
    matched = False
    for pat in PAT_TELFAX_SAME:
        mm = pat.search(text)
        if mm:
            tel, fax = mm.group(1).strip(), mm.group(2).strip()
            matched = True; break
    if not matched:
        tel = extract_first_match(PAT_TEL, text)
        fax = extract_first_match(PAT_FAX, text)

    email = extract_first_match(PAT_EMAIL, text)
    if email and not EMAIL_RE.search(email):
        em = EMAIL_RE.search(text); email = em.group(0) if em else email

    presidente = extract_first_match(PAT_PRES, text)
    gerente    = extract_first_match(PAT_GER, text)

    cp  = extract_cp(text) or extract_cp(direccion or '') or ''
    prov = find_province_in_text(text) or find_province_in_text(direccion or '')
    if not prov and cp: prov = province_from_cp(cp)
    comunidad = comunidad_from_province(prov) if prov else ''

    rec = {
        'Nombre': nombre,
        'Federado': federado,
        'Dirección': (direccion or '').replace(' ',' ').strip(),
        'CódigoPostal': cp or '',
        'Provincia': prov or '',
        'Comunidad': comunidad or '',
        'Teléfono': normalize_phone(tel),
        'Fax': normalize_phone(fax),
        'Email': email,
        'Presidente': presidente,
        'Gerente': gerente,
        'Fuente_cruda_preview': textwrap.shorten(text, width=300, placeholder=' …')
    }

    if not EMAIL_RE.search(email or ''): errors.append('Email inválido/ausente')
    if not rec['Teléfono']: errors.append('Teléfono ausente')
    if not rec['Dirección']: errors.append('Dirección ausente')
    if not rec['Provincia'] and not rec['Comunidad']: errors.append('Provincia/Comunidad no detectadas')
    return rec, errors

def read_pdf_parts_multicol(pdf_bytes: bytes, split_cols=True) -> List[str]:
    parts = []
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for p in pdf.pages:
            if split_cols:
                mid = p.width / 2
                margin = 8
                left = p.crop((0, 0, mid - margin, p.height))
                right = p.crop((mid + margin, 0, p.width, p.height))
                lt = clean_whitespace(left.extract_text() or '')
                rt = clean_whitespace(right.extract_text() or '')
                if lt.strip(): parts.append(lt)
                if rt.strip(): parts.append(rt)
            else:
                t = p.extract_text() or ''
                parts.append(clean_whitespace(t))
    return parts

def ocr_pdf_to_parts(pdf_bytes: bytes, lang='spa', dpi=300) -> List[str]:
    images = convert_from_bytes(pdf_bytes, dpi=dpi)  # requiere pdftoppm (poppler)
    parts = []
    for im in images:
        txt = pytesseract.image_to_string(im, lang=lang)
        parts.append(clean_whitespace(txt))
    return parts

def auto_text_parts(pdf_bytes: bytes, enable_ocr=True, lang='spa') -> Tuple[List[str], bool]:
    parts = read_pdf_parts_multicol(pdf_bytes, split_cols=True)
    total_len = sum(len(p) for p in parts)
    if enable_ocr and total_len < 50:
        parts = ocr_pdf_to_parts(pdf_bytes, lang=lang)
        return parts, True
    return parts, False

# ============= Ejecución al pulsar botón =============
if run and not files:
    st.warning("Sube al menos un PDF.")
elif run and files:
    try:
        all_records, error_rows = [], []
        total_parts = total_blocks = parsed_ok = 0
        progress = st.progress(0)
        step = 0
        total_steps = len(files)

        for f in files:
            pdf_bytes = f.read()
            parts, used_ocr = auto_text_parts(pdf_bytes, enable_ocr=auto_ocr, lang=ocr_lang)
            total_parts += len(parts)
            st.write(f"**{f.name}** — partes (páginas*columnas): {len(parts)} • OCR: {'sí' if used_ocr else 'no'}")

            for part_idx, text in enumerate(parts, start=1):
                blocks = split_blocks_by_titles(text)
                total_blocks += len(blocks)
                for bi, blk in enumerate(blocks, start=1):
                    rec, errs = parse_block(blk)
                    rec['Archivo'] = f.name
                    rec['Parte'] = part_idx
                    rec['#Bloque'] = bi
                    all_records.append(rec)
                    if errs:
                        error_rows.append({**rec, 'Errores': '; '.join(errs)})
                    else:
                        parsed_ok += 1

            step += 1
            progress.progress(int(step / max(total_steps,1) * 100))

        cols = [
            'Nombre','Federado','Dirección','CódigoPostal','Provincia','Comunidad',
            'Teléfono','Fax','Email','Presidente','Gerente',
            'Archivo','Parte','#Bloque','Fuente_cruda_preview'
        ]
        df = pd.DataFrame(all_records, columns=cols)
        df_err = pd.DataFrame(error_rows) if error_rows else pd.DataFrame(columns=cols+['Errores'])

        c1, c2, c3, c4 = st.columns(4)
        c1.metric("PDFs", len(files))
        c2.metric("Partes (pág*col)", total_parts)
        c3.metric("Bloques detectados", total_blocks)
        c4.metric("Bloques OK", parsed_ok)

        tabs = st.tabs(["Tabla limpia", "Errores", "Debug"])
        with tabs[0]:
            st.dataframe(df, use_container_width=True, hide_index=True)
        with tabs[1]:
            st.dataframe(df_err, use_container_width=True, hide_index=True)
        with tabs[2]:
            st.write("Vista previa de texto crudo del primer registro:")
            if len(df) > 0:
                st.code(df.loc[0, 'Fuente_cruda_preview'] or "", language="text")
            else:
                st.info("Sin registros para mostrar.")

        from io import BytesIO
        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='Datos')
            df_err.to_excel(writer, index=False, sheet_name='Errores')
        st.download_button("💾 Descargar Excel", data=output.getvalue(),
                           file_name="clubs_export.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    except Exception as e:
        st.error("⚠️ Ocurrió un error procesando los PDFs. Revísalo abajo y los paquetes del entorno.")
        st.exception(e)
