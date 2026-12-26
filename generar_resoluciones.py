import re
# -*- coding: utf-8 -*-
"""
GENERADOR DE RESOLUCIONES MCE - Fondo Rotatorio de Estupefacientes (Santander)
================================================================================
Lee un archivo JSON (exportado del formulario) y genera un DOCX por cada
registro, usando las plantillas que conservan membrete, encabezado y pie.

USO:
    python generar_resoluciones.py datos.json

Genera los archivos en la carpeta ./resoluciones_generadas/
"""
import sys, os, json, re
from copy import deepcopy
from docx import Document

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
def seleccionar_plantilla(tramite, est):
    if tramite == 'AMPL':
        if est == 'MAY':
            return 'plantillas/TPL_AMPL_MAYORISTA.docx'
        elif est == 'VET':
            return 'plantillas/TPL_AMPL_VET.docx'
        elif est == 'VETA':
            return 'plantillas/TPL_AMPL_VET_AMBULANCIA.docx'
        elif est in ('IPS-P', 'IPS-G'):
            return 'plantillas/TPL_AMPL_IPS.docx'
        return 'plantillas/TPL_AMPL_DROGUERIA_MINORISTA_IPS.docx'
    elif tramite == 'MOD-DT':
        if est in ('IPS-P', 'IPS-G'):
            return 'plantillas/TPL_MOD_DT_IPS.docx'
        return 'plantillas/TPL_MOD_DT.docx'
    elif tramite == 'MOD-VAR':
        if est == 'VARIAS':
            return 'plantillas/TPL_MOD_VAR_IPS.docx'
        if est in ('IPS-P', 'IPS-G'):
            return 'plantillas/TPL_MOD_VAR_IPS.docx'
        return 'plantillas/TPL_MOD_VAR.docx'
    elif tramite == 'INSC':
        if est == 'IPS-P':
            return 'plantillas/TPL_INSC_IPS.docx'
        if est == 'IPS-G':
            return 'plantillas/TPL_INSC_IPS_G.docx'
        if est == 'MAY':
            return 'plantillas/TPL_INSC_MAY.docx'
        if est == 'DROG':
            return 'plantillas/TPL_INSC_DROG.docx'
        if est == 'VET':
            return 'plantillas/TPL_INSC_VET.docx'
        return 'plantillas/TPL_INSC.docx'
    elif tramite == 'RENOV':
        if est == 'IPS-G':
            return 'plantillas/TPL_RENOV_IPS.docx'
        if est == 'IPS-P':
            return 'plantillas/TPL_RENOV_IPS_P.docx'
        if est == 'ESE':
            return 'plantillas/TPL_RENOV_ESE.docx'
        if est == 'SFI':
            return 'plantillas/TPL_RENOV_SFI.docx'
        elif est == 'MAY':
            return 'plantillas/TPL_RENOV_MAY.docx'
        return 'plantillas/TPL_RENOV_DROG.docx'
    return {
        'ACLARA':  'plantillas/TPL_ACLARA.docx',
        'CANCEL':  'plantillas/TPL_CANCEL.docx',
    }.get(tramite)
TIPO_EST_DESC = {
    'DROG':'', 'IPS-P':'', 'IPS-G':'', 'MAY':'mayorista', 'VET':'veterinario'
}

def repl_text(text, ctx):
    for k, v in ctx.items():
        text = text.replace('{{'+k+'}}', str(v)).replace('{{ '+k+' }}', str(v))
    return text

def process_paragraph(p, ctx):
    # Reemplazo run-por-run: conserva la negrilla/formato de cada run.
    # Como cada marcador {{x}} ya vive completo dentro de un solo run
    # (así se construyeron las plantillas), basta reemplazar en cada run.
    for r in p.runs:
        if '{{' in r.text:
            r.text = repl_text(r.text, ctx)
    # Por si algún marcador quedó partido entre runs, pasada de seguridad:
    full = ''.join(r.text for r in p.runs)
    if '{{' in full and '}}' in full:
        new = repl_text(full, ctx)
        if new != full and p.runs:
            p.runs[0].text = new
            for r in p.runs[1:]:
                r.text = ''

def fill_row(tr, med):
    cells = tr.findall(f'.//{W}tc')
    n = len(cells)
    if n >= 5:
        # Encabezado con columnas combinadas: NOMBRE | CONC | CONC | FORMA | FORMA
        valores = [med['nombre'], med['concentracion'], med['concentracion'], med['forma'], med['forma']]
    elif n == 4:
        valores = [med['nombre'], med['concentracion'], med['forma'], med['forma']]
    else:
        valores = [med['nombre'], med['concentracion'], med['forma']]
    for tc, val in zip(cells, valores):
        ts = tc.findall(f'.//{W}t')
        if ts:
            ts[0].text = val
            for extra in ts[1:]:
                extra.text = ''

def llenar_tabla(tbl, mce):
    # Guardar una fila plantilla (la primera de datos) y borrar TODAS las de datos viejas
    tmpl = deepcopy(tbl.rows[1]._tr)
    filas_datos = tbl.rows[1:]  # todas menos el encabezado
    for row in filas_datos:
        row._tr.getparent().remove(row._tr)
    # Insertar filas nuevas basadas en la plantilla
    header_tr = tbl.rows[0]._tr
    prev = header_tr
    hdr_n = len(header_tr.findall(f'{W}tc'))
    for med in mce:
        new_tr = deepcopy(tmpl)
        fill_row(new_tr, med)
        tcs = new_tr.findall(f'{W}tc')
        if hdr_n == 3 and len(tcs) == 4:
            # La plantilla trae una celda de mas en las filas: se deja vacia para no repetir la forma
            for t in tcs[3].findall(f'.//{W}t'):
                t.text = ''
        prev.addnext(new_tr)
        prev = new_tr

def alinear_tabla(tbl, ancho=9209):
    # Ajusta la tabla al ancho del texto y la centra (escala columnas y celdas proporcionalmente)
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    el = tbl._tbl
    pr = el.tblPr
    tw = pr.find(qn('w:tblW')) if pr is not None else None
    if tw is None:
        return
    tw.set(qn('w:w'), str(ancho)); tw.set(qn('w:type'), 'dxa')
    jc = pr.find(qn('w:jc'))
    if jc is None:
        jc = OxmlElement('w:jc'); tw.addnext(jc)
    jc.set(qn('w:val'), 'center')
    grid = el.find(qn('w:tblGrid'))
    gcs = grid.findall(qn('w:gridCol')) if grid is not None else []
    # Plantilla con cuadricula de mas (4 columnas y encabezado de 3): se quita la columna sobrante
    hdr_tc = len(tbl.rows[0]._tr.findall(qn('w:tc')))
    if grid is not None and hdr_tc == 3 and len(gcs) > 3:
        for x in gcs[3:]:
            grid.remove(x)
        for tr in el.findall(qn('w:tr')):
            tcs = tr.findall(qn('w:tc'))
            for extra in tcs[3:]:
                tr.remove(extra)
        gcs = gcs[:3]
    total = sum(int(x.get(qn('w:w'), '0')) for x in gcs)
    if not total:
        return
    f = ancho / total
    for x in gcs:
        x.set(qn('w:w'), str(int(int(x.get(qn('w:w'), '0')) * f)))
    for tc in el.iter(qn('w:tc')):
        tcpr = tc.find(qn('w:tcPr'))
        tcw = tcpr.find(qn('w:tcW')) if tcpr is not None else None
        if tcw is not None and tcw.get(qn('w:type')) == 'dxa' and tcw.get(qn('w:w')):
            tcw.set(qn('w:w'), str(int(int(tcw.get(qn('w:w'))) * f)))

def quitar_seccion(tbl, palabras):
    # Quita la tabla y los encabezados que la preceden (solo los que contienen las palabras indicadas)
    from docx.oxml.ns import qn
    tbl_el = tbl._tbl
    el = tbl_el.getprevious()
    borrar = []
    while el is not None and el.tag == qn('w:p'):
        t = ''.join(n.text or '' for n in el.iter(qn('w:t'))).strip().upper()
        if not t:
            el = el.getprevious()
            continue
        if any(x in t for x in palabras):
            borrar.append(el)
            el = el.getprevious()
        else:
            break
    for e in borrar:
        e.getparent().remove(e)
    tbl_el.getparent().remove(tbl_el)

def quitar_bloque_humano(tbl):
    # Quita la tabla de uso humano y el texto que la introduce (hasta la tabla o el articulo anterior)
    from docx.oxml.ns import qn
    tbl_el = tbl._tbl
    el = tbl_el.getprevious()
    borrar = []
    while el is not None and el.tag == qn('w:p'):
        t = ''.join(n.text or '' for n in el.iter(qn('w:t'))).strip().upper()
        if 'PRIMERO' in t or 'ARTICULO' in t or 'ARTÍCULO' in t or 'RESUELVE' in t:
            break
        borrar.append(el)
        el = el.getprevious()
    for e in borrar:
        e.getparent().remove(e)
    tbl_el.getparent().remove(tbl_el)

def bloque_previo(tbl):
    # Texto del encabezado mas cercano a la tabla (sin cruzar otra tabla)
    from docx.oxml.ns import qn
    el = tbl._tbl.getprevious()
    partes = []
    while el is not None and el.tag == qn('w:p'):
        t = ''.join(n.text or '' for n in el.iter(qn('w:t'))).strip().upper()
        if t:
            partes.append(t)
        el = el.getprevious()
    return ' '.join(partes[:4])

def es_tabla_mce(tbl):
    header = [c.text.strip().upper().replace('É', 'E') for c in tbl.rows[0].cells]
    if 'NOMBRE GENERICO' in header:
        return True
    return len(header) == 3 and header[0].startswith('NOMBRE')

def limpiar_puntuacion(doc):
    # Quita los espacios que quedan antes de comas y puntos (vienen de los marcadores de la plantilla);
    # sin ellos, en texto justificado la coma se aleja del nombre
    def parrafos():
        for par in doc.paragraphs:
            yield par
        for tb in doc.tables:
            for fila in tb.rows:
                for celda in fila.cells:
                    for par in celda.paragraphs:
                        yield par
    for par in parrafos():
        runs = par.runs
        for r in runs:
            if r.text:
                r.text = re.sub(r' +([,.;:])', r'\1', r.text)
        espacios = []
        for r in runs:
            t = r.text
            if not t:
                continue
            if t[0] in ',.;:' and espacios:
                for e in espacios:
                    e.text = e.text.rstrip(' ')
            if t.strip() == '':
                espacios.append(r)
            else:
                espacios = [r] if t.endswith(' ') else []

def generar(registro, salida):
    tramite = registro['tramite']
    plantilla = seleccionar_plantilla(tramite, registro.get('establecimiento',''))
    if not plantilla or not os.path.exists(plantilla):
        print(f"  ⚠ Sin plantilla para {tramite}, se omite.")
        return False

    # Construir contexto de texto
    ctx = dict(registro)
    # Respetar lo que envia el formulario; solo completar si viene vacio
    # Articulo el/la derivado del tratamiento
    if not ctx.get('articulo'):
        ctx['articulo'] = 'la' if str(registro.get('tratamiento','')).strip().startswith('la ') else 'el'
    if not ctx.get('dt_articulo'):
        ctx['dt_articulo'] = 'la' if str(registro.get('dt_tratamiento','')).strip().startswith('la ') else 'el'
    if not ctx.get('tipo_est_desc'):
        ctx['tipo_est_desc'] = TIPO_EST_DESC.get(registro.get('establecimiento',''), '')
    # Canal: solo armarlo si el formulario no lo mando ya
    if not ctx.get('canal_texto'):
        canal = registro.get('canal', '')
        if canal == 'Plataforma FOREST':
            ctx['canal_texto'] = f"vía plataforma FOREST con N° de proceso {registro.get('forest_proceso','')}"
        elif canal:
            ctx['canal_texto'] = f"vía {canal.lower()}"
        else:
            ctx['canal_texto'] = ''
    ctx.setdefault('dt_cc', '')
    for k in ('vehiculo_descripcion','vehiculo_placas','operador_nombre','operador_razon','operador_nit'):
        ctx.setdefault(k, '')
    anio = str(registro.get('res_previa_fecha','')).strip()[-4:]
    ctx.setdefault('res_previa_anio', anio)
    ctx.setdefault('inventario_cierre', '') 
    if not str(ctx.get('inventario_cierre','')).strip():
        ctx['inventario_cierre'] = 'cero (0)'
    # Tratamiento por calidad (heurística simple)
    ctx.setdefault('tratamiento', 'el/la señor(a)')

    # Parsear MCE
    mce = []
    for linea in registro.get('mce', '').strip().split('\n'):
        if '|' in linea:
            partes = [x.strip() for x in linea.split('|')]
            if len(partes) >= 3:
                mce.append({'nombre': partes[0], 'concentracion': partes[1], 'forma': partes[2]})

    mono = []
    for linea in str(registro.get('mce_monopolio', '')).strip().split('\n'):
        if '|' in linea:
            partes = [x.strip() for x in linea.split('|')]
            if len(partes) >= 3:
                mono.append({'nombre': partes[0], 'concentracion': partes[1], 'forma': partes[2]})

    vet = []
    for linea in str(registro.get('mce_veterinario', '')).strip().split('\n'):
        if '|' in linea:
            partes = [x.strip() for x in linea.split('|')]
            if len(partes) >= 3 and partes[0]:
                vet.append({'nombre': partes[0], 'concentracion': partes[1], 'forma': partes[2]})
    es_vet = registro.get('establecimiento', '') in ('VET', 'VETA')

    d = Document(plantilla)
    if not str(ctx.get('dt_vinculo','')).strip():
        import re as _re
        for p in list(d.paragraphs):
            t = p.text
            if '{{dt_vinculo}}' not in t: continue
            n = _re.sub(r'(?:,\s*)?vinculad[oa](?: al establecimiento farmac\u00e9utico)? mediante\s*\{\{dt_vinculo\}\}', '', t)
            n = n.replace('{{dt_vinculo}}', '')
            n = _re.sub(r'\s+,', ',', n); n = _re.sub(r',\s*,', ',', n); n = _re.sub(r',\s*\.', '.', n)
            n = _re.sub(r'\s{2,}', ' ', n).strip()
            if n == '' or _re.match(r'^\d+\.$', n):
                p._element.getparent().remove(p._element); continue
            if p.runs:
                p.runs[0].text = n
                for r in p.runs[1:]: r.text = ''
    for p in d.paragraphs:
        process_paragraph(p, ctx)
    for tbl in d.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    process_paragraph(p, ctx)
    # Clasificar cada tabla MCE como monopolio o control especial segun el parrafo que la precede
    from docx.oxml.ns import qn
    def texto_antes(tbl):
        el = tbl._tbl.getprevious()
        encontrados = []
        saltos = 0
        while el is not None and saltos < 8 and len(encontrados) < 3:
            if el.tag == qn('w:p'):
                t = ''.join(n.text or '' for n in el.iter(qn('w:t'))).strip()
                if t:
                    encontrados.append(t)
            el = el.getprevious(); saltos += 1
        return ' '.join(encontrados).upper()

    for tbl in d.tables:
        if not es_tabla_mce(tbl):
            continue
        antes = texto_antes(tbl)
        es_mono = ('MONOPOLIO' in antes) or ('PROHIBIDA' in antes)
        # Cada tabla va con la lista que corresponde a su encabezado mas cercano
        bloque = bloque_previo(tbl)
        if es_mono:
            datos = mono
        elif 'HUMANO' in bloque:
            datos = mce                      # listado de uso humano: siempre el catalogo normal
        elif 'VETERINARIO' in bloque:
            datos = vet                      # listado de uso veterinario: solo la lista veterinaria
        elif es_vet:
            datos = vet if vet else mce      # tabla sin encabezado en plantilla veterinaria
        else:
            datos = mce
        # Siempre se limpian las filas de ejemplo de la plantilla; si no hay medicamentos,
        # la seccion de monopolio o de uso veterinario no se imprime
        alinear_tabla(tbl)
        llenar_tabla(tbl, datos)
        if not datos and es_mono:
            quitar_seccion(tbl, ('MONOPOLIO', 'PROHIBIDA'))
        elif not datos and 'HUMANO' in bloque:
            quitar_bloque_humano(tbl)  # sin medicamentos de uso humano: no se imprime ese listado
        elif not datos and 'VETERINARIO' in bloque:
            quitar_seccion(tbl, ('USO VETERINARIO',))

    # Lista de documentos numerada — SOLO en el considerando SEGUNDO (allegó documentos)
    docs_raw = registro.get('documentos', '')
    docs = [l.strip() for l in str(docs_raw).split('\n') if l.strip()]
    if docs:
        # Localizar el parrafo del considerando SEGUNDO donde se allegan documentos
        ini_zona = None
        fin_zona = None
        for i, p in enumerate(d.paragraphs):
            t = p.text.strip()
            tu = t.upper()
            if ini_zona is None and tu.startswith('SEGUNDO') and ('ALLEG' in tu or 'DOCUMENTO' in tu):
                ini_zona = i
                continue
            if ini_zona is not None:
                # la zona termina en el siguiente considerando (TERCERO/CUARTO...) o ARTICULO
                if tu.startswith(('TERCERO', 'CUARTO', 'QUINTO', 'SEXTO', 'ARTÍCULO', 'ARTICULO', 'RESUELVE')):
                    fin_zona = i
                    break
        # Recolectar los indices de items numerados SOLO dentro de esa zona
        idxs = []
        if ini_zona is not None:
            tope = fin_zona if fin_zona is not None else len(d.paragraphs)
            for i in range(ini_zona + 1, tope):
                t = d.paragraphs[i].text.strip()
                if len(t) > 2 and t[0].isdigit() and t[1] in '.)':
                    idxs.append(i)
        if idxs:
            base = d.paragraphs[idxs[0]]
            # Primero rellenar los que se conservan
            for j, txt in enumerate(docs, 1):
                if j - 1 < len(idxs):
                    par = d.paragraphs[idxs[j-1]]
                    if par.runs:
                        par.runs[0].text = f"{j}. {txt}"
                        for r in par.runs[1:]:
                            r.text = ''
                else:
                    from copy import deepcopy as _dc
                    nt = _dc(base._p)
                    base._p.getparent().insert(list(base._p.getparent()).index(base._p) + j, nt)
            # Borrar sobrantes de ATRAS hacia ADELANTE para no desincronizar
            if len(idxs) > len(docs):
                for k in range(len(idxs) - 1, len(docs) - 1, -1):
                    pr = d.paragraphs[idxs[k]]
                    pr._p.getparent().remove(pr._p)
    limpiar_puntuacion(d)
    d.save(salida)
    return True

def main():
    if len(sys.argv) < 2:
        print("USO: python generar_resoluciones.py datos.json")
        sys.exit(1)
    with open(sys.argv[1], encoding='utf-8') as f:
        registros = json.load(f)
    if isinstance(registros, dict):
        registros = [registros]
    os.makedirs('resoluciones_generadas', exist_ok=True)
    ok = 0
    for i, reg in enumerate(registros, 1):
        nombre = re.sub(r'[^\w\-]', '_', reg.get('nombre_est', f'registro_{i}'))
        salida = f'resoluciones_generadas/{i:02d}_{reg["tramite"]}_{nombre}.docx'
        if generar(reg, salida):
            print(f"  ✓ {salida}")
            ok += 1
    print(f"\n{ok} de {len(registros)} resoluciones generadas en ./resoluciones_generadas/")

if __name__ == '__main__':
    main()
