# -*- coding: utf-8 -*-
import os, sys, io, json, zipfile, tempfile
from flask import Flask, request, send_file

BASE = os.path.dirname(os.path.abspath(__file__))
os.chdir(BASE)
sys.path.insert(0, BASE)

import generar_resoluciones as gen

app = Flask(__name__)

@app.after_request
def sin_cache(resp):
    resp.headers['Cache-Control'] = 'no-store, no-cache, must-revalidate, max-age=0'
    resp.headers['Pragma'] = 'no-cache'
    resp.headers['Expires'] = '0'
    return resp

def limpiar(nombre):
    nombre = (nombre or 'resolucion').strip()
    for ch in '\\/:*?"<>|':
        nombre = nombre.replace(ch, '_')
    return nombre or 'resolucion'

def procesar(registros, problemas=None):
    tmpdir = tempfile.mkdtemp(prefix='mce_')
    hechos = []; usados = set()
    if problemas is None: problemas = []
    for reg in registros:
        nombre = limpiar(reg.get('nombre_est')); base = nombre; n = 2
        while nombre in usados:
            nombre = base + '_' + str(n); n += 1
        usados.add(nombre)
        salida = os.path.join(tmpdir, nombre + '.docx')
        if gen.generar(reg, salida) and os.path.exists(salida):
            hechos.append((nombre + '.docx', salida))
        else:
            pl = gen.seleccionar_plantilla(reg.get('tramite',''), reg.get('establecimiento',''))
            existe = bool(pl) and os.path.exists(pl)
            problemas.append('%s/%s -> %s (%s)' % (reg.get('tramite',''), reg.get('establecimiento',''), pl, 'existe' if existe else 'NO existe en el servidor'))
    return hechos

@app.route('/')
def index():
    with open(os.path.join(BASE, 'formulario_resoluciones_MCE.html'), 'r', encoding='utf-8') as f:
        return f.read()

def _responder():
    raw = request.form.get('datos') or request.get_data(as_text=True)
    datos = json.loads(raw)
    registros = datos if isinstance(datos, list) else [datos]
    problemas = []
    hechos = procesar(registros, problemas)
    if not hechos:
        return "Error: no se genero ningun documento. " + "; ".join(problemas), 500
    if len(hechos) == 1:
        nom, ruta = hechos[0]
        with open(ruta, 'rb') as f:
            data = f.read()
        return send_file(io.BytesIO(data),
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            as_attachment=True, download_name=nom)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as z:
        for nom, ruta in hechos:
            z.write(ruta, nom)
    buf.seek(0)
    return send_file(buf, mimetype='application/zip', as_attachment=True, download_name='resoluciones.zip')

@app.route('/api/generar', methods=['POST'])
def api_generar():
    try:
        return _responder()
    except Exception as e:
        import traceback; traceback.print_exc()
        return "Error: " + str(e), 500

@app.route('/descargar', methods=['POST'])
def descargar():
    try:
        return _responder()
    except Exception as e:
        import traceback; traceback.print_exc()
        return "Error: " + str(e), 500

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port)
