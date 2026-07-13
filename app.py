#!/usr/bin/env python3
"""
API Flask — Generador de Informes Fiscales GES10
Desplegado en Render.com, llamado desde informe-fiscal.html
"""

import io
import os
import uuid
import tempfile

from flask import Flask, request, send_file, jsonify
from flask_cors import CORS
from GenerarInfFiscal import generar_informe

app = Flask(__name__)
CORS(app)

# Límite de subida: 30 MB total
app.config['MAX_CONTENT_LENGTH'] = 30 * 1024 * 1024


@app.route('/health', methods=['GET'])
def health():
    return jsonify({'status': 'ok', 'servicio': 'GES10 Informe Fiscal'})


@app.route('/generar', methods=['POST'])
def generar():
    rutas_tmp = []
    try:
        # ── Parámetros del formulario ─────────────────────────────
        def bool_p(key):
            return request.form.get(key, 'false').lower() in ('true', '1', 'on', 'yes')

        def float_p(key, default=0.0):
            val = request.form.get(key, '').strip().replace(',', '.')
            try:
                return float(val) if val else default
            except ValueError:
                return default

        sociedad       = bool_p('sociedad')
        ampliado       = bool_p('ampliado')
        mod115         = float_p('mod115')
        mod111         = float_p('mod111')
        red_str        = request.form.get('reduccion_irpf', '').strip().replace(',', '.')
        reduccion_irpf = float(red_str) if red_str else None

        # ── Validaciones ──────────────────────────────────────────
        iva_file = request.files.get('iva')
        if not iva_file or not iva_file.filename:
            return jsonify({'error': 'Falta el PDF del Modelo 303 (IVA)'}), 400

        balance_file = request.files.get('balance')
        if not sociedad and (not balance_file or not balance_file.filename):
            return jsonify({'error': 'Falta el PDF de Balance (necesario para autónomos)'}), 400

        # ── Guardar PDFs en /tmp ──────────────────────────────────
        uid    = str(uuid.uuid4())
        tmpdir = tempfile.gettempdir()

        def guardar_pdf(f, sufijo):
            if not f or not f.filename:
                return None
            ruta = os.path.join(tmpdir, f'{uid}_{sufijo}.pdf')
            f.save(ruta)
            rutas_tmp.append(ruta)
            return ruta

        ruta_iva       = guardar_pdf(iva_file,                       'iva')
        ruta_balance   = guardar_pdf(balance_file,                   'balance') if not sociedad else None
        ruta_emitidas  = guardar_pdf(request.files.get('emitidas'),  'emitidas')
        ruta_recibidas = guardar_pdf(request.files.get('recibidas'), 'recibidas')
        ruta_salida    = os.path.join(tmpdir, f'{uid}_informe.pdf')
        rutas_tmp.append(ruta_salida)

        # ── Generar informe ───────────────────────────────────────
        generar_informe(
            ruta_balance, ruta_iva, ruta_salida,
            mod115=mod115, mod111=mod111,
            ampliado=ampliado, sociedad=sociedad,
            reduccion_irpf=reduccion_irpf,
            ruta_emitidas=ruta_emitidas,
            ruta_recibidas=ruta_recibidas,
        )

        # Leer en memoria antes de limpiar ficheros
        with open(ruta_salida, 'rb') as f:
            pdf_bytes = f.read()

        return send_file(
            io.BytesIO(pdf_bytes),
            mimetype='application/pdf',
            as_attachment=True,
            download_name='informe_fiscal.pdf',
        )

    except Exception as e:
        return jsonify({'error': str(e)}), 500

    finally:
        for ruta in rutas_tmp:
            try:
                if ruta and os.path.exists(ruta):
                    os.remove(ruta)
            except Exception:
                pass


if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=False)
