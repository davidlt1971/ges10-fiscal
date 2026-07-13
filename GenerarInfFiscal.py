#!/usr/bin/env python3
"""
Herramienta para generación automática de informes fiscales trimestrales.
Asesoría Fiscal - Informe cliente: IVA (Mod. 303) + IRPF (Mod. 130)
Régimen General IVA + Estimación Directa Simplificada
"""

import re
import sys
import os
from datetime import datetime
import pdfplumber

from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import cm
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
from reportlab.pdfgen import canvas as rl_canvas
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
    HRFlowable, KeepTogether, PageBreak
)

# ──────────────────────────────────────────────
# CONFIGURACIÓN DE LA ASESORÍA (personalizar)
# ──────────────────────────────────────────────
ASESORIA = {
    "nombre": "GES10 Asesores",
}

# Plazos presentación modelos (informativos)
PLAZOS = {
    "1T": "1 – 20 de abril",
    "2T": "1 – 20 de julio",
    "3T": "1 – 20 de octubre",
    "4T": "1 – 30 de enero (año siguiente)",
}

# ──────────────────────────────────────────────
# EXTRACCIÓN DE DATOS
# ──────────────────────────────────────────────

def _num(texto):
    """Convierte cadena con formato español a float."""
    if not texto:
        return 0.0
    t = texto.strip().replace('.', '').replace(',', '.')
    try:
        return float(t)
    except ValueError:
        return 0.0


def extraer_balance(ruta_pdf):
    """Extrae datos del PDF de Balance/IRPF.
    Soporta múltiples actividades (una por página). Devuelve datos
    agregados en las claves de primer nivel y la lista de actividades
    individuales en ['actividades'].
    """
    NUM_PAT = r'-?[\d]+(?:\.\d{3})*,\d{2}'

    def _fila_en(texto, patron):
        """[T1,T2,T3,T4,Total] para la primera fila que coincida en `texto`."""
        m2 = re.search(
            patron + r'((?:\s+' + NUM_PAT + r')+)',
            texto, re.IGNORECASE
        )
        if not m2:
            return [0.0] * 5
        nums = [_num(x) for x in re.findall(NUM_PAT, m2.group(1))]
        n, row = len(nums), [0.0] * 5
        if   n == 1: row[4] = nums[0]
        elif n == 2: row[0], row[4] = nums[0], nums[1]
        elif n == 3: row[0], row[1], row[4] = nums
        elif n == 4: row[0], row[1], row[2], row[4] = nums
        else:        row[:] = nums[:5]
        return row

    def _parsear_pagina(texto):
        """Extrae todos los datos de UNA página (= una actividad)."""
        act = {}

        # Datos del cliente (cabecera del PDF)
        m = re.search(r'(\d{5})\s+(\w{9,})\s+(.+)', texto)
        if m:
            act['codigo'] = m.group(1).strip()
            act['cif']    = m.group(2).strip()
            act['nombre'] = m.group(3).strip()

        m = re.search(r'Ejercicio\s+(\d{4})', texto)
        if m:
            act['ejercicio'] = m.group(1)

        # Descripción de actividad: "N  EPIG  CNAE  DESCRIPCION  FECHA"
        m = re.search(
            r'^\s*(\d+)\s+\w+\s+\d+\s+([A-ZÁÉÍÓÚ][^\d\n]+?)\s+\d{2}\.\d{2}\.\d{4}',
            texto, re.MULTILINE
        )
        if m:
            act['num_actividad'] = int(m.group(1))
            act['descripcion']   = m.group(2).strip()

        # Régimen IVA
        if 'RECARGO DE EQUIVALENCIA' in texto.upper():
            act['regimen_iva'] = 'Recargo de Equivalencia'
        else:
            act['regimen_iva'] = 'Régimen General'
        act['regimen_irpf'] = 'Estimación Directa Simplificada'

        # Datos financieros
        ing  = _fila_en(texto, r'Total Ingresos computables')
        gast = _fila_en(texto, r'Total Gastos fiscalmente deducibles')
        rend = _fila_en(texto, r'RENDIMIENTO NETO DE LA ACTIVIDAD EJERCIDA')
        if all(v == 0.0 for v in rend):          # fallback
            rend = [ing[i] - gast[i] for i in range(5)]

        act['ing_t1'],  act['ing_t2'],  act['ing_t3'],  act['ing_t4'],  act['ing_total']  = ing
        act['gast_t1'], act['gast_t2'], act['gast_t3'], act['gast_t4'], act['gast_total'] = gast
        act['rend_t1'], act['rend_t2'], act['rend_t3'], act['rend_t4'], act['rend_total'] = rend

        # Detalle de conceptos
        act['det_ing_explot'] = _fila_en(texto, r'Ingresos de Explotacion')
        act['det_compras']    = _fila_en(texto, r'Compras')
        act['det_sueldos']    = _fila_en(texto, r'Sueldos y salarios')
        act['det_ss_titular'] = _fila_en(texto, r'Seguridad social del titular\s+de la actividad')
        act['det_otros_serv'] = _fila_en(texto, r'Otros servicios exteriores')
        act['det_gast_dj']    = _fila_en(texto, r'Gastos de dificil justificacion[^\n]*')
        act['det_suma_parci'] = _fila_en(texto, r'Suma parcial de gastos fiscalmente deducibles')

        return act

    # ── Leer cada página como una actividad independiente ─────────────────────
    actividades = []
    with pdfplumber.open(ruta_pdf) as pdf:
        for page in pdf.pages:
            t = page.extract_text()
            if t:
                act = _parsear_pagina(t)
                if act.get('ing_total', 0) != 0 or act.get('gast_total', 0) != 0 or act.get('rend_total', 0) != 0:
                    actividades.append(act)

    if not actividades:
        return {}

    # ── Datos de cabecera (del primer bloque) ─────────────────────────────────
    data = {
        'codigo':      actividades[0].get('codigo', ''),
        'cif':         actividades[0].get('cif', ''),
        'nombre':      actividades[0].get('nombre', ''),
        'ejercicio':   actividades[0].get('ejercicio', ''),
        'actividades': actividades,
        'regimen_iva':  actividades[0].get('regimen_iva', 'Régimen General'),
        'regimen_irpf': 'Estimación Directa Simplificada',
    }

    # Descripción legible (para bloque cliente)
    if len(actividades) == 1:
        data['actividad'] = actividades[0].get('descripcion', '')
    else:
        data['actividad'] = f"{len(actividades)} actividades"

    # ── Agregar valores financieros de todas las actividades ──────────────────
    CLAVES_NUM = [
        'ing_t1',  'ing_t2',  'ing_t3',  'ing_t4',  'ing_total',
        'gast_t1', 'gast_t2', 'gast_t3', 'gast_t4', 'gast_total',
        'rend_t1', 'rend_t2', 'rend_t3', 'rend_t4', 'rend_total',
    ]
    for k in CLAVES_NUM:
        data[k] = sum(act.get(k, 0.0) for act in actividades)

    CLAVES_VEC = [
        'det_ing_explot', 'det_compras', 'det_sueldos', 'det_ss_titular',
        'det_otros_serv', 'det_gast_dj', 'det_suma_parci',
    ]
    for k in CLAVES_VEC:
        agg = [0.0] * 5
        for act in actividades:
            for i, v in enumerate(act.get(k, [0.0]*5)):
                agg[i] += v
        data[k] = agg

    return data


def extraer_iva(ruta_pdf):
    """Extrae datos del PDF del Modelo 303 (IVA)."""
    data = {}
    texto = ""
    with pdfplumber.open(ruta_pdf) as pdf:
        for page in pdf.pages:
            t = page.extract_text()
            if t:
                texto += t + "\n"

    # Periodo
    m = re.search(r'PERIODO\s*\.\.*\s*:?\s*(\dT)', texto)
    if m:
        data['periodo'] = m.group(1)

    # Ejercicio
    m = re.search(r'EJERCICIO\s*:\s*(\d{4})', texto)
    if m:
        data['ejercicio'] = m.group(1)

    # IVA devengado
    m = re.search(r'TOTAL CUOTA DEVENGADA\s*\.*\s*\[27\]\s*([\d.,]+)', texto)
    if m:
        data['iva_devengado'] = _num(m.group(1))

    # IVA deducible
    m = re.search(r'TOTAL A DEDUCIR\s*\.*\s*\[45\]\s*([\d.,]+)', texto)
    if m:
        data['iva_deducible'] = _num(m.group(1))

    # Resultado
    m = re.search(r'RESULTADO DE LA LIQUIDACION\s*\.*\s*([\d.,]+)', texto)
    if m:
        data['resultado_iva'] = _num(m.group(1))
    else:
        data['resultado_iva'] = data.get('iva_devengado', 0) - data.get('iva_deducible', 0)

    # Base imponible y tipo
    m = re.search(r'Regimen General\s*\.*\s*([\d.,]+)\s+21,00\s+([\d.,]+)', texto)
    if m:
        data['base_21'] = _num(m.group(1))
        data['cuota_21'] = _num(m.group(2))

    # Nombre del cliente
    m = re.search(r'EMPRESA\s*\.\.*\s*:\s*\d+\s*-\s*(.+)', texto)
    if m:
        data['nombre'] = m.group(1).strip()

    # NIF
    m = re.search(r'N\.I\.F\.\s*\.\.*\s*:\s*(\w+)', texto)
    if m:
        data['nif'] = m.group(1).strip()

    # Fecha de emisión
    m = re.search(r'(\w+)\s+(\d+)\s+de\s+(\w+)\s+de\s+(\d{4})', texto)
    if m:
        data['fecha_emision'] = f"{m.group(2)} de {m.group(3)} de {m.group(4)}"
        data['lugar'] = m.group(1)

    return data


def reduccion_art110(rend_acumulado):
    """Art. 110.3.c RIRPF: reducción del pago fraccionado según rendimiento neto."""
    r = max(0.0, rend_acumulado)
    if   r <= 9_000:  return 100.0
    elif r <= 10_000: return  75.0
    elif r <= 11_000: return  50.0
    elif r <= 12_000: return  25.0
    else:             return   0.0


def extraer_facturas(ruta_pdf):
    """Extrae el detalle de facturas por cuenta (EMITIDAS o RECIBIDAS)."""
    texto = ""
    with pdfplumber.open(ruta_pdf) as pdf:
        for page in pdf.pages:
            t = page.extract_text()
            if t:
                texto += t + "\n"

    NUM_PAT = r'-?[\d]+(?:\.\d{3})*,\d{2}'

    def _nums_linea(linea):
        return [_num(x) for x in re.findall(NUM_PAT, linea)]

    # ── Total general ──────────────────────────────────────────────────────────
    m_gen = re.search(r'TOTAL GENERAL\s*\.+\s*((?:' + NUM_PAT + r'\s*)+)', texto)
    total_base = total_iva = total_irpf = total_total = 0.0
    tiene_irpf = False
    if m_gen:
        gn = _nums_linea(m_gen.group(0))
        if len(gn) >= 4:
            total_base, total_iva, total_irpf, total_total = gn[-4], gn[-3], gn[-2], gn[-1]
            tiene_irpf = True
        elif len(gn) == 3:
            total_base, total_iva, total_total = gn[0], gn[1], gn[2]

    # ── Bloques por CUENTA ────────────────────────────────────────────────────
    cuentas = []
    bloques = re.split(r'(?=CUENTA:\s)', texto)

    for bloque in bloques:
        if not re.match(r'CUENTA:', bloque.strip()):
            continue

        m_h = re.search(r'CUENTA:\s+\S+\s+(.+?)\s+CIF:\s*(\S*)', bloque)
        if not m_h:
            continue

        cuenta = {
            'nombre':      m_h.group(1).strip(),
            'cif':         m_h.group(2).strip(),
            'facturas':    [],
            'total_base':  0.0, 'total_iva': 0.0,
            'total_irpf':  0.0, 'total':     0.0,
        }

        # Facturas (líneas que empiezan con código de apunte + número + fecha)
        pat_fra = re.compile(
            r'^\s*\d{2}\s+(\d+)\s+(\d{2}\.\d{2}\.\d{4})\s+\w\s+(\S+)',
            re.MULTILINE
        )
        for m_fra in pat_fra.finditer(bloque):
            # Extraer la línea completa (hasta fin de línea)
            ini = m_fra.start()
            fin = bloque.find('\n', ini)
            linea = bloque[ini: fin if fin != -1 else len(bloque)]
            nums = _nums_linea(linea)
            fra = {'num': m_fra.group(1), 'fecha': m_fra.group(2),
                   'referencia': m_fra.group(3),
                   'base': 0.0, 'iva': 0.0, 'irpf': 0.0, 'total': 0.0}
            if len(nums) >= 4:
                fra['base'], fra['iva'], fra['irpf'], fra['total'] = nums[-4], nums[-3], nums[-2], nums[-1]
            elif len(nums) == 3:
                fra['base'], fra['iva'], fra['total'] = nums[0], nums[1], nums[2]
            elif len(nums) == 2:
                fra['base'], fra['total'] = nums[0], nums[1]
            cuenta['facturas'].append(fra)

        # Total de cuenta
        m_tot = re.search(r'TOTAL CUENTA\s*\.+\s*((?:' + NUM_PAT + r'\s*)+)', bloque)
        if m_tot:
            tn = _nums_linea(m_tot.group(0))
            if len(tn) >= 4:
                cuenta['total_base'], cuenta['total_iva'], cuenta['total_irpf'], cuenta['total'] = tn[-4], tn[-3], tn[-2], tn[-1]
            elif len(tn) == 3:
                cuenta['total_base'], cuenta['total_iva'], cuenta['total'] = tn[0], tn[1], tn[2]
            elif len(tn) == 2:
                cuenta['total_base'], cuenta['total'] = tn[0], tn[1]
        else:
            # Fallback: suma de facturas
            cuenta['total_base'] = sum(f['base']  for f in cuenta['facturas'])
            cuenta['total_iva']  = sum(f['iva']   for f in cuenta['facturas'])
            cuenta['total_irpf'] = sum(f['irpf']  for f in cuenta['facturas'])
            cuenta['total']      = sum(f['total'] for f in cuenta['facturas'])

        if cuenta['facturas']:
            cuentas.append(cuenta)

    return {
        'cuentas':    cuentas,
        'total_base': total_base, 'total_iva':  total_iva,
        'total_irpf': total_irpf, 'total':      total_total,
        'tiene_irpf': tiene_irpf,
    }


def calcular_irpf(bal, iva, reduccion_manual=None):
    """Calcula el pago fraccionado del Modelo 130."""
    periodo = iva.get('periodo', '1T')
    t = int(periodo[0])

    rend = {
        1: bal.get('rend_t1', 0),
        2: bal.get('rend_t2', 0),
        3: bal.get('rend_t3', 0),
        4: bal.get('rend_t4', 0),
    }

    # Pagos reales de trimestres anteriores (con cascada correcta)
    pagos_reales = {}
    for i in range(1, t):
        r_acum_i  = sum(rend[j] for j in range(1, i + 1))
        bruto_i   = max(0.0, r_acum_i) * 0.20
        reduc_i   = reduccion_art110(r_acum_i)
        prev_i    = sum(pagos_reales.get(j, 0) for j in range(1, i))
        pagos_reales[i] = max(0.0, round(bruto_i - prev_i - reduc_i, 2))

    acumulado  = sum(rend[i] for i in range(1, t + 1))
    bruto      = max(0.0, acumulado) * 0.20
    reduc_auto = reduccion_art110(acumulado)
    pagos_prev = sum(pagos_reales.get(i, 0) for i in range(1, t))

    reduccion = reduccion_manual if reduccion_manual is not None else reduc_auto
    a_pagar   = max(0.0, round(bruto - pagos_prev - reduccion, 2))

    return {
        'periodo':    periodo,
        'acumulado':  acumulado,
        'tipo':       20.0,
        'bruto':      round(bruto, 2),
        'pagos_prev': round(pagos_prev, 2),
        'reduccion':  round(reduccion, 2),
        'reduc_auto': round(reduc_auto, 2),
        'a_pagar':    a_pagar,
    }


# ──────────────────────────────────────────────
# GENERACIÓN DEL PDF
# ──────────────────────────────────────────────

def _fmt(valor):
    """Formatea un número como moneda española. Muestra negativos con signo."""
    negativo = valor < 0
    abs_str  = f"{abs(valor):,.2f} €".replace(',', 'X').replace('.', ',').replace('X', '.')
    return f"-{abs_str}" if negativo else abs_str


def _periodo_texto(periodo):
    labels = {
        '1T': '1.er Trimestre',
        '2T': '2.º Trimestre',
        '3T': '3.er Trimestre',
        '4T': '4.º Trimestre',
    }
    return labels.get(periodo, periodo)


VERDE_OSCURO  = colors.HexColor('#1a5276')
VERDE_CLARO   = colors.HexColor('#d6eaf8')
GRIS_FILA     = colors.HexColor('#f2f3f4')
NARANJA       = colors.HexColor('#e67e22')
ROJO_SUAVE    = colors.HexColor('#c0392b')
BLANCO        = colors.white


def crear_estilos():
    base = getSampleStyleSheet()
    estilos = {}

    estilos['titulo_asesoria'] = ParagraphStyle(
        'titulo_asesoria', fontSize=9, textColor=colors.grey,
        alignment=TA_RIGHT, leading=12
    )
    estilos['titulo_doc'] = ParagraphStyle(
        'titulo_doc', fontSize=18, textColor=VERDE_OSCURO,
        alignment=TA_CENTER, spaceAfter=4, fontName='Helvetica-Bold'
    )
    estilos['subtitulo_doc'] = ParagraphStyle(
        'subtitulo_doc', fontSize=11, textColor=colors.grey,
        alignment=TA_CENTER, spaceAfter=2
    )
    estilos['seccion'] = ParagraphStyle(
        'seccion', fontSize=12, textColor=BLANCO,
        fontName='Helvetica-Bold', alignment=TA_LEFT, leading=16
    )
    estilos['normal'] = ParagraphStyle(
        'normal', fontSize=8.5, textColor=colors.HexColor('#2c3e50'),
        alignment=TA_LEFT, leading=11
    )
    estilos['nota'] = ParagraphStyle(
        'nota', fontSize=7.5, textColor=colors.grey,
        alignment=TA_LEFT, leading=10, leftIndent=6
    )
    estilos['cliente_label'] = ParagraphStyle(
        'cliente_label', fontSize=7, textColor=colors.grey,
        fontName='Helvetica-Bold', leading=9
    )
    estilos['cliente_valor'] = ParagraphStyle(
        'cliente_valor', fontSize=9, textColor=VERDE_OSCURO,
        fontName='Helvetica-Bold', leading=11
    )
    estilos['importe_grande'] = ParagraphStyle(
        'importe_grande', fontSize=12, textColor=VERDE_OSCURO,
        fontName='Helvetica-Bold', alignment=TA_RIGHT
    )
    return estilos


def cabecera_asesoria(E, estilos):
    """Bloque de cabecera con nombre de asesoría y título del documento."""
    left = Paragraph(
        f"<b>{E['nombre']}</b>",
        ParagraphStyle('a', fontSize=12, textColor=VERDE_OSCURO, fontName='Helvetica-Bold')
    )
    right = Paragraph(
        "RESUMEN RESULTADOS",
        ParagraphStyle('e', fontSize=14, textColor=VERDE_OSCURO,
                       fontName='Helvetica-Bold', alignment=TA_RIGHT)
    )
    t = Table([[left, right]], colWidths=[9*cm, 9*cm])
    t.setStyle(TableStyle([
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('ALIGN',  (1,0), (1,0),   'RIGHT'),
    ]))
    return t


def bloque_cliente(bal, iva, estilos):
    """Cuadro de datos del cliente. Soporta una o varias actividades."""
    nombre    = bal.get('nombre', iva.get('nombre', ''))
    cif       = bal.get('cif',    iva.get('nif', ''))
    ejercicio = bal.get('ejercicio', iva.get('ejercicio', ''))
    periodo   = iva.get('periodo', '')
    fecha     = iva.get('fecha_emision', datetime.today().strftime('%d/%m/%Y'))

    actividades = bal.get('actividades', [])
    if len(actividades) > 1:
        # Mostrar cada actividad en líneas separadas
        desc_html = "<br/>".join(
            f"<b>{a.get('num_actividad','?')}.</b> {a.get('descripcion','')}"
            for a in actividades
        )
        actividad_p = Paragraph(desc_html, estilos['normal'])
        lbl_act     = "ACTIVIDADES"
    else:
        actividad_p = Paragraph(bal.get('actividad', ''), estilos['normal'])
        lbl_act     = "ACTIVIDAD"

    filas = [
        [
            Paragraph("CLIENTE / AUTÓNOMO", estilos['cliente_label']),
            Paragraph("NIF / CIF",          estilos['cliente_label']),
            Paragraph(lbl_act,              estilos['cliente_label']),
        ],
        [
            Paragraph(f"<b>{nombre}</b>", estilos['cliente_valor']),
            Paragraph(f"<b>{cif}</b>",    estilos['cliente_valor']),
            actividad_p,
        ],
        [
            Paragraph("EJERCICIO",     estilos['cliente_label']),
            Paragraph("PERÍODO",       estilos['cliente_label']),
            Paragraph("FECHA EMISIÓN", estilos['cliente_label']),
        ],
        [
            Paragraph(f"<b>{ejercicio}</b>",           estilos['cliente_valor']),
            Paragraph(f"<b>{_periodo_texto(periodo)}</b>", estilos['cliente_valor']),
            Paragraph(fecha, estilos['normal']),
        ],
    ]
    t = Table(filas, colWidths=[6*cm, 4*cm, 8*cm])
    t.setStyle(TableStyle([
        ('BACKGROUND',    (0,0), (-1,-1), VERDE_CLARO),
        ('BOX',           (0,0), (-1,-1), 0.5, VERDE_OSCURO),
        ('INNERGRID',     (0,0), (-1,-1), 0.25, colors.HexColor('#aed6f1')),
        ('TOPPADDING',    (0,0), (-1,-1), 5),
        ('BOTTOMPADDING', (0,0), (-1,-1), 5),
        ('LEFTPADDING',   (0,0), (-1,-1), 8),
        ('RIGHTPADDING',  (0,0), (-1,-1), 8),
        ('ROWBACKGROUND', (0,2), (-1,2), colors.HexColor('#eaf4fb')),
    ]))
    return t


def encabezado_seccion(titulo):
    """Barra de color con título de sección."""
    t = Table([[Paragraph(f"  {titulo}", ParagraphStyle(
        'sh', fontSize=9, textColor=BLANCO, fontName='Helvetica-Bold'
    ))]], colWidths=[18*cm])
    t.setStyle(TableStyle([
        ('BACKGROUND',    (0,0), (-1,-1), VERDE_OSCURO),
        ('TOPPADDING',    (0,0), (-1,-1), 3),
        ('BOTTOMPADDING', (0,0), (-1,-1), 3),
        ('LEFTPADDING',   (0,0), (-1,-1), 6),
    ]))
    return t


def tabla_iva(iva, estilos):
    """Tabla resumen de IVA."""
    devengado  = iva.get('iva_devengado', 0)
    deducible  = iva.get('iva_deducible', 0)
    resultado  = iva.get('resultado_iva', 0)
    base_21    = iva.get('base_21', 0)
    cuota_21   = iva.get('cuota_21', 0)

    sty_h = ParagraphStyle('h', fontSize=8, textColor=BLANCO, fontName='Helvetica-Bold', alignment=TA_RIGHT)
    sty_r = ParagraphStyle('r', fontSize=8.5, alignment=TA_RIGHT)
    sty_rb = ParagraphStyle('rb', fontSize=8.5, fontName='Helvetica-Bold', alignment=TA_RIGHT)

    header = [
        Paragraph("<b>CONCEPTO</b>", ParagraphStyle('hl', fontSize=8, textColor=BLANCO, fontName='Helvetica-Bold')),
        Paragraph("<b>BASE IMPONIBLE</b>", sty_h),
        Paragraph("<b>TIPO</b>", sty_h),
        Paragraph("<b>CUOTA</b>", sty_h),
    ]

    filas = [header]

    if base_21:
        filas.append([
            Paragraph("IVA repercutido (ventas/ingresos)", estilos['normal']),
            Paragraph(_fmt(base_21), sty_r),
            Paragraph("21%", sty_r),
            Paragraph(_fmt(cuota_21), sty_r),
        ])

    filas.append([
        Paragraph("<b>Total IVA devengado</b>", ParagraphStyle('rb2', fontSize=8.5, fontName='Helvetica-Bold')),
        Paragraph("", estilos['normal']),
        Paragraph("", estilos['normal']),
        Paragraph(f"<b>{_fmt(devengado)}</b>", sty_rb),
    ])

    filas.append([
        Paragraph("IVA soportado (compras/gastos)", estilos['normal']),
        Paragraph("", estilos['normal']),
        Paragraph("", estilos['normal']),
        Paragraph(f"- {_fmt(deducible)}", ParagraphStyle('rv', fontSize=8.5, alignment=TA_RIGHT, textColor=colors.HexColor('#117a65'))),
    ])

    filas.append([
        Paragraph("<b>RESULTADO A INGRESAR (Mod. 303)</b>",
            ParagraphStyle('res', fontSize=8.5, fontName='Helvetica-Bold', textColor=VERDE_OSCURO)),
        Paragraph("", estilos['normal']),
        Paragraph("", estilos['normal']),
        Paragraph(f"<b>{_fmt(resultado)}</b>",
            ParagraphStyle('resv', fontSize=9.5, fontName='Helvetica-Bold', alignment=TA_RIGHT, textColor=ROJO_SUAVE)),
    ])

    t = Table(filas, colWidths=[8.5*cm, 3.5*cm, 2*cm, 4*cm])
    n = len(filas)
    t.setStyle(TableStyle([
        ('BACKGROUND',    (0,0), (-1,0), VERDE_OSCURO),
        ('ROWBACKGROUND', (0,2), (-1,2), GRIS_FILA),
        ('LINEABOVE',     (0, n-1), (-1, n-1), 1.2, VERDE_OSCURO),
        ('BACKGROUND',    (0, n-1), (-1, n-1), VERDE_CLARO),
        ('BOX',           (0,0), (-1,-1), 0.5, VERDE_OSCURO),
        ('INNERGRID',     (0,1), (-1,-2), 0.25, colors.HexColor('#d5d8dc')),
        ('TOPPADDING',    (0,0), (-1,-1), 3),
        ('BOTTOMPADDING', (0,0), (-1,-1), 3),
        ('LEFTPADDING',   (0,0), (-1,-1), 6),
        ('RIGHTPADDING',  (0,0), (-1,-1), 6),
        ('ALIGN',         (1,0), (-1,-1), 'RIGHT'),
        ('VALIGN',        (0,0), (-1,-1), 'MIDDLE'),
    ]))
    return t


def tabla_irpf(bal, irpf_data, estilos):
    """Tabla resumen de IRPF / Modelo 130."""
    periodo   = irpf_data['periodo']
    t_num     = int(periodo[0])
    ing_key   = f'ing_t{t_num}'
    gast_key  = f'gast_t{t_num}'

    ingresos  = bal.get(ing_key, 0)
    gastos    = bal.get(gast_key, 0)
    rend      = irpf_data['acumulado']
    bruto     = irpf_data['bruto']
    previos   = irpf_data['pagos_prev']
    reduccion = irpf_data.get('reduccion', 0.0)
    a_pagar   = irpf_data['a_pagar']

    sty_h  = ParagraphStyle('ih', fontSize=8, textColor=BLANCO, fontName='Helvetica-Bold', alignment=TA_RIGHT)
    sty_hl = ParagraphStyle('ihl', fontSize=8, textColor=BLANCO, fontName='Helvetica-Bold')
    sty_r  = ParagraphStyle('ir', fontSize=8.5, alignment=TA_RIGHT)
    sty_rb = ParagraphStyle('irb', fontSize=8.5, fontName='Helvetica-Bold', alignment=TA_RIGHT)
    sty_rv = ParagraphStyle('irv', fontSize=8.5, alignment=TA_RIGHT, textColor=colors.HexColor('#117a65'))

    header = [
        Paragraph("<b>CONCEPTO</b>", sty_hl),
        Paragraph("<b>IMPORTE</b>", sty_h),
    ]

    filas = [header,
        [Paragraph("Ingresos del trimestre", estilos['normal']),
         Paragraph(_fmt(ingresos), sty_r)],
        [Paragraph("Gastos deducibles del trimestre", estilos['normal']),
         Paragraph(f"- {_fmt(gastos)}", sty_rv)],
        [Paragraph("<b>Rendimiento neto acumulado (base de cálculo)</b>",
                   ParagraphStyle('irb2', fontSize=8.5, fontName='Helvetica-Bold')),
         Paragraph(f"<b>{_fmt(rend)}</b>", sty_rb)],
        [Paragraph("Pago fraccionado (20% sobre rendimiento neto acumulado)", estilos['normal']),
         Paragraph(_fmt(bruto), sty_r)],
    ]

    if previos > 0:
        filas.append([
            Paragraph("Pagos fraccionados de trimestres anteriores", estilos['normal']),
            Paragraph(f"- {_fmt(previos)}", sty_rv),
        ])

    if reduccion > 0:
        filas.append([
            Paragraph("Reducción Art. 110.3.c RIRPF", estilos['normal']),
            Paragraph(f"- {_fmt(reduccion)}", sty_rv),
        ])

    filas.append([
        Paragraph("<b>RESULTADO A INGRESAR (Mod. 130)</b>",
            ParagraphStyle('ires', fontSize=8.5, fontName='Helvetica-Bold', textColor=VERDE_OSCURO)),
        Paragraph(f"<b>{_fmt(a_pagar)}</b>",
            ParagraphStyle('iresv', fontSize=9.5, fontName='Helvetica-Bold', alignment=TA_RIGHT, textColor=ROJO_SUAVE)),
    ])

    n = len(filas)
    t = Table(filas, colWidths=[13*cm, 5*cm])
    t.setStyle(TableStyle([
        ('BACKGROUND',    (0,0), (-1,0), VERDE_OSCURO),
        ('ROWBACKGROUND', (0,3), (-1,3), GRIS_FILA),
        ('LINEABOVE',     (0, n-1), (-1, n-1), 1.2, VERDE_OSCURO),
        ('BACKGROUND',    (0, n-1), (-1, n-1), VERDE_CLARO),
        ('BOX',           (0,0), (-1,-1), 0.5, VERDE_OSCURO),
        ('INNERGRID',     (0,1), (-1,-2), 0.25, colors.HexColor('#d5d8dc')),
        ('TOPPADDING',    (0,0), (-1,-1), 3),
        ('BOTTOMPADDING', (0,0), (-1,-1), 3),
        ('LEFTPADDING',   (0,0), (-1,-1), 6),
        ('RIGHTPADDING',  (0,0), (-1,-1), 6),
        ('ALIGN',         (1,0), (-1,-1), 'RIGHT'),
        ('VALIGN',        (0,0), (-1,-1), 'MIDDLE'),
    ]))
    return t


def elementos_irpf_multiactividad(bal, irpf_data, estilos):
    """Devuelve lista de Flowables para el bloque IRPF con múltiples actividades.

    • Un mini-bloque por actividad: solo ingresos / gastos / rendimiento neto.
    • Un bloque de resumen acumulado con el cálculo del pago fraccionado.
    """
    actividades = bal.get('actividades', [])
    periodo     = irpf_data['periodo']
    t_num       = int(periodo[0])

    sty_hd  = ParagraphStyle('minh',  fontSize=8,   textColor=BLANCO,
                             fontName='Helvetica-Bold')
    sty_r   = ParagraphStyle('minr',  fontSize=8.5, alignment=TA_RIGHT)
    sty_rb  = ParagraphStyle('minrb', fontSize=8.5, fontName='Helvetica-Bold',
                             alignment=TA_RIGHT)
    sty_rv  = ParagraphStyle('minrv', fontSize=8.5, alignment=TA_RIGHT,
                             textColor=colors.HexColor('#117a65'))
    sty_res = ParagraphStyle('minres', fontSize=8.5, fontName='Helvetica-Bold',
                             textColor=VERDE_OSCURO)
    sty_resv = ParagraphStyle('minresv', fontSize=9.5, fontName='Helvetica-Bold',
                              alignment=TA_RIGHT, textColor=ROJO_SUAVE)

    AZUL_ACT = colors.HexColor('#1f618d')   # cabecera por actividad
    BASE_ST  = [
        ('BOX',           (0,0), (-1,-1), 0.5, VERDE_OSCURO),
        ('INNERGRID',     (0,1), (-1,-1), 0.25, colors.HexColor('#d5d8dc')),
        ('TOPPADDING',    (0,0), (-1,-1), 3),
        ('BOTTOMPADDING', (0,0), (-1,-1), 3),
        ('LEFTPADDING',   (0,0), (-1,-1), 6),
        ('RIGHTPADDING',  (0,0), (-1,-1), 6),
        ('VALIGN',        (0,0), (-1,-1), 'MIDDLE'),
        ('ALIGN',         (1,0), (-1,-1), 'RIGHT'),
    ]
    COL_W = [13*cm, 5*cm]

    elementos = []

    # ── Bloque por actividad ──────────────────────────────────────────────────
    for act in actividades:
        num   = act.get('num_actividad', '?')
        desc  = act.get('descripcion', f'Actividad {num}')
        ing   = act.get(f'ing_t{t_num}',  0.0)
        gast  = act.get(f'gast_t{t_num}', 0.0)
        rend  = act.get(f'rend_t{t_num}', 0.0)

        filas = [
            # Cabecera de actividad
            [Paragraph(f"  ACTIVIDAD {num} — {desc}", sty_hd), ""],
            # Datos
            [Paragraph("Ingresos del trimestre", estilos['normal']),
             Paragraph(_fmt(ing), sty_r)],
            [Paragraph("Gastos deducibles del trimestre", estilos['normal']),
             Paragraph(f"- {_fmt(gast)}", sty_rv)],
            [Paragraph("<b>Rendimiento neto</b>",
                       ParagraphStyle('mrb', fontSize=8.5, fontName='Helvetica-Bold')),
             Paragraph(f"<b>{_fmt(rend)}</b>", sty_rb)],
        ]

        st = list(BASE_ST) + [
            ('BACKGROUND', (0,0), (-1,0), AZUL_ACT),
            ('SPAN',       (0,0), (-1,0)),
            ('BACKGROUND', (0,3), (-1,3), VERDE_CLARO),
        ]
        t = Table(filas, colWidths=COL_W)
        t.setStyle(TableStyle(st))
        elementos.append(KeepTogether([t, Spacer(1, 4)]))

    # ── Bloque de resumen acumulado ───────────────────────────────────────────
    acumulado = irpf_data['acumulado']
    bruto     = irpf_data['bruto']
    previos   = irpf_data['pagos_prev']
    reduccion = irpf_data.get('reduccion', 0.0)
    a_pagar   = irpf_data['a_pagar']

    filas_res = [
        [Paragraph("  CÁLCULO DEL PAGO FRACCIONADO — RENDIMIENTO ACUMULADO TOTAL",
                   sty_hd), ""],
        [Paragraph("<b>Rendimiento neto acumulado de todas las actividades</b>",
                   ParagraphStyle('mrb2', fontSize=8.5, fontName='Helvetica-Bold')),
         Paragraph(f"<b>{_fmt(acumulado)}</b>", sty_rb)],
        [Paragraph("Pago fraccionado (20% sobre rendimiento neto acumulado)", estilos['normal']),
         Paragraph(_fmt(bruto), sty_r)],
    ]

    if previos > 0:
        filas_res.append([
            Paragraph("Pagos fraccionados de trimestres anteriores", estilos['normal']),
            Paragraph(f"- {_fmt(previos)}", sty_rv),
        ])

    if reduccion > 0:
        filas_res.append([
            Paragraph("Reducción Art. 110.3.c RIRPF", estilos['normal']),
            Paragraph(f"- {_fmt(reduccion)}", sty_rv),
        ])

    n = len(filas_res)
    filas_res.append([
        Paragraph("<b>RESULTADO A INGRESAR (Mod. 130)</b>", sty_res),
        Paragraph(f"<b>{_fmt(a_pagar)}</b>", sty_resv),
    ])

    st_res = list(BASE_ST) + [
        ('BACKGROUND', (0,0),  (-1,0),  VERDE_OSCURO),
        ('SPAN',       (0,0),  (-1,0)),
        ('BACKGROUND', (0,2),  (-1,2),  GRIS_FILA),
        ('LINEABOVE',  (0, n), (-1, n), 1.2, VERDE_OSCURO),
        ('BACKGROUND', (0, n), (-1, n), VERDE_CLARO),
    ]
    t_res = Table(filas_res, colWidths=COL_W)
    t_res.setStyle(TableStyle(st_res))
    elementos.append(t_res)

    return elementos


def tabla_resumen_pago(iva, irpf_data, estilos, mod115=0.0, mod111=0.0):
    """Caja final con el resumen de todos los impuestos a pagar."""
    resultado_iva  = iva.get('resultado_iva', 0)
    resultado_irpf = irpf_data['a_pagar']
    total          = resultado_iva + resultado_irpf + mod115 + mod111
    periodo        = iva.get('periodo', '')
    plazo          = PLAZOS.get(periodo, '')

    sty_val = ParagraphStyle('rr', fontSize=9, fontName='Helvetica-Bold', alignment=TA_RIGHT)

    filas = [
        # Cabecera
        [Paragraph("<b>RESUMEN IMPUESTOS DEL TRIMESTRE</b>",
            ParagraphStyle('rs', fontSize=9, fontName='Helvetica-Bold', textColor=VERDE_OSCURO)), ""],
        # Mod. 303
        [Paragraph("Modelo 303 — IVA trimestral", estilos['normal']),
         Paragraph(f"<b>{_fmt(resultado_iva)}</b>", sty_val)],
        # Mod. 130
        [Paragraph("Modelo 130 — Pago fraccionado IRPF", estilos['normal']),
         Paragraph(f"<b>{_fmt(resultado_irpf)}</b>", sty_val)],
        # Mod. 115
        [Paragraph("Modelo 115 — Retenciones Alquiler", estilos['normal']),
         Paragraph(f"<b>{_fmt(mod115)}</b>", sty_val)],
        # Mod. 111
        [Paragraph("Modelo 111 — Retenciones Profesionales + Trabajadores", estilos['normal']),
         Paragraph(f"<b>{_fmt(mod111)}</b>", sty_val)],
        # Total
        [Paragraph("<b>TOTAL A INGRESAR</b>",
            ParagraphStyle('rrt', fontSize=10, fontName='Helvetica-Bold', textColor=ROJO_SUAVE)),
         Paragraph(f"<b>{_fmt(total)}</b>",
            ParagraphStyle('rrtv', fontSize=11, fontName='Helvetica-Bold', alignment=TA_RIGHT, textColor=ROJO_SUAVE))],
        # Plazo
        [Paragraph(f"Plazo de presentación: <b>{plazo}</b>",
            ParagraphStyle('rrp', fontSize=7.5, textColor=colors.grey)), ""],
    ]

    idx_total = 5   # fila del TOTAL
    idx_plazo = 6   # fila del plazo

    t = Table(filas, colWidths=[13*cm, 5*cm])
    t.setStyle(TableStyle([
        ('SPAN',          (0,0),           (1,0),           ),  # título
        ('SPAN',          (0,idx_plazo),   (1,idx_plazo),   ),  # plazo
        ('BACKGROUND',    (0,0),           (-1,0),           colors.HexColor('#eaf4fb')),
        ('LINEABOVE',     (0,idx_total),   (-1,idx_total),   1.5, ROJO_SUAVE),
        ('BACKGROUND',    (0,idx_total),   (-1,idx_total),   colors.HexColor('#fdedec')),
        ('BOX',           (0,0),           (-1,-1),          1, VERDE_OSCURO),
        ('INNERGRID',     (0,1),           (-1,idx_total-1), 0.25, colors.HexColor('#d5d8dc')),
        ('TOPPADDING',    (0,0),           (-1,-1),          4),
        ('BOTTOMPADDING', (0,0),           (-1,-1),          4),
        ('LEFTPADDING',   (0,0),           (-1,-1),          8),
        ('RIGHTPADDING',  (0,0),           (-1,-1),          8),
        ('ALIGN',         (1,0),           (-1,-1),          'RIGHT'),
        ('VALIGN',        (0,0),           (-1,-1),          'MIDDLE'),
    ]))
    return t


def tabla_balance_trimestral(bal, estilos):
    """Mini tabla con el balance acumulado del año."""
    periodos   = ['1T', '2T', '3T', '4T', 'TOTAL']
    ing_keys   = ['ing_t1', 'ing_t2', 'ing_t3', 'ing_t4', 'ing_total']
    gast_keys  = ['gast_t1', 'gast_t2', 'gast_t3', 'gast_t4', 'gast_total']
    rend_keys  = ['rend_t1', 'rend_t2', 'rend_t3', 'rend_t4', 'rend_total']

    sty_h = ParagraphStyle('bh', fontSize=8, textColor=BLANCO, fontName='Helvetica-Bold', alignment=TA_CENTER)
    sty_n = ParagraphStyle('bn', fontSize=8, alignment=TA_RIGHT)
    sty_b = ParagraphStyle('bb', fontSize=8, fontName='Helvetica-Bold', alignment=TA_RIGHT)

    header = [Paragraph("", sty_h)] + [Paragraph(p, sty_h) for p in periodos]
    fila_ing  = [Paragraph("Ingresos", estilos['normal'])] + \
                [Paragraph(_fmt(bal.get(k, 0)), sty_n) for k in ing_keys]
    fila_gast = [Paragraph("Gastos deducibles", estilos['normal'])] + \
                [Paragraph(_fmt(bal.get(k, 0)), sty_n) for k in gast_keys]
    fila_rend = [Paragraph("<b>Rendimiento neto</b>", ParagraphStyle('bb2', fontSize=8, fontName='Helvetica-Bold'))] + \
                [Paragraph(f"<b>{_fmt(bal.get(k, 0))}</b>", sty_b) for k in rend_keys]

    filas = [header, fila_ing, fila_gast, fila_rend]
    col_w = [4.5*cm] + [2.7*cm]*5

    t = Table(filas, colWidths=col_w)
    t.setStyle(TableStyle([
        ('BACKGROUND',  (0,0), (-1,0), VERDE_OSCURO),
        ('BACKGROUND',  (0,3), (-1,3), VERDE_CLARO),
        ('BACKGROUND',  (5,1), (5,-1), colors.HexColor('#eaf4fb')),
        ('ROWBACKGROUND', (0,2), (-1,2), GRIS_FILA),
        ('BOX',         (0,0), (-1,-1), 0.5, VERDE_OSCURO),
        ('INNERGRID',   (0,0), (-1,-1), 0.25, colors.HexColor('#d5d8dc')),
        ('TOPPADDING',  (0,0), (-1,-1), 4),
        ('BOTTOMPADDING',(0,0), (-1,-1), 4),
        ('LEFTPADDING', (0,0), (-1,-1), 6),
        ('RIGHTPADDING',(0,0), (-1,-1), 6),
        ('ALIGN',       (1,0), (-1,-1), 'RIGHT'),
        ('VALIGN',      (0,0), (-1,-1), 'MIDDLE'),
    ]))
    return t


def tabla_detalle_ampliado(bal, estilos):
    """Tabla de detalle completo de ingresos y gastos por trimestre."""
    COLS  = ['1T', '2T', '3T', '4T', 'TOTAL']
    W_LAB = 5.2*cm
    W_COL = 2.56*cm   # 5 columnas × 2.56 = 12.8 cm → total 18 cm

    sty_h  = ParagraphStyle('dh',  fontSize=7.5, textColor=BLANCO,    fontName='Helvetica-Bold', alignment=TA_CENTER)
    sty_hl = ParagraphStyle('dhl', fontSize=7.5, textColor=BLANCO,    fontName='Helvetica-Bold')
    sty_n  = ParagraphStyle('dn',  fontSize=7.5, textColor=colors.HexColor('#2c3e50'), alignment=TA_RIGHT)
    sty_b  = ParagraphStyle('db',  fontSize=7.5, fontName='Helvetica-Bold', alignment=TA_RIGHT)
    sty_bl = ParagraphStyle('dbl', fontSize=7.5, fontName='Helvetica-Bold')
    sty_s  = ParagraphStyle('ds',  fontSize=7,   textColor=colors.grey, fontName='Helvetica-BoldOblique')
    sty_sl = ParagraphStyle('dsl', fontSize=7,   textColor=colors.grey, fontName='Helvetica-BoldOblique')

    def fila_num(label, vals, bold=False, gris=False):
        sty_l = sty_bl if bold else (sty_sl if gris else estilos['normal'])
        sty_v = sty_b  if bold else (sty_s  if gris else sty_n)
        return [Paragraph(label, sty_l)] + [Paragraph(_fmt(v), sty_v) for v in vals]

    def fila_titulo(texto_label):
        return [Paragraph(texto_label, ParagraphStyle(
            'dt', fontSize=7.5, fontName='Helvetica-Bold', textColor=VERDE_OSCURO
        ))] + [""] * 5

    # Cabecera
    header = [Paragraph("CONCEPTO", sty_hl)] + [Paragraph(c, sty_h) for c in COLS]

    ing_keys   = ['ing_t1', 'ing_t2', 'ing_t3', 'ing_t4', 'ing_total']
    gast_keys  = ['gast_t1', 'gast_t2', 'gast_t3', 'gast_t4', 'gast_total']
    rend_keys  = ['rend_t1', 'rend_t2', 'rend_t3', 'rend_t4', 'rend_total']

    ing_totals  = [bal.get(k, 0) for k in ing_keys]
    gast_totals = [bal.get(k, 0) for k in gast_keys]
    rend_totals = [bal.get(k, 0) for k in rend_keys]

    filas = [
        header,
        # ── INGRESOS ──────────────────────────────
        fila_titulo("  INGRESOS ÍNTEGROS"),
        fila_num("  Ingresos de explotación",    bal.get('det_ing_explot', [0]*5)),
        fila_num("  TOTAL INGRESOS",             ing_totals,  bold=True),
        # ── GASTOS ────────────────────────────────
        fila_titulo("  GASTOS FISCALMENTE DEDUCIBLES"),
        fila_num("  Compras",                    bal.get('det_compras',    [0]*5)),
        fila_num("  Sueldos y salarios",         bal.get('det_sueldos',    [0]*5)),
        fila_num("  S.S. titular actividad",     bal.get('det_ss_titular', [0]*5)),
        fila_num("  Otros servicios exteriores", bal.get('det_otros_serv', [0]*5)),
        fila_num("  Suma parcial gastos",        bal.get('det_suma_parci', [0]*5), gris=True),
        fila_num("  Gastos difícil justificación (5%)", bal.get('det_gast_dj', [0]*5)),
        fila_num("  TOTAL GASTOS",               gast_totals, bold=True),
        # ── RENDIMIENTO ───────────────────────────
        fila_num("  RENDIMIENTO NETO",           rend_totals, bold=True),
    ]

    # Índices de filas especiales (0-based)
    IDX_ING_TOT  = 3
    IDX_GAST_TOT = 11
    IDX_REND     = 12
    IDX_SUBTIT   = [1, 4]   # títulos de sección
    IDX_GRIS     = [9]      # suma parcial

    col_widths = [W_LAB] + [W_COL] * 5
    t = Table(filas, colWidths=col_widths)

    style = [
        # Cabecera
        ('BACKGROUND',    (0,0),  (-1,0),  VERDE_OSCURO),
        # Títulos de sección
        ('BACKGROUND',    (0,1),  (-1,1),  colors.HexColor('#eaf4fb')),
        ('SPAN',          (0,1),  (-1,1)),
        ('BACKGROUND',    (0,4),  (-1,4),  colors.HexColor('#eaf4fb')),
        ('SPAN',          (0,4),  (-1,4)),
        # Total ingresos
        ('BACKGROUND',    (0,IDX_ING_TOT),  (-1,IDX_ING_TOT),  VERDE_CLARO),
        ('LINEABOVE',     (0,IDX_ING_TOT),  (-1,IDX_ING_TOT),  0.8, VERDE_OSCURO),
        # Suma parcial gris
        ('TEXTCOLOR',     (0,9),  (-1,9),  colors.grey),
        # Total gastos
        ('BACKGROUND',    (0,IDX_GAST_TOT), (-1,IDX_GAST_TOT), VERDE_CLARO),
        ('LINEABOVE',     (0,IDX_GAST_TOT), (-1,IDX_GAST_TOT), 0.8, VERDE_OSCURO),
        # Rendimiento neto
        ('BACKGROUND',    (0,IDX_REND),     (-1,IDX_REND),     colors.HexColor('#fdedec')),
        ('LINEABOVE',     (0,IDX_REND),     (-1,IDX_REND),     1.2, ROJO_SUAVE),
        ('TEXTCOLOR',     (0,IDX_REND),     (-1,IDX_REND),     ROJO_SUAVE),
        # Columna TOTAL (última)
        ('BACKGROUND',    (6,1),  (6,-1),  colors.HexColor('#f8f9fa')),
        # Bordes
        ('BOX',           (0,0),  (-1,-1), 0.5, VERDE_OSCURO),
        ('INNERGRID',     (0,0),  (-1,-1), 0.25, colors.HexColor('#d5d8dc')),
        # Padding compacto
        ('TOPPADDING',    (0,0),  (-1,-1), 3),
        ('BOTTOMPADDING', (0,0),  (-1,-1), 3),
        ('LEFTPADDING',   (0,0),  (-1,-1), 4),
        ('RIGHTPADDING',  (0,0),  (-1,-1), 4),
        ('VALIGN',        (0,0),  (-1,-1), 'MIDDLE'),
        ('ALIGN',         (1,0),  (-1,-1), 'RIGHT'),
    ]
    t.setStyle(TableStyle(style))
    return t


def tabla_resumen_sociedad(iva, estilos, mod115=0.0, mod111=0.0):
    """Resumen de impuestos para Sociedades (sin Mod. 130 — solo 303, 115 y 111)."""
    resultado_iva = iva.get('resultado_iva', 0)
    total         = resultado_iva + mod115 + mod111
    periodo       = iva.get('periodo', '')
    plazo         = PLAZOS.get(periodo, '')

    sty_val = ParagraphStyle('sv', fontSize=9, fontName='Helvetica-Bold', alignment=TA_RIGHT)

    filas = [
        [Paragraph("<b>RESUMEN IMPUESTOS DEL TRIMESTRE</b>",
            ParagraphStyle('ssh', fontSize=9, fontName='Helvetica-Bold', textColor=VERDE_OSCURO)), ""],
        [Paragraph("Modelo 303 — IVA trimestral", estilos['normal']),
         Paragraph(f"<b>{_fmt(resultado_iva)}</b>", sty_val)],
        [Paragraph("Modelo 115 — Retenciones Alquiler", estilos['normal']),
         Paragraph(f"<b>{_fmt(mod115)}</b>", sty_val)],
        [Paragraph("Modelo 111 — Retenciones Profesionales + Trabajadores", estilos['normal']),
         Paragraph(f"<b>{_fmt(mod111)}</b>", sty_val)],
        [Paragraph("<b>TOTAL A INGRESAR</b>",
            ParagraphStyle('sst', fontSize=10, fontName='Helvetica-Bold', textColor=ROJO_SUAVE)),
         Paragraph(f"<b>{_fmt(total)}</b>",
            ParagraphStyle('sstv', fontSize=11, fontName='Helvetica-Bold', alignment=TA_RIGHT, textColor=ROJO_SUAVE))],
        [Paragraph(f"Plazo de presentación: <b>{plazo}</b>",
            ParagraphStyle('ssp', fontSize=7.5, textColor=colors.grey)), ""],
    ]

    t = Table(filas, colWidths=[13*cm, 5*cm])
    t.setStyle(TableStyle([
        ('SPAN',          (0,0), (1,0)),
        ('SPAN',          (0,5), (1,5)),
        ('BACKGROUND',    (0,0), (-1,0), colors.HexColor('#eaf4fb')),
        ('LINEABOVE',     (0,4), (-1,4), 1.5, ROJO_SUAVE),
        ('BACKGROUND',    (0,4), (-1,4), colors.HexColor('#fdedec')),
        ('BOX',           (0,0), (-1,-1), 1, VERDE_OSCURO),
        ('INNERGRID',     (0,1), (-1,3), 0.25, colors.HexColor('#d5d8dc')),
        ('TOPPADDING',    (0,0), (-1,-1), 4),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
        ('LEFTPADDING',   (0,0), (-1,-1), 8),
        ('RIGHTPADDING',  (0,0), (-1,-1), 8),
        ('ALIGN',         (1,0), (-1,-1), 'RIGHT'),
        ('VALIGN',        (0,0), (-1,-1), 'MIDDLE'),
    ]))
    return t


def elementos_facturas_detalle(facturas_data, estilos):
    """Devuelve lista de Flowables con el detalle de facturas agrupado por cuenta."""
    cuentas    = facturas_data['cuentas']
    tiene_irpf = facturas_data['tiene_irpf']

    # ── Estilos internos ─────────────────────────────────────────────────────
    _hd  = lambda a: ParagraphStyle(a, fontSize=7.5, textColor=BLANCO,       fontName='Helvetica-Bold', alignment=TA_CENTER)
    _hdl = lambda a: ParagraphStyle(a, fontSize=7.5, textColor=BLANCO,       fontName='Helvetica-Bold')
    _n   = lambda a: ParagraphStyle(a, fontSize=7,   textColor=colors.HexColor('#2c3e50'), alignment=TA_RIGHT)
    _nl  = lambda a: ParagraphStyle(a, fontSize=7,   textColor=colors.HexColor('#2c3e50'))
    _b   = lambda a: ParagraphStyle(a, fontSize=7,   fontName='Helvetica-Bold', alignment=TA_RIGHT,  textColor=VERDE_OSCURO)
    _bl  = lambda a: ParagraphStyle(a, fontSize=7,   fontName='Helvetica-Bold', textColor=VERDE_OSCURO)
    _gr  = lambda a: ParagraphStyle(a, fontSize=7.5, fontName='Helvetica-Bold', alignment=TA_RIGHT,  textColor=ROJO_SUAVE)
    _grl = lambda a: ParagraphStyle(a, fontSize=7.5, fontName='Helvetica-Bold', textColor=ROJO_SUAVE)

    AZUL_CTA = colors.HexColor('#1f618d')   # cabecera de cuenta

    if tiene_irpf:
        col_w = [2.0*cm, 3.8*cm, 3.6*cm, 2.6*cm, 2.4*cm, 3.6*cm]
        def _hrow():
            return [Paragraph("FECHA",     _hdl('fh1')),
                    Paragraph("Nº FACTURA", _hdl('fh2')),
                    Paragraph("BASE IMP.",  _hd('fh3')),
                    Paragraph("IVA",        _hd('fh4')),
                    Paragraph("RET. IRPF",  _hd('fh5')),
                    Paragraph("TOTAL",      _hd('fh6'))]
        def _frow(f):
            return [Paragraph(f['fecha'],                  _nl('fn1')),
                    Paragraph(f['referencia'],              _nl('fn2')),
                    Paragraph(_fmt(f['base']),              _n('fn3')),
                    Paragraph(_fmt(f['iva']),               _n('fn4')),
                    Paragraph(_fmt(f['irpf']) if f['irpf'] else "—", _n('fn5')),
                    Paragraph(_fmt(f['total']),             _n('fn6'))]
        def _trow(c):
            return [Paragraph(f"TOTAL", _bl('ft1')),
                    Paragraph("", _nl('ft2')),
                    Paragraph(_fmt(c['total_base']),  _b('ft3')),
                    Paragraph(_fmt(c['total_iva']),   _b('ft4')),
                    Paragraph(_fmt(c['total_irpf']) if c['total_irpf'] else "—", _b('ft5')),
                    Paragraph(_fmt(c['total']),       _b('ft6'))]
        def _grow(d):
            return [Paragraph("TOTAL GENERAL",          _grl('fg1')),
                    Paragraph("", _nl('fg2')),
                    Paragraph(_fmt(d['total_base']),    _gr('fg3')),
                    Paragraph(_fmt(d['total_iva']),     _gr('fg4')),
                    Paragraph(_fmt(d['total_irpf']),    _gr('fg5')),
                    Paragraph(_fmt(d['total']),         _gr('fg6'))]
        nc = 6
    else:
        col_w = [2.0*cm, 5.0*cm, 3.8*cm, 3.2*cm, 4.0*cm]
        def _hrow():
            return [Paragraph("FECHA",      _hdl('fh1')),
                    Paragraph("Nº FACTURA", _hdl('fh2')),
                    Paragraph("BASE IMP.",  _hd('fh3')),
                    Paragraph("IVA",        _hd('fh4')),
                    Paragraph("TOTAL",      _hd('fh5'))]
        def _frow(f):
            return [Paragraph(f['fecha'],      _nl('fn1')),
                    Paragraph(f['referencia'], _nl('fn2')),
                    Paragraph(_fmt(f['base']), _n('fn3')),
                    Paragraph(_fmt(f['iva']),  _n('fn4')),
                    Paragraph(_fmt(f['total']),_n('fn5'))]
        def _trow(c):
            return [Paragraph("TOTAL",          _bl('ft1')),
                    Paragraph("", _nl('ft2')),
                    Paragraph(_fmt(c['total_base']), _b('ft3')),
                    Paragraph(_fmt(c['total_iva']),  _b('ft4')),
                    Paragraph(_fmt(c['total']),      _b('ft5'))]
        def _grow(d):
            return [Paragraph("TOTAL GENERAL",      _grl('fg1')),
                    Paragraph("", _nl('fg2')),
                    Paragraph(_fmt(d['total_base']), _gr('fg3')),
                    Paragraph(_fmt(d['total_iva']),  _gr('fg4')),
                    Paragraph(_fmt(d['total']),      _gr('fg5'))]
        nc = 5

    # ── Tabla de cabecera de columnas (se repetiría si usáramos repeatRows) ──
    BASE_STYLE = [
        ('BOX',           (0,0), (-1,-1), 0.5, VERDE_OSCURO),
        ('INNERGRID',     (0,0), (-1,-1), 0.25, colors.HexColor('#d5d8dc')),
        ('TOPPADDING',    (0,0), (-1,-1), 2),
        ('BOTTOMPADDING', (0,0), (-1,-1), 2),
        ('LEFTPADDING',   (0,0), (-1,-1), 4),
        ('RIGHTPADDING',  (0,0), (-1,-1), 4),
        ('VALIGN',        (0,0), (-1,-1), 'MIDDLE'),
    ]

    elementos = []

    # ── Un bloque por cada cuenta ─────────────────────────────────────────────
    for cuenta in cuentas:
        filas   = []
        estilos_t = list(BASE_STYLE)

        # Fila 0: cabecera de columnas
        filas.append(_hrow())
        estilos_t.append(('BACKGROUND', (0,0), (-1,0), VERDE_OSCURO))

        # Fila 1: nombre del cliente/proveedor
        nombre_cif = f"  {cuenta['nombre']}   CIF: {cuenta['cif']}"
        filas.append([Paragraph(nombre_cif,
            ParagraphStyle('cn', fontSize=7.5, fontName='Helvetica-Bold', textColor=BLANCO)
        )] + [""] * (nc - 1))
        estilos_t += [
            ('BACKGROUND', (0,1), (-1,1), AZUL_CTA),
            ('SPAN',       (0,1), (-1,1)),
        ]

        # Filas de facturas
        for fra in cuenta['facturas']:
            filas.append(_frow(fra))
        # Alternado gris en filas pares de facturas
        for k in range(len(cuenta['facturas'])):
            if k % 2 == 1:
                estilos_t.append(('BACKGROUND', (0, 2+k), (-1, 2+k), GRIS_FILA))

        # Fila de total de cuenta
        idx_tot = len(filas)
        filas.append(_trow(cuenta))
        estilos_t += [
            ('BACKGROUND', (0, idx_tot), (-1, idx_tot), VERDE_CLARO),
            ('LINEABOVE',  (0, idx_tot), (-1, idx_tot), 0.8, VERDE_OSCURO),
        ]

        t = Table(filas, colWidths=col_w)
        t.setStyle(TableStyle(estilos_t))
        elementos.append(KeepTogether([t, Spacer(1, 4)]))

    # ── Total general ─────────────────────────────────────────────────────────
    filas_gen   = [_grow(facturas_data)]
    estilos_gen = list(BASE_STYLE) + [
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#fdedec')),
        ('LINEABOVE',  (0,0), (-1,0), 1.2, ROJO_SUAVE),
    ]
    tg = Table(filas_gen, colWidths=col_w)
    tg.setStyle(TableStyle(estilos_gen))
    elementos.append(tg)

    return elementos


def pie_pagina(estilos):
    nota = "Datos obtenidos de los documentos facilitados por el cliente."
    return Paragraph(nota, estilos['nota'])


class _CanvasPaginado(rl_canvas.Canvas):
    """Canvas con numeración automática 'Pág. X / Y' en el pie de cada página."""

    def __init__(self, *args, **kwargs):
        rl_canvas.Canvas.__init__(self, *args, **kwargs)
        self._saved_states = []

    def showPage(self):
        self._saved_states.append(dict(self.__dict__))
        self._startPage()

    def save(self):
        total = len(self._saved_states)
        for state in self._saved_states:
            self.__dict__.update(state)
            self._dibujar_num_pagina(total)
            rl_canvas.Canvas.showPage(self)
        rl_canvas.Canvas.save(self)

    def _dibujar_num_pagina(self, total):
        pag = self._pageNumber
        self.saveState()
        self.setFont('Helvetica', 7)
        self.setFillColor(colors.grey)
        self.drawRightString(
            A4[0] - 1.2 * cm,
            0.55 * cm,
            f"Pág. {pag} / {total}"
        )
        self.restoreState()


def generar_informe(ruta_balance, ruta_iva, ruta_salida=None,
                    mod115=0.0, mod111=0.0, ampliado=False, sociedad=False,
                    reduccion_irpf=None,
                    ruta_emitidas=None, ruta_recibidas=None):
    """Función principal: extrae, calcula y genera el PDF."""
    print("Leyendo documentos...")
    iva = extraer_iva(ruta_iva)

    if sociedad:
        bal  = {}   # No se necesita balance para sociedades
        irpf = {}
    else:
        bal  = extraer_balance(ruta_balance)
        irpf = calcular_irpf(bal, iva, reduccion_manual=reduccion_irpf)

    # Nombre de salida automático
    if not ruta_salida:
        cod       = bal.get('codigo', iva.get('nif', '00'))
        periodo   = iva.get('periodo', 'XT')
        ejercicio = iva.get('ejercicio', '2026')
        sufijo    = "_SOC" if sociedad else ""
        ruta_salida = f"informe_{cod}_{ejercicio}_{periodo}{sufijo}.pdf"

    estilos = crear_estilos()
    doc = SimpleDocTemplate(
        ruta_salida,
        pagesize=A4,
        leftMargin=1.2*cm, rightMargin=1.2*cm,
        topMargin=1.0*cm,  bottomMargin=1.0*cm,
    )
    story = []

    # ── Cabecera y datos del cliente (comunes a ambos modos) ──────────────────
    story.append(cabecera_asesoria(ASESORIA, estilos))
    story.append(HRFlowable(width="100%", thickness=1.5, color=VERDE_OSCURO, spaceAfter=5))
    story.append(bloque_cliente(bal, iva, estilos))
    story.append(Spacer(1, 6))

    # ── Sección IVA (común) ───────────────────────────────────────────────────
    story.append(KeepTogether([
        encabezado_seccion("IMPUESTO SOBRE EL VALOR AÑADIDO (IVA) — MODELO 303"),
        Spacer(1, 3),
        tabla_iva(iva, estilos),
        Spacer(1, 3),
        Paragraph(
            "El IVA devengado es el cobrado a clientes; el IVA deducible es el pagado en compras y gastos. "
            "La diferencia es la cantidad a ingresar a Hacienda.",
            estilos['nota']
        ),
        Spacer(1, 7),
    ]))

    if sociedad:
        # ── MODO SOCIEDAD: solo IVA + resumen reducido ────────────────────────
        story.append(KeepTogether([
            encabezado_seccion("RESUMEN IMPUESTOS DEL TRIMESTRE"),
            Spacer(1, 3),
            tabla_resumen_sociedad(iva, estilos, mod115=mod115, mod111=mod111),
            Spacer(1, 7),
        ]))

    else:
        # ── MODO AUTÓNOMO: IRPF + balance + resumen completo ─────────────────
        multi = len(bal.get('actividades', [])) > 1
        nota_irpf = Paragraph(
            "El pago fraccionado equivale al 20% del rendimiento neto acumulado "
            "(suma de todas las actividades), descontando trimestres anteriores. "
            "Se deducirá de la cuota final de la Renta.",
            estilos['nota']
        )
        if multi:
            story.append(encabezado_seccion("IRPF — PAGO FRACCIONADO TRIMESTRAL (MODELO 130)"))
            story.append(Spacer(1, 3))
            story.extend(elementos_irpf_multiactividad(bal, irpf, estilos))
            story.append(Spacer(1, 3))
            story.append(nota_irpf)
            story.append(Spacer(1, 7))
        else:
            story.append(KeepTogether([
                encabezado_seccion("IRPF — PAGO FRACCIONADO TRIMESTRAL (MODELO 130)"),
                Spacer(1, 3),
                tabla_irpf(bal, irpf, estilos),
                Spacer(1, 3),
                nota_irpf,
                Spacer(1, 7),
            ]))

        story.append(KeepTogether([
            encabezado_seccion("EVOLUCIÓN DE RESULTADOS POR TRIMESTRE — EJERCICIO " + bal.get('ejercicio', '')),
            Spacer(1, 3),
            tabla_balance_trimestral(bal, estilos),
            Spacer(1, 7),
        ]))

        if ampliado:
            story.append(KeepTogether([
                encabezado_seccion("DETALLE DE INGRESOS Y GASTOS — SEGÚN BALANCE"),
                Spacer(1, 3),
                tabla_detalle_ampliado(bal, estilos),
                Spacer(1, 7),
            ]))

        story.append(KeepTogether([
            encabezado_seccion("RESUMEN IMPUESTOS DEL TRIMESTRE"),
            Spacer(1, 3),
            tabla_resumen_pago(iva, irpf, estilos, mod115=mod115, mod111=mod111),
            Spacer(1, 7),
        ]))

    # ── DETALLE DE FACTURAS (opcional, página nueva) ──────────────────────────
    hay_facturas = (
        (ruta_emitidas  and os.path.exists(ruta_emitidas)) or
        (ruta_recibidas and os.path.exists(ruta_recibidas))
    )
    if hay_facturas:
        story.append(PageBreak())

    if ruta_emitidas and os.path.exists(ruta_emitidas):
        print("  Procesando facturas emitidas...")
        fem = extraer_facturas(ruta_emitidas)
        story.append(KeepTogether([
            encabezado_seccion("FACTURAS EMITIDAS — DETALLE POR CLIENTE"),
            Spacer(1, 4),
        ]))
        story.extend(elementos_facturas_detalle(fem, estilos))
        story.append(Spacer(1, 10))
    elif ruta_emitidas:
        print(f"  ⚠  No se encontró el archivo: {ruta_emitidas}")

    if ruta_recibidas and os.path.exists(ruta_recibidas):
        print("  Procesando facturas recibidas...")
        frec = extraer_facturas(ruta_recibidas)
        story.append(KeepTogether([
            encabezado_seccion("FACTURAS RECIBIDAS — DETALLE POR PROVEEDOR"),
            Spacer(1, 4),
        ]))
        story.extend(elementos_facturas_detalle(frec, estilos))
        story.append(Spacer(1, 7))
    elif ruta_recibidas:
        print(f"  ⚠  No se encontró el archivo: {ruta_recibidas}")

    # Pie (común)
    story.append(HRFlowable(width="100%", thickness=0.5, color=colors.grey, spaceBefore=2, spaceAfter=3))
    story.append(pie_pagina(estilos))

    doc.build(story, canvasmaker=_CanvasPaginado)
    print(f"Informe generado: {ruta_salida}")
    return ruta_salida


# ──────────────────────────────────────────────
# PUNTO DE ENTRADA
# ──────────────────────────────────────────────
def _pedir_importe(mensaje):
    """Pide un importe al usuario con validación. Acepta 0."""
    while True:
        valor = input(mensaje).strip()
        if valor == "" or valor == "0":
            return 0.0
        # Aceptar formato español (1.234,56) o inglés (1234.56)
        try:
            return float(valor.replace('.', '').replace(',', '.'))
        except ValueError:
            print("  ❌ Formato no válido. Introduzca un número (ej: 250,00) o pulse Enter para 0,00.")


def _preguntar_sn(pregunta):
    """Pregunta S/N y devuelve True si S."""
    while True:
        resp = input(pregunta).strip().upper()
        if resp in ('S', 'N', ''):
            return resp == 'S'
        print("  Por favor introduzca S o N.")


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Uso: python generar_informe_fiscal.py BALANCE.pdf IVA.pdf [salida.pdf]")
        sys.exit(1)

    balance_pdf = sys.argv[1]
    iva_pdf     = sys.argv[2]
    salida      = sys.argv[3] if len(sys.argv) > 3 else None

    print()
    print("═" * 56)
    print("    GENERADOR DE INFORME FISCAL — GES10 Asesores")
    print("═" * 56)
    print("  *** CARGAR EN LA CARPETA BALANCE.PDF e IVA.PDF ***")
    print("═" * 56)
    print()

    # ── 1. ¿Sociedades o Autónomo? ────────────────────────
    sociedad = _preguntar_sn("  ¿SOCIEDADES? [S/N]: ")
    print()

    # ── 2. Informe ampliado (solo para Autónomos) ─────────
    ampliado       = False
    reduccion_irpf = None

    if not sociedad:
        ampliado = _preguntar_sn("  ¿INFORME AMPLIADO (detalle ingresos/gastos)? [S/N]: ")
        print()

        # ── 3. Reducción Art. 110.3.c ─────────────────────
        print("─" * 56)
        print("  ART. 110.3.c RIRPF — REDUCCIÓN PAGO FRACCIONADO")
        print("─" * 56)
        print("   Rendimiento neto acumulado   │  Reducción")
        print("   Hasta 9.000 €                │   100,00 €")
        print("   De 9.001 € a 10.000 €        │    75,00 €")
        print("   De 10.001 € a 11.000 €       │    50,00 €")
        print("   De 11.001 € a 12.000 €       │    25,00 €")
        print("   Más de 12.000 €              │     0,00 €")
        print("─" * 56)
        # Pre-calcular reducción automática
        try:
            _bal_prev = extraer_balance(balance_pdf)
            _iva_prev = extraer_iva(iva_pdf)
            _irpf_prev = calcular_irpf(_bal_prev, _iva_prev)
            rend_acum_prev = _irpf_prev['acumulado']
            reduc_auto_prev = _irpf_prev['reduc_auto']
            print(f"  Rend. neto acumulado: {rend_acum_prev:,.2f} €".replace(',', 'X').replace('.', ',').replace('X', '.'))
            print(f"  Reducción calculada automáticamente: {reduc_auto_prev:,.2f} €".replace(',', 'X').replace('.', ',').replace('X', '.'))
        except Exception:
            reduc_auto_prev = 0.0
            print("  (No se pudo pre-calcular la reducción automática)")
        print()

        while True:
            entrada = input(
                f"  Reducción a aplicar (Enter = {reduc_auto_prev:,.2f} €, o introduzca el importe): "
                .replace(',', 'X').replace('.', ',').replace('X', '.')
            ).strip()
            if entrada == "":
                reduccion_irpf = reduc_auto_prev
                break
            try:
                reduccion_irpf = float(entrada.replace('.', '').replace(',', '.'))
                break
            except ValueError:
                print("  ❌ Formato no válido. Introduzca un número (ej: 25,00) o pulse Enter.")
        print()

    # ── 4. Detalle de facturas ────────────────────────────
    ruta_emitidas  = None
    ruta_recibidas = None
    detalle_facturas = _preguntar_sn("  ¿DETALLE FACTURAS (EMITIDAS y RECIBIDAS)? [S/N]: ")
    print()
    if detalle_facturas:
        directorio = os.path.dirname(os.path.abspath(balance_pdf))
        ruta_emitidas  = os.path.join(directorio, "EMITIDAS.pdf")
        ruta_recibidas = os.path.join(directorio, "RECIBIDAS.pdf")
        if not os.path.exists(ruta_emitidas):
            print(f"  ⚠  EMITIDAS.pdf no encontrado en {directorio}")
            ruta_emitidas = None
        if not os.path.exists(ruta_recibidas):
            print(f"  ⚠  RECIBIDAS.pdf no encontrado en {directorio}")
            ruta_recibidas = None
        print()

    # ── 5. Importes adicionales ───────────────────────────
    print("─" * 56)
    print("  IMPORTES ADICIONALES (pulse Enter para 0,00)")
    print("─" * 56)
    mod115 = _pedir_importe("  Mod. 115 - Retenciones Alquiler:                    ")
    mod111 = _pedir_importe("  Mod. 111 - Retenciones Profesionales/Trabajadores:   ")
    print("─" * 56)
    print()

    generar_informe(
        balance_pdf, iva_pdf, salida,
        mod115=mod115, mod111=mod111,
        ampliado=ampliado, sociedad=sociedad,
        reduccion_irpf=reduccion_irpf,
        ruta_emitidas=ruta_emitidas,
        ruta_recibidas=ruta_recibidas,
    )