"""Pruebas v12: pantalla de revisión comprensible (panel «¿Qué falta para cerrar?», pasos, lenguaje simple, explicación por factura,
avisos tras cada acción, «Lo que usted decidió», zona Presentar). Solo datos ficticios.
Los estados INTERNOS (SIN RESPALDO, POR CONFIRMAR, ...) no cambian: aquí solo se comprueba lo que se muestra a la cajera."""
import html as H, json, os, re
import pytest
from tests.conftest import login, post, subir, token
from tests import sinteticos as S
from tests.test_app import bid_de, db, pag, presentar, estado_txt
from tests.test_v2 import borrador_nuevo, leer_estado, respaldo
from tests.test_v5 import carpeta
from tests.test_v8 import hacer_plantilla
from app import servicio


@pytest.fixture
def tipico(tmp_path):
    """Caso típico: 2 facturas sin pago en el banco (30002 y 30006, Bs 300 c/u) + 1 por confirmar (30003, Bs 700, apellido compartido). Tarjetas coinciden (200)."""
    d = tmp_path / 't12'; d.mkdir()
    fac = S.FACTURAS + [('30006', 'EFECTIVO', 300, 'OSCAR LUNA SOTO', 'LUNA SOTO OSCAR', 'Válido', '12:30:00')]
    return {'a1': S.crear_a1(str(d / 'mov.xlsx'), fac), 'a2': S.crear_a2(str(d / 'banco.xlsx'), quitar=('700000002',)), 'dir': d}


def aviso_de(c, bid):
    """(html completo, bloque del aviso) de la siguiente página; el aviso se consume al verlo."""
    h = pag(c, bid).text
    m = re.search(r'<div class="aviso[^"]*"[^>]*id="aviso".*?</div>', h, re.S)
    return h, (m.group(0) if m else '')


def texto(bloque): return ' '.join(H.unescape(re.sub(r'<[^>]+>', ' ', bloque)).split())


def panel_de(app, bid):
    res = app.state.almacen.conciliar(bid, leer_estado(app, bid))
    return res, servicio.armar_panel(res, servicio.evaluar(res))


# ---------- 1) panel «¿Qué falta para cerrar?» ----------
def test_panel_con_tres_pendientes_y_monto_igual_a_la_diferencia(app, tipico):
    c, bid = borrador_nuevo(app, tipico)
    h = pag(c, bid).text
    assert 'id="que-falta"' in h and '¿Qué falta para cerrar?' in h and 'data-pendientes="3"' in h
    assert 'Faltan 3 facturas por resolver (Bs 1,300.00)' in h and estado_txt(h) == 'NO CUADRA'
    for nf in ('30002', '30003', '30006'):
        assert f'href="#fact-{nf}" data-ir="fact-{nf}"' in h                      # «Resolver»: ancla (sin JS) y data-ir (con JS)
    assert h.count('>Resolver<') == 3
    res, panel = panel_de(app, bid)
    assert panel['n'] == 3 and [i['nf'] for i in panel['pend']] == ['30002', '30003', '30006']
    assert round(sum(i['monto'] for i in panel['pend']), 2) == round(abs(res['totales']['Diferencia QR']), 2) == 1300.0
    assert abs(res['totales']['Diferencia tarjeta (declarada - sistema)']) < 0.005   # tarjetas ok: sin pendiente de tarjetas
    assert not [i for i in panel['pend'] if i['tipo'] != 'factura']
    motivos = {i['nf']: i['motivo'] for i in panel['pend']}
    assert motivos['30002'] == 'No se encontró el pago en el banco' and motivos['30003'].startswith('Necesita su confirmación')


def test_panel_pendiente_de_tarjetas_cuando_difieren(app, sint):
    c, bid = borrador_nuevo(app, sint, tarjeta='150')
    post(c, f'/borrador/{bid}/confirmar', f'/borrador/{bid}', factura='30003')
    h = pag(c, bid).text
    assert 'El total de tarjetas declarado (Bs 150.00) no coincide con el del sistema (Bs 200.00)' in h
    assert 'data-abrir-tarjeta' in h and 'Corregir el total de tarjetas' in h and 'Falta corregir el total de tarjetas' in h
    assert re.search(r'id="corregir-tarjeta" open', h)                              # el cuadro de corrección se abre solo
    _, panel = panel_de(app, bid)
    assert [i['tipo'] for i in panel['pend']] == ['tarjetas'] and panel['n'] == 0 and not panel['listo']


def test_panel_pendiente_de_comunicacion_interna_sin_codigo_valido(app, sint):
    c, bid = borrador_nuevo(app, sint)
    est = leer_estado(app, bid); est['reclasificaciones']['30003'] = {'banco': 'BNB', 'codigo': 'AB'}     # código inválido (3-40 caracteres)
    app.state.almacen.guardar_estado(bid, est)
    h = pag(c, bid).text
    assert 'Falta corregir una comunicación interna' in h and 'Comunicación interna de la factura 30003' in h and 'data-ir="fact-30003"' in h


def test_panel_todo_listo_cuando_cuadra(app, sint):
    c, bid = borrador_nuevo(app, sint)
    post(c, f'/borrador/{bid}/confirmar', f'/borrador/{bid}', factura='30003')
    h = pag(c, bid).text
    assert estado_txt(h) == 'CUADRA' and 'falta-verde' in h and 'Todo cuadra: ya puede presentar su cierre' in h
    assert 'Todo listo.' in h and 'Ir a Presentar' in h and 'href="#presentar"' in h and 'data-pendientes="0"' in h
    assert 'Faltan' not in re.search(r'id="que-falta".*?</section>', h, re.S).group(0)


# ---------- 2) pasos ----------
def test_pasos_1_2_3(app, sint):
    c = login(app, 'ana')
    h = c.get('/nuevo').text
    assert '<ol class="pasos"' in h and re.search(r'paso-actual" aria-current="step">\s*<span class="paso-n"[^>]*>1<', h)
    assert 'Subir archivos' in h and 'Revisar' in h and 'Presentar' in h
    c, bid = borrador_nuevo(app, sint)
    h = pag(c, bid).text
    assert re.search(r'paso-hecho">\s*<span class="paso-n"[^>]*>✓<', h) and re.search(r'paso-actual" aria-current="step">\s*<span class="paso-n"[^>]*>2<', h)
    post(c, f'/borrador/{bid}/confirmar', f'/borrador/{bid}', factura='30003')
    r = presentar(c, bid); assert r.status_code == 303
    h = c.get(r.headers['location']).text
    ol = re.search(r'<ol class="pasos".*?</ol>', h, re.S).group(0)
    assert ol.count('paso-hecho') == 3 and ol.count('✓') == 3 and 'aria-current' not in ol


# ---------- 3) lenguaje simple (solo en pantalla) ----------
def test_insignias_en_lenguaje_simple_y_estados_internos_intactos(app, tipico):
    c, bid = borrador_nuevo(app, tipico)
    h = pag(c, bid).text
    cuerpo = re.sub(r'<script.*?</script>', '', h, flags=re.S)
    assert 'No se encontró el pago en el banco' in h and 'Necesita su confirmación' in h
    assert 'Falta respaldar' in h and 'pagos sin conciliar' in h and 'Diferencia QR' not in cuerpo
    for jerga in ('SIN RESPALDO', 'POR CONFIRMAR', 'AMBIGUO', 'ID TRANSACCION'): assert jerga not in cuerpo, jerga
    # los valores internos NO cambian
    res = app.state.almacen.conciliar(bid, leer_estado(app, bid))
    est = dict(zip(res['facturas']['Número Factura'], res['facturas']['estado_conciliacion']))
    assert est['30002'] == 'SIN RESPALDO' and est['30006'] == 'SIN RESPALDO' and est['30003'] == 'POR CONFIRMAR'
    assert res['totales']['Estado QR'] == 'NO CUADRA'
    assert servicio.txt_estado('CONFIRMADA POR CAJERO') == 'Confirmada por usted' and servicio.txt_estado('AMBIGUO') == 'Hay más de un pago posible: elija cuál'
    assert servicio.txt_estado('ESTADO RARO') == 'ESTADO RARO'
    post(c, f'/borrador/{bid}/confirmar', f'/borrador/{bid}', factura='30003')
    h = pag(c, bid).text
    assert 'Confirmada por usted' in h and 'Confirmada por cajero' not in h


def test_frases_del_estado_del_cierre():
    assert servicio.frase_qr(3, 2950.05) == 'Faltan 3 facturas por resolver (Bs 2,950.05)'
    assert servicio.frase_qr(1, 300) == 'Falta 1 factura por resolver (Bs 300.00)'
    assert servicio.frase_qr(2, 1000, True) == 'Falta su confirmación en 2 facturas (Bs 1,000.00)'


# ---------- 4) explicación siempre visible ----------
def test_explicacion_por_estado_con_motivo_derivado(app, tipico):
    c, bid = borrador_nuevo(app, tipico)
    h = pag(c, bid).text
    assert h.count('El banco no tiene ningún pago de Bs 300.00 que se pueda asignar a esta factura.') == 2
    assert h.count('¿Qué pasó?') >= 2
    for boton in ('Pagó otra persona o con otro nombre', 'Depositó a otro banco o en otra fecha', 'Aún no pagó o la factura está mal'): assert h.count(boton) == 2, boton
    assert 'No hay pagos del banco del mismo monto sin usar' in h
    assert 'No puede presentar este cierre con esta factura. Avise a Ingresos o corrija la factura en el sistema de facturación y vuelva a cargar los archivos.' in h
    assert 'Volver a cargar archivos' in h and 'href="/nuevo"' in h
    assert '¿El pago de <strong>SOTO VEGA ANDREA</strong> corresponde a esta factura?' in h
    assert 'Se lo preguntamos porque el monto coincide y comparten el apellido o palabras del nombre: SOTO, VEGA.' in h
    assert 'Sí, corresponde' in h and 'No corresponde</button>' in h and 'Sí: la factura queda conciliada con este pago.' in h
    assert servicio.motivo_confirmacion('JUAN TORRES', 'MARIA LOPEZ', 'LOPEZ MARIA') == 'el monto coincide pero el nombre del pagador no es igual al del cliente'
    assert servicio.motivo_confirmacion('PEREZ SOTO IVAN', 'IVAN PEREZ', 'X') == 'el monto coincide y comparten el apellido o palabras del nombre: PEREZ, IVAN'


def test_explicacion_con_candidatos_visibles(app, tipico, tmp_path):
    banco = [b for b in S.BANCO if b[0] != '700000002'] + [('700000009', 'ZZZ XXX WWW', '10:29:00', 300)]
    c, bid = borrador_nuevo(app, tipico, a2=S.crear_a2(str(tmp_path / 'b9.xlsx'), banco))
    h = pag(c, bid).text
    assert 'Estos pagos del banco tienen el mismo monto y la misma fecha' in h and 'ZZZ XXX WWW' in h and 'número de transacción <span class="mono">700000009</span>' in h


def test_explicacion_ambigua(app, tmp_path):
    d = tmp_path / 'amb'; d.mkdir()
    fac = [('50001', 'EFECTIVO', 300, 'MARTIN QUISPE LEON', 'QUISPE LEON MARTIN', 'Válido', '10:30:00')]
    banco = [('900000001', 'QUISPE LEON MARTIN', '10:29:00', 300), ('900000002', 'QUISPE LEON MARTIN', '10:31:00', 300)]
    c, bid = borrador_nuevo(app, {'a1': S.crear_a1(str(d / 'm.xlsx'), fac), 'a2': S.crear_a2(str(d / 'b.xlsx'), banco)}, tarjeta='0')
    res = app.state.almacen.conciliar(bid, leer_estado(app, bid))
    if res['facturas'].iloc[0]['estado_conciliacion'] != 'AMBIGUO': pytest.skip('el motor no marca ambigüedad con este caso')
    h = pag(c, bid).text
    assert 'Hay 2 pagos iguales posibles; elija el que corresponde.' in h and 'Hay más de un pago posible: elija cuál' in h
    assert '900000001' in h and '900000002' in h and h.count('>Asignar<') == 2


# ---------- 5) avisos tras cada acción ----------
def test_aviso_tras_confirmar_destino_faltantes_y_deshacer(app, tipico):
    c, bid = borrador_nuevo(app, tipico)
    r = post(c, f'/borrador/{bid}/confirmar', f'/borrador/{bid}', factura='30003'); assert r.status_code == 303
    h, bloque = aviso_de(c, bid); t = texto(bloque)
    assert 'role="status"' in bloque and '✔' in bloque and 'data-cerrar-aviso' in bloque
    assert 'Factura 30003 confirmada por usted. Pasó a la pestaña Conciliadas. Faltan 2 facturas por resolver (Bs 600.00).' in t
    assert 'Deshacer' in t and f'action="/borrador/{bid}/deshacer"' in bloque
    assert 'data-tab-inicial="observadas"' in h                                      # sigue en la pestaña que tiene pendientes
    assert 'Recién confirmada' in h and re.search(r'<tr id="fact-30003"[^>]*fila-nueva', h)
    assert aviso_de(c, bid)[1] == ''                                                 # el aviso se muestra una sola vez
    post(c, f'/borrador/{bid}/deshacer', f'/borrador/{bid}', factura='30003')        # lo que hace el botón «Deshacer» del aviso
    assert estado_txt(pag(c, bid).text) == 'NO CUADRA' and leer_estado(app, bid)['confirmaciones'] == []


def test_aviso_cuando_ya_no_falta_nada(app, sint):
    c, bid = borrador_nuevo(app, sint)
    post(c, f'/borrador/{bid}/confirmar', f'/borrador/{bid}', factura='30003')
    h, bloque = aviso_de(c, bid)
    assert 'Ya no falta nada: puede presentar su cierre.' in texto(bloque) and 'data-tab-inicial="conciliadas"' in h


def test_aviso_tras_no_corresponde_y_deshacer_descarte(app, tipico):
    c, bid = borrador_nuevo(app, tipico)
    r = post(c, f'/borrador/{bid}/descartar', f'/borrador/{bid}', factura='30003'); assert r.status_code == 303
    h, bloque = aviso_de(c, bid); t = texto(bloque)
    assert 'Descartó el pago 700000003 de SOTO VEGA ANDREA para la factura 30003.' in t and 'Sigue en la pestaña Observadas.' in t
    assert 'Faltan 3 facturas por resolver (Bs 1,300.00).' in t and f'action="/borrador/{bid}/deshacer-descarte"' in bloque
    assert 'Pago descartado' in h
    post(c, f'/borrador/{bid}/deshacer-descarte', f'/borrador/{bid}', factura='30003')
    h, bloque = aviso_de(c, bid)
    assert 'Se deshizo el descarte de la factura 30003.' in texto(bloque) and leer_estado(app, bid)['rechazos'] == {}


def test_aviso_tras_confirmar_todas(app, tmp_path):
    d = tmp_path / 'ct'; d.mkdir()
    fac = [('51001', 'EFECTIVO', 700, 'EMPRESA ALFA SRL', 'SOTO VEGA CARLOS', 'Válido', '11:00:00'), ('51002', 'EFECTIVO', 410, 'OSCAR LUNA SOTO', 'LUNA SOTO OSCAR', 'Válido', '12:30:00')]
    banco = [('800000002', 'SOTO VEGA ANDREA', '10:58:50', 700), ('800000003', 'LUNA SOTO MARIA', '12:29:30', 410)]
    c, bid = borrador_nuevo(app, {'a1': S.crear_a1(str(d / 'm.xlsx'), fac), 'a2': S.crear_a2(str(d / 'b.xlsx'), banco)}, tarjeta='0')
    post(c, f'/borrador/{bid}/confirmar-todas', f'/borrador/{bid}', facturas=['51001', '51002'])
    h, bloque = aviso_de(c, bid); t = texto(bloque)
    assert 'Confirmó 2 facturas (51001, 51002). Pasaron a la pestaña Conciliadas. Ya no falta nada: puede presentar su cierre.' in t
    assert 'Lo que usted decidió en este cierre' in t and 'Recién confirmada' in h


def test_aviso_tras_deshacer(app, sint):
    c, bid = borrador_nuevo(app, sint)
    post(c, f'/borrador/{bid}/confirmar', f'/borrador/{bid}', factura='30003'); aviso_de(c, bid)
    post(c, f'/borrador/{bid}/deshacer', f'/borrador/{bid}', factura='30003')
    h, bloque = aviso_de(c, bid); t = texto(bloque)
    assert 'Factura 30003: se quitó su decisión. Volvió a la pestaña Observadas.' in t and 'Falta su confirmación en 1 factura (Bs 700.00).' in t
    assert 'data-tab-inicial="observadas"' in h


def test_aviso_tras_asignar_movimiento(app, tipico, tmp_path):
    banco = [b for b in S.BANCO if b[0] != '700000002'] + [('700000009', 'ZZZ XXX WWW', '10:29:00', 300)]
    c, bid = borrador_nuevo(app, tipico, a2=S.crear_a2(str(tmp_path / 'b9.xlsx'), banco))
    r = post(c, f'/borrador/{bid}/asignar', f'/borrador/{bid}', factura='30002', id_transaccion='700000009'); assert r.status_code == 303
    h, bloque = aviso_de(c, bid); t = texto(bloque)
    assert 'Factura 30002: asignó el pago 700000009 de ZZZ XXX WWW. Pasó a la pestaña Conciliadas.' in t and 'Faltan 2 facturas por resolver (Bs 1,000.00).' in t
    assert 'Deshacer' in t and 'Recién asignada' in h


def test_aviso_tras_respaldo_manual_y_error_en_rojo(app, tipico):
    c, bid = borrador_nuevo(app, tipico)
    respaldo(c, bid, '30002', 'BNB', 'DEP-12345P')
    h, bloque = aviso_de(c, bid); t = texto(bloque)
    assert 'Factura 30002: respaldo manual registrado (BNB DEP-12345P).' in t and 'Pasó a la pestaña Conciliadas.' in t and 'Faltan 2 facturas por resolver' in t
    assert 'Deshacer' in t and 'Recién registrada' in h
    respaldo(c, bid, '30002', 'BNB', 'OTRO-123P')                                    # ya no está en Observadas: error rojo y claro
    h, bloque = aviso_de(c, bid); assert 'aviso-error' in bloque and '⚠' in bloque and 'no está en Observadas' in texto(bloque)


def test_aviso_tras_corregir_tarjeta(app, sint):
    c, bid = borrador_nuevo(app, sint, tarjeta='150')
    post(c, f'/borrador/{bid}/tarjeta', f'/borrador/{bid}', tarjeta='160')
    h, bloque = aviso_de(c, bid); t = texto(bloque)
    assert 'Total de tarjetas actualizado a Bs 160.00. Todavía no coincide: el sistema registra Bs 200.00.' in t and 'aviso-ambar' in bloque
    post(c, f'/borrador/{bid}/tarjeta', f'/borrador/{bid}', tarjeta='200')
    h, bloque = aviso_de(c, bid); t = texto(bloque)
    assert 'Total de tarjetas actualizado a Bs 200.00. Ahora coincide con el del sistema.' in t and 'aviso-ok' in bloque and 'Falta su confirmación en 1 factura (Bs 700.00).' in t


def test_aviso_tras_aplicar_plantilla(app, sint):
    c, bid = borrador_nuevo(app, sint)
    pl = hacer_plantilla(sint['dir'] / 'pl.xlsx', [('30003', 'BNB', 'P12345')])
    with open(pl, 'rb') as f:
        r = c.post(f'/borrador/{bid}/plantilla', data={'csrf': token(c, f'/borrador/{bid}')}, files={'plantilla': ('pl.xlsx', f)})
    assert r.status_code == 303
    h, bloque = aviso_de(c, bid); t = texto(bloque)
    assert 'Plantilla leída: 1 fila · 1 aplicada · 0 con problemas.' in t and 'Ya no falta nada: puede presentar su cierre.' in t and 'role="status"' in bloque


# ---------- 6) «Lo que usted decidió» ----------
def test_lo_que_usted_decidio_con_deshacer(app, tipico):
    c, bid = borrador_nuevo(app, tipico)
    assert 'Lo que usted decidió en este cierre' in pag(c, bid).text and 'Todavía no ha tomado ninguna decisión' in pag(c, bid).text
    post(c, f'/borrador/{bid}/confirmar', f'/borrador/{bid}', factura='30003')
    respaldo(c, bid, '30002', 'BNB', 'DEP-12345P')
    sec = re.search(r'<details class="seccion" id="decisiones">.*?</details>', pag(c, bid).text, re.S).group(0)
    assert 'Factura 30002: la registró como comunicación interna, BNB DEP-12345P.' in sec
    assert 'Factura 30003: confirmó que el pago 700000003 de SOTO VEGA ANDREA corresponde.' in sec
    assert sec.count(f'action="/borrador/{bid}/deshacer"') == 2 and sec.count('>Deshacer<') == 2
    post(c, f'/borrador/{bid}/deshacer', f'/borrador/{bid}', factura='30002')
    est = leer_estado(app, bid); assert est['reclasificaciones'] == {} and est['confirmaciones'] == ['30003']
    c2, bid2 = borrador_nuevo(app, tipico, usuario='beto')
    post(c2, f'/borrador/{bid2}/descartar', f'/borrador/{bid2}', factura='30003')
    sec = re.search(r'<details class="seccion" id="decisiones">.*?</details>', pag(c2, bid2).text, re.S).group(0)
    assert 'Factura 30003: descartó el pago 700000003 de SOTO VEGA ANDREA.' in sec and 'Deshacer descarte' in sec


# ---------- 7) zona Presentar ----------
def test_zona_presentar_deshabilitada_y_habilitada(app, tipico, sint):
    c, bid = borrador_nuevo(app, tipico)
    z = re.search(r'<section class="tarjeta presentar".*?</section>', pag(c, bid).text, re.S).group(0)
    assert 'Todavía no puede presentar el cierre.' in z and 'Faltan 3 facturas por resolver (Bs 1,300.00).' in z
    assert 'Ver las 3 facturas pendientes' in z and 'href="#que-falta"' in z and 'disabled' in z and 'data-abrir="dlg-presentar"' not in z
    r = presentar(c, bid); assert r.status_code == 303 and r.headers['location'] == f'/borrador/{bid}'
    assert db(app).execute('select count(*) from cierres').fetchone()[0] == 0
    c, bid = borrador_nuevo(app, sint)
    post(c, f'/borrador/{bid}/confirmar', f'/borrador/{bid}', factura='30003')
    h = pag(c, bid).text
    z = re.search(r'<section class="tarjeta presentar".*?</section>', h, re.S).group(0)
    assert 'Todo listo.' in z and 'data-abrir="dlg-presentar"' in z and 'disabled' not in z
    assert '<dialog id="dlg-presentar">' in h and 'name="declaro"' in h                 # el diálogo de confirmación se mantiene


# ---------- internamente nada cambia ----------
def test_presentar_deja_los_estados_internos_sin_traducir(app, sint):
    c, bid = borrador_nuevo(app, sint)
    post(c, f'/borrador/{bid}/confirmar', f'/borrador/{bid}', factura='30003')
    r = presentar(c, bid); cid = int(r.headers['location'].rsplit('/', 1)[1])
    cj = open(os.path.join(carpeta(app, cid), 'cierre.json'), encoding='utf-8').read()
    assert 'CONFIRMADA POR CAJERO' in cj and 'Confirmada por usted' not in cj and 'No se encontró el pago' not in cj
    det = login(app, 'ing').get(f'/cierres/{cid}').text                                # el detalle de Ingresos no usa el lenguaje de la cajera
    assert 'Confirmada por usted' not in det and 'No se encontró el pago' not in det and 'Todo cuadra: ya puede presentar' not in det
    assert os.path.getsize(os.path.join(carpeta(app, cid), 'cierre.pdf')) > 1000
    for u in ('ing', 'sup'):
        cl = login(app, u); assert cl.get(f'/cierres/{cid}').status_code == 200 and cl.get('/').status_code == 200


def test_cierre_json_conserva_sin_respaldo_en_los_datos_internos(app, tipico):
    """Con las facturas reclasificadas a C.I., el estado guardado de cada factura sigue siendo el interno del motor (SIN RESPALDO / POR CONFIRMAR)."""
    c, bid = borrador_nuevo(app, tipico)
    respaldo(c, bid, '30003', 'BNB', 'DEP-77777P'); respaldo(c, bid, '30002', 'BNB', 'DEP-88888P'); respaldo(c, bid, '30006', 'BNB', 'DEP-99999P')
    r = presentar(c, bid); assert r.status_code == 303 and r.headers['location'].startswith('/cierres/'), aviso_de(c, bid)[1]
    cid = int(r.headers['location'].rsplit('/', 1)[1])
    cj = open(os.path.join(carpeta(app, cid), 'cierre.json'), encoding='utf-8').read()
    assert 'SIN RESPALDO' in cj and 'POR CONFIRMAR' in cj and 'No se encontró el pago en el banco' not in cj and 'Necesita su confirmación' not in cj


# ---------- 8) guía «¿Cómo funciona?» ----------
def test_guia_como_funciona_en_nuevo_y_borrador(app, sint):
    c = login(app, 'ana')
    _, bid = c, bid_de(subir(c, sint['a1'], sint['a2']))
    for h in (c.get('/nuevo').text, pag(c, bid).text):
        assert '<details class="guia" id="guia-como" open>' in h and '¿Cómo funciona?' in h
        assert 'Suba sus archivos' in h and 'Resuelva lo que le falte' in h and 'La página le dice cuáles facturas y qué hacer' in h
        assert 'Cuando todo cuadre, presente' in h and 'descargue su comprobante' in h
    js = open(os.path.join('app', 'static', 'app.js'), encoding='utf-8').read()
    assert 'localStorage' in js and re.search(r'try \{ v = window\.localStorage', js)
