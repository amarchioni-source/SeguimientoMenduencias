"""Actualización desde la página web. Corre en el navegador (Pyodide) o en una PC.

El cálculo es el mismo actualizar.py de siempre; acá se agregan la carga manual (faena,
semanas de carga, shipments ya cargados), los controles y la comparación con lo publicado.
"""
import collections, contextlib, datetime as dt, io, json, re, sys
from pathlib import Path

import lector
sys.modules['openpyxl'] = lector  # actualizar.py lee los Excel a través de lector.py
import actualizar as A

# códigos kosher/halak que siempre vienen en el stock y no se siguen en el dashboard
SIN_CONFIG_HABITUAL = {'FD218009', 'FD602502', 'FD602508', 'FD611001', 'FD611007', 'FD612001', 'FD620001', 'FD620008'}
COLUMNAS = ['TIPO', 'GENERICO', 'CODIGO', 'DESCRIPCION', 'camara', 'PED. ORIG', 'FECHA PROD', 'CAJAS', 'kg',
            'Fec. VENC', 'Codbar', 'Retenido', 'Dest Mercad.']
NOMBRE = {'menud': 'Menudencias', 'hgr': 'Huesos, grasa y recorte'}
# De un día al otro, en diciembre de 2026, el stock varió como mucho 14% (menudencias) y 20% (huesos)
MAX_VARIACION = 25
DIAS = A.DIAS


class Problema(Exception):
    """Error que se le muestra tal cual a quien sube los archivos."""


def dm(f):
    return f'{f[8:10]}/{f[5:7]}'


def tn(kg):
    return f'{kg / 1000:,.1f}'.replace(',', 'X').replace('.', ',').replace('X', '.') + ' tn'


# ------------------------------------------------------------ carga manual
def validar_semana_plan(w, p):
    if not re.fullmatch(r'[1-9]|[1-4]\d|5[0-3]', str(w)):
        raise Problema(f'La semana {w} no es válida.')
    ent = lambda v, tope: isinstance(v, int) and not isinstance(v, bool) and 0 <= v <= tope
    if not ent(p.get('total'), 9000) or not ent(p.get('kosher'), 9000) or p['kosher'] > p['total']:
        raise Problema(f'Faena W{w}: revisá el total y el kosher (el kosher no puede ser mayor que el total).')
    if 'dias' in p:
        kd = p.get('kosher_dias', {})
        for d in DIAS[:5]:
            if d not in p['dias'] or d not in kd:
                raise Problema(f'Faena W{w}: completá todos los días de lunes a viernes. Si no hay faena, poné 0.')
        for d, v in p['dias'].items():
            if d not in DIAS or not ent(v, 2000) or not ent(kd.get(d), 2000) or kd[d] > v:
                raise Problema(f'Faena W{w}, {d}: revisá el total y el kosher (el kosher no puede ser mayor que el total).')
        if sum(p['dias'].values()) != p['total'] or sum(kd.values()) != p['kosher']:
            raise Problema(f'Faena W{w}: los días no suman el total de la semana.')


def guardar_plan(cambios):
    if not cambios:
        return
    plan = json.loads(A.PLAN.read_text(encoding='utf-8'))
    for w, p in cambios.items():
        validar_semana_plan(w, p)
        plan[str(w)] = p
    A.PLAN.write_text('{\n' + ',\n'.join(f'  "{w}": ' + json.dumps(p) for w, p in plan.items()) + '\n}\n',
                      encoding='utf-8', newline='\n')


def guardar_excluidos(ships):
    actual = json.loads(A.EXCLUIR.read_text(encoding='utf-8')).get('ships', [])
    if ships is None or list(ships) == actual:
        return
    for n in ships:
        if not re.fullmatch(r'\d{3,6}(-\d{1,3})?', n):
            raise Problema(f'El shipment "{n}" no tiene un número válido (ejemplo: 10269-2).')
    A.EXCLUIR.write_text(json.dumps({'ships': list(ships)}) + '\n', encoding='utf-8', newline='\n')


def normalizar_semanas(sem):
    out = {}
    for nro, w in (sem or {}).items():
        m = re.fullmatch(r'[Ww]?\s*0?([1-9]|[1-4]\d|5[0-3])', str(w).strip())
        if not m or not re.fullmatch(r'\d{3,6}', str(nro).strip()):
            raise Problema(f'Semana de carga no válida: venta "{nro}", semana "{w}". Ejemplo: 10476 y W52.')
        out[str(nro).strip()] = 'W' + m.group(1)
    return out


# ------------------------------------------------------------ controles de los archivos
def leer_stock(ruta):
    try:
        libro = lector.load_workbook(ruta)
    except Exception:
        raise Problema('El archivo de stock no se puede abrir. Tiene que ser un Excel .xlsx sin contraseña.')
    if any('saldos por ventas' in n.lower() for n in libro.sheetnames):
        raise Problema('Los archivos están al revés: en Stock pusiste el Excel de ventas.')
    try:
        filas = A_leer_stock(ruta)
    except StopIteration:
        raise Problema('El archivo de stock no es el informe correcto: no tiene la columna CODIGO. '
                       'Es el "PD_INFORME_STOCK POR VENTAS CON CODBAR".')
    if not filas:
        raise Problema('El archivo de stock está vacío.')
    faltan = [c for c in COLUMNAS if c not in filas[0]]
    if faltan:
        raise Problema('Al archivo de stock le faltan columnas: ' + ', '.join(faltan) + '. Bajá de nuevo el informe completo.')
    for f in filas:
        for c in ('kg', 'CAJAS'):
            if f[c] is not None and not isinstance(f[c], (int, float)):
                raise Problema(f'En el stock hay un valor que no es número en la columna {c}: "{f[c]}" (código {f["CODIGO"]}).')
    return filas


def revisar_ventas(ruta):
    try:
        libro = lector.load_workbook(ruta)
    except Exception:
        raise Problema('El archivo de ventas no se puede abrir. Tiene que ser un Excel .xlsx sin contraseña.')
    faltan = [n for n in ('Saldos por ventas', 'Puertos', 'Shipments') if not any(n.lower() in h.lower() for h in libro.sheetnames)]
    if len(faltan) == 3:
        raise Problema('El archivo de ventas no es el correcto: no tiene las hojas Saldos por ventas, Shipments ni Puertos.')
    if faltan:
        raise Problema('Al archivo de ventas le falta la hoja ' + ' y '.join(faltan) + '. Bajalo de nuevo completo.')
    s = A.leer_saldos(A.hoja(libro, 'Saldos por ventas'))
    if len({x['venta'] for x in s}) < 10:
        raise Problema('La hoja "Saldos por ventas" vino casi vacía. Bajá de nuevo el archivo de ventas.')
    if not A.leer_ships(A.hoja(libro, 'Shipments')):
        raise Problema('La hoja "Shipments" vino vacía. Bajá de nuevo el archivo de ventas.')
    if not A.leer_puertos(A.hoja(libro, 'Puertos')):
        raise Problema('La hoja "Puertos" vino vacía. Bajá de nuevo el archivo de ventas.')
    return libro


def ultimo_dia_producido(pares):
    """último día con producción de verdad: descarta las pocas cajas con fecha mal cargada"""
    g = collections.Counter()
    for f, cj in pares:
        g[f] += cj
    dias = [f for f, n in g.items() if n >= 100]
    return max(dias) if dias else None


def fecha_en_nombre(nombre, anio):
    m = re.search(r'(?<!\d)(\d{1,2})[-_.](\d{1,2})(?!\d)', nombre or '')
    try:
        return dt.date(anio, int(m.group(2)), int(m.group(1))) if m else None
    except ValueError:
        return None


# ------------------------------------------------------------ resumen y comparación
def resumir(d):
    cod = [c for c in d['codigos'] if not c.get('puntual')]  # el dashboard tampoco los suma
    g = collections.defaultdict(float)
    for c in cod:
        g[c['g']] += c['stock']
    return dict(corte=d['corte'], kg=round(sum(c['stock'] for c in cod), 2), cajas=sum(c['cajas'] for c in cod), gen=dict(g),
                ventas=[v['nro'] for v in d['ventas']], porCargar=round(sum(sum(v['items'].values()) for v in d['ventas']), 2),
                ships=len(d['ships']), faena=d['semanas'][0]['faena'], semana=d['semanaCorte'],
                expoCons=round(sum(x['kg'] for x in d.get('expoCons', [])), 2))


def comparar(seg, a, n, alertas, notas):
    nom = NOMBRE[seg]
    if a['kg']:
        dif = 100 * (n['kg'] / a['kg'] - 1)
        if abs(dif) > MAX_VARIACION:
            alertas.append(f'{nom}: el stock {"subió" if dif > 0 else "bajó"} {abs(dif):.0f}% ({tn(a["kg"])} → {tn(n["kg"])}). '
                           'Lo normal es menos de 20% por día. Puede ser un archivo incompleto o filtrado.')
    for g, kg in sorted(a['gen'].items()):
        if kg > 3000 and n['gen'].get(g, 0) < 50:
            alertas.append(f'{nom}: {g[2:]} quedó sin stock (antes tenía {tn(kg)}).')
    va, vn = set(a['ventas']), set(n['ventas'])
    salen, nuevas = sorted(va - vn), sorted(vn - va)
    if len(salen) > 6:
        alertas.append(f'{nom}: desaparecen {len(salen)} ventas de golpe ({", ".join(salen[:12])}{"…" if len(salen) > 12 else ""}). '
                       'Lo normal son 1 a 3 por día.')
    elif salen:
        notas.append(f'{nom}: ya no están abiertas las ventas {", ".join(salen)}.')
    if len(nuevas) > 20:
        alertas.append(f'{nom}: aparecen {len(nuevas)} ventas nuevas de golpe.')
    elif nuevas:
        notas.append(f'{nom}: ventas nuevas {", ".join(nuevas)}.')


def semana_corriente_ok(corte):
    """El martes hay que saber cuánto se faenó el lunes: sin detalle por día no se puede calcular."""
    w = str(corte.isocalendar()[1])
    p = json.loads(A.PLAN.read_text(encoding='utf-8')).get(w)
    if not p:
        raise Problema(f'Falta cargar la faena de la semana W{w}.')
    hechos = [d for d in DIAS[:min(corte.weekday(), 5)] if d not in p.get('dias', {})]
    if hechos:
        raise Problema(f'La faena de W{w} no tiene el detalle por día. Cargalo en "Faena" para poder descontar lo ya faenado.')


def bloque(d):
    # "<\/" es igual que "</" para JavaScript y no puede cortar la página
    return json.dumps(d, ensure_ascii=False, separators=(',', ':')).replace('</', '<\\/')


def calcular(fecha, stock=None, ventas=None, nombres=None, plan=None, excluir=None, semanas=None, avisar=lambda m: None):
    """Calcula todo sobre los archivos que están junto a actualizar.py. Devuelve resumen + archivos a publicar."""
    alertas, notas = [], []
    html0 = A.HTML.read_text(encoding='utf-8')
    prev = {s: A.leer_data_actual(html0, s) for s in ('menud', 'hgr')}
    antes = {s: resumir(prev[s]) for s in prev}
    guardar_plan(plan)
    guardar_excluidos(excluir)
    semanas = normalizar_semanas(semanas)
    sin_config, con_hgr = [], True

    if stock and ventas:
        corte = dt.date.fromisoformat(fecha)
        nombres = nombres or {}
        if corte.weekday() > 4:
            notas.append('La fecha elegida cae en fin de semana.')
        semana_corriente_ok(corte)
        avisar('Leyendo el stock…')
        filas = leer_stock(stock)
        avisar('Leyendo las ventas…')
        libro = revisar_ventas(ventas)
        if not any('semana de carga' in n.lower() for n in libro.sheetnames):
            notas.append('El archivo de ventas no trae la hoja "Semana de carga ventas": las ventas nuevas pueden quedar sin semana.')
        if not any(A.es_menud(f) for f in filas):
            raise Problema('El archivo de stock no trae menudencias. Bajá el informe completo, sin filtros.')

        avisar('Calculando…')
        A.leer_stock = lambda r: filas
        salida, argv = io.StringIO(), sys.argv
        sys.argv = ['actualizar.py', str(stock), str(ventas), '--corte', fecha, '--semanas', json.dumps(semanas)]
        try:
            with contextlib.redirect_stdout(salida):
                A.main()
        except SystemExit as e:
            raise Problema(f'No se pudo calcular: {e}')
        finally:
            sys.argv = argv
        m = re.search(r'sin configurar \(no entran\): (.+)', salida.getvalue())
        sin_config = sorted(set(m.group(1).split(', ')) - SIN_CONFIG_HABITUAL) if m else []
        html = A.HTML.read_text(encoding='utf-8')
        nuevo = {s: A.leer_data_actual(html, s) for s in ('menud', 'hgr')}

        # ---- ¿son los archivos de hoy?
        if fecha < prev['menud']['corte']:
            alertas.append(f'La fecha elegida ({dm(fecha)}) es anterior a la última publicada ({dm(prev["menud"]["corte"])}).')
        for k, n in nombres.items():
            f = fecha_en_nombre(n, corte.year)
            if f and f != corte:
                alertas.append(f'El archivo de {k} se llama "{n}" pero la fecha elegida es {dm(fecha)}.')
        ult = ultimo_dia_producido((A.fecha(f['FECHA PROD']), f['CAJAS'] or 0) for f in filas if f['FECHA PROD'])
        if ult and ult > corte:
            alertas.append(f'El stock tiene producción del {dm(ult.isoformat())}, posterior a la fecha elegida ({dm(fecha)}). Revisá la fecha.')
        elif ult and (corte - ult).days > 6:
            alertas.append(f'La última producción del stock es del {dm(ult.isoformat())}. Parece un archivo viejo.')
        for s in ('menud', 'hgr'):
            ua, un = (ultimo_dia_producido((p['fp'], p['cj']) for p in d[s]['partidas']) for d in (prev, nuevo))
            if (s == 'menud' or con_hgr) and ua and un and un < ua:
                alertas.append(f'{NOMBRE[s]}: el stock llega hasta la producción del {dm(un)} y lo publicado ya tenía la del {dm(ua)}. '
                               'Parece un archivo anterior.')
        if fecha != prev['menud']['corte']:
            clave = lambda d: sorted((p['c'], p['fp'], p['fv'], p['kg']) for p in d['partidas'])
            if clave(prev['menud']) == clave(nuevo['menud']):
                alertas.append('El stock de menudencias es idéntico al ya publicado. ¿Es el archivo de hoy?')
            saldo = lambda d: sorted((v['nro'], c, k) for v in d['ventas'] for c, k in v['items'].items())
            if saldo(prev['menud']) == saldo(nuevo['menud']) and saldo(prev['hgr']) == saldo(nuevo['hgr']):
                alertas.append('Las ventas son idénticas a las ya publicadas. ¿Es el archivo de hoy?')
        # mismo criterio que actualizar.py para dejar la sección como estaba
        vienen = {str(f['GENERICO']).strip() for f in filas if A.hgr_visible(f['GENERICO'])}
        esperados = [g for g in A.GEN_HGR if g not in A.PUNTUAL_HGR and A.hgr_visible(g)]
        if len([g for g in esperados if g not in vienen]) > len(A.GEN_HGR) // 2:
            con_hgr = False
            alertas.append('El stock no trae huesos ni recortes: esa sección quedaría con los datos del '
                           f'{dm(nuevo["hgr"]["corte"])}. Bajá el informe completo.')
    else:
        # solo cambios manuales: se mantienen los datos publicados
        nuevo = json.loads(json.dumps(prev))
        excl = set(json.loads(A.EXCLUIR.read_text(encoding='utf-8')).get('ships', []))
        for d in nuevo.values():
            corte = dt.date.fromisoformat(d['corte'])
            semana_corriente_ok(corte)
            with contextlib.redirect_stdout(io.StringIO()):
                d['semanas'] = A.calcular_semanas(d['semanas'], corte)
            d['ships'] = [x for x in d['ships'] if x['nro'] not in excl]
            for v in d['ventas']:
                if v['nro'] in semanas:
                    v['week'] = semanas[v['nro']]

    # las dos secciones se escriben siempre de la misma forma
    html = html0
    datos = {s: bloque(nuevo[s]) for s in nuevo}
    for s, t in datos.items():
        html = A.RX[s].sub(lambda _: f'const {A.VAR[s]} = {t};\n', html, count=1)

    ahora = {s: resumir(nuevo[s]) for s in nuevo}
    if stock and ventas:
        for s in ahora:
            if s == 'menud' or con_hgr:
                comparar(s, antes[s], ahora[s], alertas, notas)
    abiertas = {v['nro']: v for s in ('hgr', 'menud') for v in nuevo[s]['ventas']}
    for n in semanas:
        if n not in abiertas:
            notas.append(f'La venta {n}, a la que le pusiste semana, no figura entre las abiertas.')
    sin_cliente = sorted(n for n, v in abiertas.items() if v['cliente'] in (None, 'A CONFIRMAR'))
    if sin_cliente:
        notas.append('Ventas sin cliente en el archivo (figuran "A CONFIRMAR"): ' + ', '.join(sin_cliente) + '.')
    if sin_config:
        notas.append('Códigos de menudencias que el dashboard no conoce y no se muestran: ' + ', '.join(sin_config) + '. Avisale a quien lo administra.')
    corte = dt.date.fromisoformat(nuevo['menud']['corte'])
    plan_final = json.loads(A.PLAN.read_text(encoding='utf-8'))
    prox = (corte + dt.timedelta(days=7)).isocalendar()[1]
    if corte.weekday() >= 2 and not plan_final.get(str(prox), {}).get('dias'):
        notas.append(f'La faena de la semana que viene (W{prox}) no tiene el detalle por día: hay que cargarlo antes del martes.')
    return dict(resumen=dict(fecha=nuevo['menud']['corte'], conArchivos=bool(stock and ventas), antes=antes, ahora=ahora,
                             alertas=alertas, notas=notas,
                             sinSemana=[dict(nro=n, cliente=v['cliente']) for n, v in sorted(abiertas.items()) if not v['week']]),
                html=html,
                publicar=dict(menud=datos['menud'], hgr=datos['hgr'], plan=A.PLAN.read_text(encoding='utf-8'),
                              excluir=A.EXCLUIR.read_text(encoding='utf-8')))


A_leer_stock = A.leer_stock
