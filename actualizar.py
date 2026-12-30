"""Regenera los bloques de datos de index.html (DATA_MENUD y DATA_HGR) a partir de:
  - STOCK MENUDENCIAS DD-MM.xlsx  (stock de planta, una fila por caja)
  - Ventas menudencias.xlsx       (hojas 12-Saldos por ventas, Puertos, 11-Shipments)

La configuracion fija (lista de codigos, peso por res, share, pools, consumo,
puntual, faena proyectada y semana de cada venta) se toma del DATA que ya esta
publicado en index.html, asi que se conserva de un dia al otro.

Huesos, grasa y recorte (DATA_HGR): los codigos salen solos de los genericos de GEN_HGR;
el stock se toma del archivo de stock y, si se pasa, de --stock-hgr (reporte con desposte).

Uso:
  python actualizar.py STOCK.xlsx VENTAS.xlsx [--stock-hgr STOCK2.xlsx] [--corte AAAA-MM-DD] [--dry-run]
"""
import argparse, collections, datetime as dt, json, re, sys
from pathlib import Path
import openpyxl

HTML = Path(__file__).with_name('index.html')
RX = {'menud': re.compile(r'const DATA_MENUD = (\{.*?\});\n'),
      'hgr': re.compile(r'const DATA_HGR = (\{.*?\});\n')}
VAR = {'menud': 'DATA_MENUD', 'hgr': 'DATA_HGR'}

# genericos de huesos, grasa y recorte (orden = orden de la tabla)
GEN_HGR = ['G GRASA', 'G GRASA F', 'G GRASA R',
           'G RECORTE 80 VL', 'G RECORTE 70 VL', 'G RECORTE 60 VL', 'G RECORTE 65 CL', 'G RECORTE 75 CL',
           'G H.LUMBAR', 'G H.AGUJA', 'G H.COGOTE', 'G H.ANGOSTO', 'G H.ANCHO', 'G H.BACK RIBS',
           'G SPARE RIBS 7C', 'G HUESO DE PECHO', 'G H.RODILLA', 'G H.PATA']
# G GRASA = grasa de desposte; G GRASA F = de faena; G GRASA R. Grasa de pecho no tiene generico propio.
PROD_HGR = Path(__file__).with_name('prod_hgr.json')
PUNTUAL_HGR = {'G H.PATA'}  # solo se produce cuando entra una venta a pedido
# pedidos (PED. ORIG) de expo que van a consumo: salen del stock HGR y se muestran aparte al final
PED_CONSUMO_HGR = {'8272'}


def ped_orig(f):
    v = f.get('PED. ORIG')
    return str(int(v)) if isinstance(v, float) else str(v or '').strip()


_OCULTOS = None


def hgr_visible(gen):
    """generico HGR que se muestra (prod_hgr.json "ocultar" saca, por ej., la grasa R)"""
    global _OCULTOS
    if _OCULTOS is None:
        _OCULTOS = set(json.loads(PROD_HGR.read_text(encoding='utf-8')).get('ocultar', [])) if PROD_HGR.exists() else set()
    return es_hgr(gen) and str(gen or '').strip() not in _OCULTOS


def es_hgr(gen):
    return str(gen or '').strip() in GEN_HGR


def leer_data_actual(html, seg):
    return json.loads(RX[seg].search(html).group(1))


def fecha(v):
    if v is None or v == '':
        return None
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, (int, float)):  # 20260928
        s = str(int(v)); return dt.date(int(s[:4]), int(s[4:6]), int(s[6:]))
    return dt.datetime.strptime(str(v).strip(), '%d/%m/%Y').date()


def rows(ws):
    return list(ws.iter_rows(values_only=True))


# ---------------------------------------------------------------- stock
def leer_stock(path):
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True).active
    r = rows(ws)
    # el encabezado puede estar en la fila 1 (planilla filtrada) o mas abajo (reporte completo)
    i = next(i for i, x in enumerate(r[:15]) if 'CODIGO' in x)
    h = r[i]; ic = h.index('CODIGO')
    return [dict(zip(h, x)) for x in r[i + 1:] if len(x) > ic and x[ic]]


def es_menud(f):
    # el reporte completo trae desposte y otros: solo menudencia (la grasa va en huesos/grasa/recorte)
    return str(f.get('TIPO') or '').strip().upper() == 'MENUDENCIA' and not es_hgr(f.get('GENERICO'))


def armar_stock(prev, cajas, corte):
    por_cod = collections.defaultdict(list)
    for c in cajas:
        por_cod[c['CODIGO']].append(c)
    codigos = []
    for base in prev['codigos']:
        c = dict(base)
        filas = por_cod.get(c['c'], [])
        cam = collections.defaultdict(float)
        for f in filas:
            cam[f['camara']] += f['kg'] or 0
        c['stock'] = round(sum(f['kg'] or 0 for f in filas), 2)
        c['cajas'] = int(sum(f['CAJAS'] or 0 for f in filas))
        c['ret'] = round(sum(f['kg'] or 0 for f in filas if f['Retenido'] != 'APTO'), 2)
        c['cam'] = {k: round(v, 2) for k, v in sorted(cam.items()) if round(v, 2)}
        codigos.append(c)
    # partidas: por codigo + fecha produccion + vencimiento
    g = collections.defaultdict(lambda: [0.0, 0])
    for c in cajas:
        if c['CODIGO'] not in {x['c'] for x in prev['codigos']}:
            continue
        k = (c['CODIGO'], fecha(c['FECHA PROD']), fecha(c['Fec. VENC']))
        g[k][0] += c['kg'] or 0; g[k][1] += c['CAJAS'] or 0
    partidas = [dict(c=k[0], fp=k[1].isoformat(), fv=k[2].isoformat(), kg=round(v[0], 2), cj=int(v[1]),
                     ant=(corte - k[1]).days, dv=(k[2] - corte).days)
                for k, v in sorted(g.items())]
    sin_config = sorted(set(por_cod) - {x['c'] for x in prev['codigos']})
    return codigos, partidas, sin_config


# ---------------------------------------------------------------- ventas
def leer_saldos(ws):
    out = []; eng = gen = dest = code = None
    for r in rows(ws)[5:]:
        if r[0] is not None: eng = r[0]
        if r[1] is not None: gen = r[1]
        if r[2] is not None: dest = r[2]
        if r[3] is not None and not str(r[3]).startswith('Total'): code = r[3]
        if r[4] is None: continue
        out.append(dict(code=code, gen=str(gen or '').strip(), dest=dest, venta=str(r[4]), vend=r[5] or 0,
                        carg=r[6] or 0, vtarto=r[7] or 0, pend=r[8] or 0))
    return out


def leer_puertos(ws):
    out = {}
    for r in rows(ws)[5:]:
        if r[6] is None: continue
        out[str(r[6])] = dict(cliente=r[2], puerto=r[7] or r[3], pais=r[4])
    return out


def leer_ships(ws):
    out = []; cons = ven = puerto = nro = sem = None
    for r in rows(ws)[3:]:
        if r[0]: cons = r[0]
        if r[1]: ven = str(r[1]); nro = None
        if r[2]: puerto = r[2]
        if r[3]: nro = str(r[3])
        if r[7]: sem = r[7]
        if not r[4]: continue
        out.append(dict(venta=ven, nro=nro, consignee=cons, puerto=puerto, semana=r[7] or sem, c=r[4], kg=r[8] or 0,
                        desc=r[5]))
    return out


def armar_ventas(prev, saldos, puertos, ships_rows, piso=None, otras_ventas=(), pedir_semana=True):
    cods = {c['c']: c for c in prev['codigos'] if c['c'] and not c.get('virtual')}
    prev_v = {v['nro']: v for v in prev['ventas']}
    otras = {v['nro']: v for v in otras_ventas}  # semana ya conocida en el otro segmento
    sem_ship = {}
    for r in ships_rows:
        if r['venta'] and re.fullmatch(r'W\d{1,2}', str(r['semana'] or '').strip()):
            sem_ship.setdefault(r['venta'], str(r['semana']).strip())
    por_v = collections.defaultdict(list)
    for s in saldos:
        if s['code'] in cods:
            por_v[s['venta']].append(s)
    # ventas viejas con saldos residuales no se siguen: solo entran las ya publicadas
    # y las nuevas con numero >= a la venta mas baja publicada
    if piso is None:
        piso = min(int(n) for n in prev_v if n.isdigit())
    ventas, faltan_semana = [], []
    for nro, its in sorted(por_v.items(), key=lambda x: int(x[0]) if x[0].isdigit() else 0):
        if nro not in prev_v and not (nro.isdigit() and int(nro) >= piso):
            continue
        items = {s['code']: max(0.0, s['pend']) for s in its if s['pend'] > 0.005}
        # compensacion: lo cargado de mas en un codigo cubre lo pendiente de otro del mismo generico
        sobra = {s['code']: -s['vtarto'] for s in its if s['vtarto'] < -0.005}
        comp = []
        for c in list(items):
            for o in list(sobra):
                if o != c and cods[o]['g'] == cods[c]['g'] and sobra[o] > 0:
                    kg = min(items[c], sobra[o]); sobra[o] -= kg; items[c] -= kg
                    comp.append(dict(c=c, kg=round(kg, 2), por=o))
            if items[c] <= 0.005: del items[c]
        if not items:
            continue
        p = puertos.get(nro, {}); pv = prev_v.get(nro, {})
        cli = p.get('cliente') or pv.get('cliente')
        if cli in (None, '(en blanco)'): cli = 'A CONFIRMAR'
        v = dict(nro=nro, cliente=cli, puerto=p.get('puerto') or pv.get('puerto'),
                 week=pv.get('week') or otras.get(nro, {}).get('week') or (None if pedir_semana else sem_ship.get(nro)),
                 madre=pv.get('madre'),
                 items={k: round(x, 2) for k, x in items.items()},
                 contratado={s['code']: round(s['vend'], 2) for s in its if s['vend']},
                 cargado={s['code']: round(s['carg'], 2) for s in its if s['carg']})
        if comp: v['comp'] = comp
        v['wsrc'] = pv.get('wsrc', 'reporte'); v['pais'] = p.get('pais') or pv.get('pais')
        if not v['week']: faltan_semana.append(nro)
        ventas.append(v)
    abiertas = {v['nro'] for v in ventas}
    sh = collections.OrderedDict()
    for r in ships_rows:
        if r['venta'] in abiertas and r['c'] in cods and r['nro']:
            k = (r['venta'], r['nro'])
            if k not in sh:
                sh[k] = dict(venta=r['venta'], nro=r['nro'], semana=r['semana'], consignee=r['consignee'],
                             puerto=r['puerto'], items={})
            sh[k]['items'][r['c']] = sh[k]['items'].get(r['c'], 0) + float(r['kg'])
    excl = set(json.loads(EXCLUIR.read_text(encoding='utf-8')).get('ships', [])) if EXCLUIR.exists() else set()
    ships = [x for x in sh.values() if x['nro'] not in excl]
    return ventas, ships, faltan_semana, {x['nro'] for x in sh.values()}


def config_hgr(prev, saldos, cajas, ships_rows):
    """Codigos de huesos/grasa/recorte: los ya configurados + los que aparecen en saldos o stock
    con un generico de GEN_HGR. Peso por res y share quedan en 0 hasta cargar la produccion."""
    previos = {c['c']: c for c in prev['codigos']}
    desc, dest, gen = {}, {}, {}
    for f in cajas:
        c = f['CODIGO']; gen[c] = str(f['GENERICO']).strip()
        desc.setdefault(c, f.get('DESCRIPCION')); dest.setdefault(c, f.get('Dest Mercad.'))
    for s in saldos:
        if hgr_visible(s['gen']):
            gen.setdefault(s['code'], s['gen']); dest.setdefault(s['code'], s['dest'])
    for r in ships_rows:
        if r['c'] in gen and r.get('desc'): desc.setdefault(r['c'], r['desc'])

    def orden(c):
        g = previos.get(c, {}).get('g') or gen.get(c)
        return (GEN_HGR.index(g) if g in GEN_HGR else 99, c)

    out = []
    for c in sorted(set(previos) | set(gen), key=orden):
        if not hgr_visible(previos.get(c, {}).get('g') or gen.get(c)):
            continue
        if c in previos:
            x = dict(previos[c])
            if c in cajas_desc(cajas): x['d'] = cajas_desc(cajas)[c]
        else:
            g = gen[c]; d = str(desc.get(c) or g).strip(); de = str(dest.get(c) or '').strip()
            x = dict(c=c, g=g, d=d, dest=de, stock=0.0, cajas=0, ret=0.0, cam={}, peso=0, share=0.0, base='total')
            if g in PUNTUAL_HGR: x['puntual'] = True
            if de.upper() == 'CONSUMO': x['consumo'] = True
        # produccion semanal fija (prod_hgr.json) y pools por generico
        ph = json.loads(PROD_HGR.read_text(encoding='utf-8')) if PROD_HGR.exists() else {}
        x.pop('semKg', None); x.pop('pool', None); x.pop('poolName', None)
        if x['c'] in ph.get('semKg', {}): x['semKg'] = ph['semKg'][x['c']]
        if x['g'] in ph.get('pools', {}):
            x['pool'] = 'hgr-' + x['g']; x['poolName'] = ph['pools'][x['g']]
        out.append(x)
    return {'codigos': out, 'ventas': prev.get('ventas', [])}


_DESC = {}


def cajas_desc(cajas):
    """descripcion en castellano que trae el archivo de stock (mejor que la del shipment)"""
    k = id(cajas)
    if k not in _DESC:
        _DESC[k] = {f['CODIGO']: str(f['DESCRIPCION']).strip() for f in cajas if f.get('DESCRIPCION')}
    return _DESC[k]


DIAS = ['lun', 'mar', 'mie', 'jue', 'vie', 'sab']
PLAN = Path(__file__).with_name('plan_faena.json')
EXCLUIR = Path(__file__).with_name('excluir.json')  # {"ships": ["10317-2"]}: ya cargados, sacar del mapa


def aplicar_plan_faena(semanas, corte):
    """plan_faena.json: {"47": {"total": 3900, "kosher": 2500, "dias": {"lun": .., "mar": .., ...}}}
    Para cada semana del plan pisa faena/sinKosher. En la semana del corte descuenta los dias
    ya faenados (los anteriores al dia del corte: el lunes va completa, el martes sin el lunes...).
    El sin kosher se descuenta en la misma proporcion que el total."""
    if not PLAN.exists():
        return semanas
    plan = json.loads(PLAN.read_text(encoding='utf-8'))
    sc, dia = corte.isocalendar()[1], corte.weekday()  # lunes = 0
    for s in semanas:
        p = plan.get(str(s['w']))
        if not p:
            continue
        total, sink = p['total'], p['total'] - p['kosher']
        dias, kd, kds = p.get('dias', {}), p.get('kosher_dia'), p.get('kosher_dias', {})
        if dias and (kd is not None or kds) and all(d in dias for d in DIAS[:5]):
            # plan diario completo con kosher por dia: se proyecta exacto lo que falta faenar
            quedan = [d for d in DIAS if d in dias and (s['w'] != sc or DIAS.index(d) >= dia)]
            s['faena'] = sum(dias[d] for d in quedan)
            s['sinKosher'] = sum(max(0, dias[d] - kds.get(d, kd or 0)) for d in quedan)
            if sum(dias.values()) != total:
                print(f"OJO W{s['w']}: los dias suman {sum(dias.values())} y el total dice {total}")
            print(f"Faena W{s['w']}: {s['faena']} ({s['sinKosher']} sin kosher)")
            continue
        if s['w'] == sc and dia > 0:
            dias = p.get('dias', {})
            hechos = DIAS[:min(dia, len(DIAS))]
            falta_dato = [d for d in hechos if d not in dias]
            if falta_dato:
                raise SystemExit(f"plan_faena.json W{sc}: falta la faena de {', '.join(falta_dato)} para descontar")
            hecho = sum(dias[d] for d in hechos)
            sink = round(sink * (total - hecho) / total) if total else 0
            total -= hecho
        s['faena'], s['sinKosher'] = max(0, total), max(0, sink)
        print(f"Faena W{s['w']}: {s['faena']} ({s['sinKosher']} sin kosher)")
    return semanas


REP_INFO = {}  # venta -> cliente / pais / puerto segun el reporte de ventas


def leer_reporte_semanas(path):
    """Reporte de ventas de ImpexDocs (archivo aparte, o la solapa "Semana de carga ventas" del archivo de ventas):
    venta -> 'W<n>' segun el Contract End Date. Busca en cualquier hoja el encabezado en las primeras filas."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    fin = {}
    for ws in wb.worksheets:
        filas = rows(ws)
        h = next((i for i, r in enumerate(filas[:6])
                  if r and 'Contract End Date' in [str(c or '').strip() for c in r]), None)
        if h is None:
            continue
        hdr = [str(c or '').strip() for c in filas[h]]
        io, ic = hdr.index('Order Number'), hdr.index('Contract End Date')
        icn = hdr.index('Consignee') if 'Consignee' in hdr else None
        ipa = hdr.index('Destination Country') if 'Destination Country' in hdr else None
        ipu = hdr.index('Discharge Port') if 'Discharge Port' in hdr else None
        ibu = hdr.index('Buyer Name') if 'Buyer Name' in hdr else None
        for r in filas[h + 1:]:
            # cliente = consignee; si viene vacio, el comprador (Buyer Name)
            cli = next((r[i] for i in (icn, ibu) if i is not None and r and len(r) > i and r[i]), None)
            if r and len(r) > io and r[io] and cli:
                REP_INFO.setdefault(str(r[io]).strip(), dict(
                    cliente=cli, pais=r[ipa] if ipa is not None and len(r) > ipa else None,
                    puerto=r[ipu] if ipu is not None and len(r) > ipu else None))
            if len(r) > ic and r[io] and isinstance(r[ic], dt.datetime):
                n = str(r[io]).strip()
                fin[n] = max(fin.get(n, r[ic]), r[ic])
    return {n: 'W%d' % f.isocalendar()[1] for n, f in fin.items()}


def completar_cliente(v):
    """ventas nuevas que todavia no estan en la hoja Puertos: cliente, pais y puerto del reporte de ventas"""
    info = REP_INFO.get(v['nro'])
    if not info: return
    if v.get('cliente') in (None, 'A CONFIRMAR'): v['cliente'] = info['cliente']
    if not v.get('pais') and info.get('pais'): v['pais'] = info['pais']
    if not v.get('puerto') and info.get('puerto'): v['puerto'] = info['puerto']


def hoja(wb, nombre):
    """Busca la hoja por nombre exacto o por nombre contenido (ej. '5 - Actualizar TD - Puertos')."""
    if nombre in wb.sheetnames:
        return wb[nombre]
    for n in wb.sheetnames:
        if nombre.lower() in n.lower():
            return wb[n]
    raise SystemExit(f"No encuentro la hoja '{nombre}'. Hojas: {wb.sheetnames}")


def calcular_semanas(semanas_prev, corte):
    """Semanas de la proyeccion con la faena que falta segun plan_faena.json (tambien la usa la pagina web)"""
    sc = corte.isocalendar()[1]
    # semanas desde la del corte, aunque cruce el fin de año (W52, W53, W1...)
    semanas = [dict(s) for s in semanas_prev if (s['w'] - sc) % 53 < 26] or semanas_prev
    # semanas que estan en plan_faena.json y todavia no figuran (ej. el año siguiente)
    if PLAN.exists():
        ya = {s['w'] for s in semanas}
        for k in json.loads(PLAN.read_text(encoding='utf-8')):
            w = int(k)
            if w not in ya and (w - sc) % 53 < 26:
                semanas.append({'faena': 0, 'sinKosher': 0, 'w': w})
        semanas.sort(key=lambda s: (s['w'] - sc) % 53)
    semanas = aplicar_plan_faena(semanas, corte)
    # fraccion de la semana en curso que falta (dias habiles lun-vie desde el corte inclusive):
    # la usa la produccion semanal fija de huesos/grasa/recorte
    for s in semanas:
        s.pop('frac', None)
        dias_plan = (json.loads(PLAN.read_text(encoding='utf-8')).get(str(s['w']), {}).get('dias')
                     if PLAN.exists() else None)
        desde = corte.weekday() if s['w'] == sc else 0
        if dias_plan:  # dias con faena que quedan (feriados en 0 no producen)
            quedan = [d for d in DIAS[:5] if DIAS.index(d) >= desde and dias_plan.get(d, 0) > 0]
            if s['w'] == sc or len(quedan) < 5: s['frac'] = round(len(quedan) / 5, 3)
        elif s['w'] == sc:
            s['frac'] = round(max(0, 5 - corte.weekday()) / 5, 3)
    return semanas


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('stock'); ap.add_argument('ventas')
    ap.add_argument('--stock-hgr', action='append', default=[],
                    help='archivo de stock extra para huesos, grasa y recorte (se puede repetir)')
    ap.add_argument('--corte', help='fecha de corte AAAA-MM-DD (por defecto, la del nombre del archivo de stock)')
    ap.add_argument('--semanas', help='JSON con semana por venta para ventas nuevas, ej {"10380":"W50"}')
    ap.add_argument('--reporte', help='"Reporte de ventas" de ImpexDocs: semana de carga = semana del Contract End Date '
                                     'para las ventas que no tienen semana')
    ap.add_argument('--dry-run', action='store_true')
    ap.add_argument('--out-json')
    a = ap.parse_args()

    html = HTML.read_text(encoding='utf-8')
    prev = leer_data_actual(html, 'menud')
    prev_h = leer_data_actual(html, 'hgr')
    if a.corte:
        corte = dt.date.fromisoformat(a.corte)
    else:
        m = re.search(r'(\d{1,2})-(\d{1,2})', Path(a.stock).name)
        corte = dt.date(dt.date.today().year, int(m.group(2)), int(m.group(1)))
    sc = corte.isocalendar()[1]
    semanas = calcular_semanas(prev['semanas'], corte)

    base = leer_stock(a.stock)
    cajas_m = [f for f in base if es_menud(f)]
    cajas_h, vistas = [], set()
    for f in base + [x for extra in a.stock_hgr for x in leer_stock(extra)]:
        if hgr_visible(f.get('GENERICO')):
            k = (f.get('Codbar'), f.get('CODIGO'))
            if f.get('Codbar') and k in vistas:  # la misma caja en dos archivos
                continue
            vistas.add(k); cajas_h.append(f)

    # expo asignado a consumo (ej. pedido 8272): no cuenta como stock HGR
    exp_cons = [f for f in cajas_h if ped_orig(f) in PED_CONSUMO_HGR]
    cajas_h = [f for f in cajas_h if ped_orig(f) not in PED_CONSUMO_HGR]
    ec = {}
    for f in exp_cons:
        x = ec.setdefault(f['CODIGO'], dict(c=f['CODIGO'], d=str(f.get('DESCRIPCION') or '').strip(),
                                            g=str(f.get('GENERICO') or '').strip(), kg=0.0, cj=0))
        x['kg'] += f['kg'] or 0; x['cj'] += int(f['CAJAS'] or 0)
    expo_cons = sorted(({**x, 'kg': round(x['kg'], 2)} for x in ec.values()), key=lambda x: (x['g'], x['c']))

    wb = openpyxl.load_workbook(a.ventas, read_only=True, data_only=True)
    saldos = leer_saldos(hoja(wb, 'Saldos por ventas'))
    puertos = leer_puertos(hoja(wb, 'Puertos'))
    ships_rows = leer_ships(hoja(wb, 'Shipments'))

    # ---- menudencias
    codigos, partidas, sin_config = armar_stock(prev, cajas_m, corte)
    ventas, ships, faltan, vistos = armar_ventas(prev, saldos, puertos, ships_rows)
    sem_rep = leer_reporte_semanas(a.reporte) if a.reporte else {}
    sem_rep.update(leer_reporte_semanas(a.ventas))  # solapa "Semana de carga ventas" del archivo de ventas
    for v in ventas:
        if not v['week'] and v['nro'] in sem_rep: v['week'] = sem_rep[v['nro']]; v['wsrc'] = 'reporte'
        completar_cliente(v)
    faltan = [n for n in faltan if n not in sem_rep]
    sem = json.loads(a.semanas) if a.semanas else {}
    if sem:
        for v in ventas:
            if v['nro'] in sem: v['week'] = sem[v['nro']]
        faltan = [n for n in faltan if n not in sem]
    data = dict(corte=corte.isoformat(), semanaCorte=sc, semanas=semanas, codigos=codigos,
                ventas=ventas, ships=ships, partidas=partidas)

    # ---- huesos, grasa y recorte
    piso = min(int(v['nro']) for v in prev['ventas'] if v['nro'].isdigit())
    conf_h = config_hgr(prev_h, saldos, cajas_h, ships_rows)
    codigos_h, partidas_h, _ = armar_stock(conf_h, cajas_h, corte)
    ventas_h, ships_h, sin_sem_h, vistos_h = armar_ventas(conf_h, saldos, puertos, ships_rows, piso=piso,
                                                          otras_ventas=ventas, pedir_semana=False)
    for v in ventas_h:
        if v['nro'] in sem: v['week'] = sem[v['nro']]
        elif not v['week'] and v['nro'] in sem_rep: v['week'] = sem_rep[v['nro']]; v['wsrc'] = 'reporte'
    for v in ventas_h: completar_cliente(v)
    sin_sem_h = [v['nro'] for v in ventas_h if not v['week']]
    con_stock = {str(f['GENERICO']).strip() for f in cajas_h}
    sin_stock = [g for g in GEN_HGR if g not in con_stock and g not in PUNTUAL_HGR and hgr_visible(g)]
    avisos_h = []
    if sin_stock:
        avisos_h.append('Stock pendiente de cargar: ' + ', '.join(g[2:] for g in sin_stock))
    if all(not c.get('peso') and not c.get('semKg') for c in codigos_h):
        avisos_h.append('Producción semanal pendiente de cargar')
    data_h = dict(corte=corte.isoformat(), semanaCorte=sc, semanas=[dict(s) for s in semanas], codigos=codigos_h,
                  ventas=ventas_h, ships=ships_h, partidas=partidas_h, avisos=avisos_h,
                  expoCons=expo_cons, expoConsPed=sorted(PED_CONSUMO_HGR))

    excl = set(json.loads(EXCLUIR.read_text(encoding='utf-8')).get('ships', [])) if EXCLUIR.exists() else set()
    for n in sorted(excl):
        print(f"Shipment {n} excluido (ya cargado)" if n in vistos | vistos_h
              else f"Shipment {n} ya no viene en el archivo: se puede sacar de excluir.json")

    print(f"corte {data['corte']} W{sc} | {sum(c['stock'] for c in codigos)/1000:.1f} tn, "
          f"{sum(c['cajas'] for c in codigos)} cajas | {len(ventas)} ventas, {len(ships)} shipments, {len(partidas)} partidas")
    print(f"huesos/grasa/recorte: {len(codigos_h)} codigos, {sum(c['stock'] for c in codigos_h)/1000:.1f} tn | "
          f"{len(ventas_h)} ventas ({len(sin_sem_h)} sin semana), {len(ships_h)} shipments")
    if expo_cons:
        print(f"  expo asignado a consumo (pedido {', '.join(sorted(PED_CONSUMO_HGR))}): "
              f"{sum(x['kg'] for x in expo_cons)/1000:.1f} tn, {sum(x['cj'] for x in expo_cons)} cajas (fuera del stock)")
    for x in avisos_h:
        print('  aviso:', x)
    if sin_config: print('Codigos en stock sin configurar (no entran):', ', '.join(sin_config))
    if faltan: print('VENTAS NUEVAS SIN SEMANA (pasar --semanas):', ', '.join(faltan))
    if a.out_json:
        Path(a.out_json).write_text(json.dumps({'menud': data, 'hgr': data_h}, ensure_ascii=False, indent=1),
                                    encoding='utf-8')
    if a.dry_run:
        return
    # si el stock no trae huesos/recorte (vino solo el de menudencias), la seccion HGR queda como estaba
    segs = [('menud', data), ('hgr', data_h)]
    if prev_h.get('corte') and len(sin_stock) > len(GEN_HGR) // 2:
        segs = segs[:1]
        print(f"HGR sin actualizar: el stock no trae huesos/recorte (queda el del {prev_h['corte']})")
    for seg, d in segs:
        txt = f'const {VAR[seg]} = ' + json.dumps(d, ensure_ascii=False, separators=(',', ':')) + ';\n'
        html = RX[seg].sub(lambda m: txt, html, count=1)
    HTML.write_text(html, encoding='utf-8', newline='\n')
    print('index.html actualizado')


if __name__ == '__main__':
    main()
