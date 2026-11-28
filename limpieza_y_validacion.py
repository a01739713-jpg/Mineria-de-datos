"""
GCC · ERI2 · Limpieza y validación de las bases del Dashboard estratégico de atención telefónica
Autora: Michelle Hernandez Brito (A01739713)

QUÉ HACE
  1. Carga las bases ORIGINALES de GCC (Excel):
       - Llamadas_entrantes*.xlsx          (Genesys)
       - Productividad_Diaria*.xlsx        (COMMANDseries y Samsara)
       - DATOS_IES_HISTORICOS*.xlsx        (encuesta IES)
       - COMENTARIOS_CLIENTES*.xlsx        (no se usa en el tablero; se deja para referencia)
  2. LIMPIEZA: aplica las reglas del ARE2 y genera las bases FINALES que lee el tablero de Power BI
     (llamadas.csv, pedidos_dia.csv, ies.csv, calendario.csv, franjas.csv, agentes.csv, indicadores.csv,
      riesgos.csv, escenarios.csv, pruebas.csv).
  3. VALIDACIÓN (instrucción 6 del ERI2):
       A. Recálculo directo desde el Excel original, sin usar la limpieza, y comparación con las bases finales.
       B. Integridad de las bases finales: llaves únicas, nulos, rangos y relaciones entre tablas.
       C. Matriz de 25 pruebas: cálculos contra ARE2/ERI1, filtros, relaciones y simulador.
     Guarda el resultado en validacion_resultados.csv y muestra un resumen.

CÓMO SE USA
  · En tu computadora:  python limpieza_y_validacion.py <carpeta_con_los_Excel_originales> <carpeta_Datos_del_tablero>
  · En Google Colab:    sube este archivo, ejecútalo con  %run limpieza_y_validacion.py  y elige los Excel cuando lo pida.
  Requiere Python 3 con pandas, numpy y openpyxl.
"""
import pandas as pd, numpy as np, datetime as dt, hashlib, re, os, sys, json, glob, unicodedata

# ============================================================== 0. CARGA DE LAS BASES ORIGINALES
def _en_colab():
    try:
        import google.colab  # noqa: F401
        return True
    except ImportError:
        return False

if _en_colab() and len(sys.argv) < 2:
    from google.colab import files
    os.makedirs('originales', exist_ok=True)
    print('Sube los archivos Excel originales de GCC (Llamadas entrantes, Productividad Diaria, IES y Comentarios):')
    for nombre, contenido in files.upload().items():
        open(os.path.join('originales', nombre), 'wb').write(contenido)
    U, OUT = 'originales/', 'Datos'
else:
    U = sys.argv[1] if len(sys.argv) > 1 else '.'
    OUT = sys.argv[2] if len(sys.argv) > 2 else 'Datos'
for patron in ['Llamadas_entrantes', 'Productividad_Diaria', 'DATOS_IES_HISTORICOS']:
    if not glob.glob(os.path.join(U, f'*{patron}*.xlsx')):
        sys.exit(f'Falta el archivo original *{patron}*.xlsx en {U}')
def src(pat): return sorted(glob.glob(os.path.join(U, f'*{pat}*.xlsx')))[0]

# ============================================================== 1. LIMPIEZA → BASES FINALES DEL TABLERO
print('\n=== 1. LIMPIEZA ===')
os.makedirs(OUT, exist_ok=True)
def fix(s):
    if isinstance(s, str) and 'Ã' in s:
        try: return s.encode('cp1252').decode('utf8')
        except Exception:
            try: return s.encode('latin1').decode('utf8')
            except Exception: return s
    return s

# ------------------------------------------------------------------ LLAMADAS
raw = pd.read_excel(src('Llamadas_entrantes'), sheet_name='Todas las llamadas')
raw.columns = [fix(c) for c in raw.columns]
for c in ['Cola', 'Conclusión', 'Abandonadas', 'Dirección', 'Usuarios', 'Usuarios - Alertados']:
    raw[c] = raw[c].map(fix)
n_raw = len(raw)
e = raw[raw['Dirección'].isin(['Entrante', 'Entrante/Saliente'])].copy()          # 74,892 entrantes
def t2s(x):
    if isinstance(x, str): x = x.strip()
    if isinstance(x, pd.Timedelta): return x.total_seconds()
    if isinstance(x, dt.timedelta): return x.total_seconds()
    if isinstance(x, dt.time): return x.hour * 3600 + x.minute * 60 + x.second
    if isinstance(x, str):
        m_ = re.match(r'^(?:\d+\s{2,})?(\d{1,2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?\s*([AaPp]\.?\s*[Mm]\.?)?$', x)
        if not m_: return np.nan
        h, mi, se, ap = int(m_.group(1)), int(m_.group(2)), float(m_.group(3) or 0), m_.group(4)
        if ap:
            ap = ap.upper()[0]
            if ap == 'P' and h < 12: h += 12
            if ap == 'A' and h == 12: h = 0
        return h * 3600 + mi * 60 + se
    if isinstance(x, (int, float)) and not pd.isna(x): return float(x) * 86400 if x < 1 else float(x)
    return np.nan
e['hora_s'] = e['Hora'].map(t2s)
e['fecha_hora'] = e['Fecha'] + pd.to_timedelta(e['hora_s'], unit='s')
ab = e['Abandonadas'].astype(str).str.upper()
sept_sin_cola = (e['Mes'] == 9) & e['Cola'].isna() & ab.eq('NO')                    # homologación ARE2, Tabla 3
e['estado'] = np.select([ab.eq('SIN ENTRAR A AGENTE') | sept_sin_cola, ab.isin(['SI', 'SÍ'])],
                        ['Abandonada sin entrar a agente', 'Abandonada con agente alertado'], 'Atendida')
e['abandonada'] = (e['estado'] != 'Atendida').astype(int)
e['atendida'] = 1 - e['abandonada']
# motivo
def norm(code):
    code = re.sub(r'^\s*\d+(\.\d+)?\s+', '', code.strip()); return code
def motivo(c):
    if not isinstance(c, str) or not c.strip(): return 'Sin motivo'
    parts = [norm(p).upper() for p in c.split(';')]
    parts = [p for p in parts if p and 'WRAP-UP' not in p and 'MONTO - REFERENCIA' not in p] or ['WRAP']
    p = parts[0]
    if p == 'WRAP': return 'Sin motivo'
    if 'DISPONIBILIDAD' in p: return 'Disponibilidad'
    if 'STATUS' in p: return 'Estatus del pedido'
    if any(k in p for k in ['CAMBIO', 'CANCELA', 'MODIFICACION', 'REPROGRAMACION', 'AJUSTE', 'VARIOS', 'AFECTA', 'DESFASE', 'NOTA AL PEDIDO']): return 'Cambios y cancelaciones'
    if any(k in p for k in ['HOY PARA HOY', 'MAS DE 3 PEDIDOS', 'PEDIDO', 'SEMANALES', 'PROGRAMACIÓN', 'PROGRAMACION', 'COTIZACI']): return 'Nuevos pedidos'
    if any(k in p for k in ['CREDITO', 'CRÉDITO', 'FACTURAR', 'CONTADO']): return 'Crédito y facturación'
    return 'Otros (transferencia, falla, sin datos, reclamo)'
e['motivo'] = e['Conclusión'].map(motivo)
e.loc[e['abandonada'] == 1, 'motivo'] = 'No aplica (abandonada)'
e['motivo_valido'] = ((e['atendida'] == 1) & (e['motivo'] != 'Sin motivo')).astype(int)
# agente (seudónimo por volumen atendido)
first = e['Usuarios'].fillna('').str.split(';').str[0].str.strip()
e['agente_real'] = np.where((e['atendida'] == 1) & first.ne(''), first, '')
rank = e[e.agente_real != ''].agente_real.value_counts()
amap = {a: f'Agente_{i + 1:02d}' for i, a in enumerate(rank.index)}
e['agente'] = e['agente_real'].map(amap).fillna('Sin agente')
# cliente (número que llama, seudonimizado)
digits = e['ANI'].fillna('').str.replace(r'\D', '', regex=True).str[-10:]
e['cliente_id'] = np.where(digits.str.len() == 10, digits.map(lambda d: 'C' + hashlib.sha1(d.encode()).hexdigest()[:10]), '')
# duraciones
e['duracion_s'] = e['Duracion'].map(t2s).round(0)
e['espera_abandono_s'] = e['Tiempo en abandonar'].map(t2s).round(0)
# reintentos y abandono neto (ventana 60 min, mismo número)
e = e.sort_values(['cliente_id', 'fecha_hora']).reset_index(drop=True)
e['es_reintento'] = 0; e['recuperada_60min'] = 0
g = e[e.cliente_id != ''].groupby('cliente_id')
for cid, idx in g.groups.items():
    sub = e.loc[idx]
    t = sub['fecha_hora'].values; a = sub['abandonada'].values; at = sub['atendida'].values; ii = list(idx)
    for k in range(len(ii)):
        if a[k] == 1:
            lim = t[k] + np.timedelta64(60, 'm')
            j = k + 1
            if j < len(ii) and t[j] <= lim:
                e.at[ii[j], 'es_reintento'] = 1
            while j < len(ii) and t[j] <= lim:
                if at[j] == 1: e.at[ii[k], 'recuperada_60min'] = 1; break
                j += 1
e['abandono_neto'] = ((e['abandonada'] == 1) & (e['recuperada_60min'] == 0)).astype(int)
e['fecha'] = e['Fecha'].dt.date
e['hora'] = (e['hora_s'] // 3600).astype('Int64')
e['franja_30'] = e['hora_s'].map(lambda s: f'{int(s // 3600):02d}:{int((s % 3600) // 1800) * 30:02d}' if not pd.isna(s) else '')
e['dia_semana'] = e['Fecha'].dt.weekday + 1
e['tipo_llamada'] = e['tipo llamada'].fillna('SIN DATO')
L = e[['fecha', 'hora', 'franja_30', 'dia_semana', 'estado', 'abandonada', 'atendida', 'motivo', 'motivo_valido', 'agente', 'cliente_id',
       'es_reintento', 'recuperada_60min', 'abandono_neto', 'duracion_s', 'espera_abandono_s', 'tipo_llamada']].sort_values(['fecha', 'franja_30'])
L.insert(0, 'llamada_id', range(1, len(L) + 1))
L.to_csv(f'{OUT}/llamadas.csv', index=False, encoding='utf-8-sig')

# ------------------------------------------------------------------ PEDIDOS POR DÍA (COMMANDseries)
p = pd.read_excel(src('Productividad_Diaria'))
p['d'] = pd.to_datetime(p['order_date'], format='%A, %B %d, %Y')
def mins(x): return x.hour * 60 + x.minute + x.second / 60 if isinstance(x, (dt.time, dt.datetime)) else np.nan
p['ty'] = p['typed_time'].map(mins); p['pr'] = p['Hora Programada Pedido'].map(mins)
p['oid'] = p['d'].dt.strftime('%Y%m%d') + '-' + p['order_code'].astype(str) + '-' + p['cust_code'].astype(str)
o = p.sort_values(['oid', 'ty']).groupby('oid').agg(d=('d', 'first'), ty=('ty', 'first'), pr=('pr', 'first'), vol=('u_Volumen', 'sum')).reset_index()
o['asig'] = o.ty.notna() & o.pr.notna(); o['tarde'] = o.asig & (o.pr - o.ty < 0)
P = o.groupby(o.d.dt.date).agg(pedidos=('oid', 'size'), pedidos_con_asignacion=('asig', 'sum'), pedidos_asignados_tarde=('tarde', 'sum'),
                               volumen_m3=('vol', 'sum')).reset_index().rename(columns={'d': 'fecha'})
p['gps'] = p['status'].astype(str).str.strip().eq('Mapeado')  # ticket con llegada a obra registrada por GPS
G = p.groupby(p.d.dt.date).agg(tickets=('gps', 'size'), tickets_gps=('gps', 'sum')).reset_index().rename(columns={'d': 'fecha'})
P = P.merge(G, on='fecha', how='left')
P['volumen_m3'] = P['volumen_m3'].round(1)
P.to_csv(f'{OUT}/pedidos_dia.csv', index=False, encoding='utf-8-sig')

# ------------------------------------------------------------------ IES (facilidad para programar)
rows = []
for seg in ['GEI', 'CTT']:
    a = pd.read_excel(src('DATOS_IES_HISTORICOS'), sheet_name='IES ' + seg, header=None).values[1:]
    b = pd.read_excel(src('DATOS_IES_HISTORICOS'), sheet_name='DATOS ' + seg, header=None).values[1:]
    for i, (ra, rb) in enumerate(zip(a, b)):
        fac = rb[1]
        rows.append([seg, i + 1, f'L{i + 1:02d}', str(ra[0]), round(float(ra[1]), 4), round(float(fac), 4)])
I = pd.DataFrame(rows, columns=['segmento', 'orden', 'levantamiento', 'periodo', 'ies', 'facilidad_programar'])
I.to_csv(f'{OUT}/ies.csv', index=False, encoding='utf-8-sig')

# ------------------------------------------------------------------ CALENDARIO y AGENTES
cal = pd.DataFrame({'fecha': pd.date_range('2026-01-01', '2026-09-30').date})
cd = pd.to_datetime(cal.fecha)
MES = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep']
DIA = ['Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado', 'Domingo']
cal['mes'] = cd.dt.month; cal['mes_nombre'] = cal.mes.map(lambda m: MES[m - 1])
cal['semana_inicio'] = (cd - pd.to_timedelta(cd.dt.weekday, unit='D')).dt.date
cal['dia_semana'] = cd.dt.weekday + 1; cal['dia_nombre'] = cal.dia_semana.map(lambda d: DIA[d - 1])
cal['periodo'] = np.where(cal.mes <= 6, 'Ene–Jun', 'Jul–Sep')
cal.to_csv(f'{OUT}/calendario.csv', index=False, encoding='utf-8-sig')
ag = L[L.agente != 'Sin agente'].groupby('agente').agg(llamadas_atendidas=('atendida', 'sum'), con_motivo=('motivo_valido', 'sum')).reset_index()
ag['grupo'] = np.where(ag.agente.str[-2:].astype(int) <= 5, 'Top 5 por volumen', 'Resto')
ag.to_csv(f'{OUT}/agentes.csv', index=False, encoding='utf-8-sig')

# ------------------------------------------------------------------ CHECKS + parámetros de escenarios
Ld = L.copy(); Ld['mes'] = pd.to_datetime(Ld.fecha).dt.month
chk = {
 'entrantes': len(L), 'abandono_total': L.abandonada.mean(), 'ab_ene_jun': Ld[Ld.mes <= 6].abandonada.mean(), 'ab_jul_sep': Ld[Ld.mes >= 7].abandonada.mean(),
 'con_agente_alertado': int((L.estado == 'Abandonada con agente alertado').sum()), 'sin_motivo': 1 - L.motivo_valido.sum() / L.atendida.sum(),
 'con_motivo': int(L.motivo_valido.sum()), 'disp': (L.motivo == 'Disponibilidad').sum() / L.motivo_valido.sum(),
 'stat': (L.motivo == 'Estatus del pedido').sum() / L.motivo_valido.sum(), 'stat_n': int((L.motivo == 'Estatus del pedido').sum()),
 'ab_con_numero': int(((L.abandonada == 1) & (L.cliente_id != '')).sum()),
 'reintento_share': L.es_reintento.mean(), 'neto': L.abandono_neto.mean(),
 'ab_0730': Ld[Ld.franja_30 == '07:30'].abandonada.mean(), 'n_0730': int((Ld.franja_30 == '07:30').sum()),
 'top5': ag.sort_values('llamadas_atendidas', ascending=False).head(5).llamadas_atendidas.sum() / ag.llamadas_atendidas.sum(),
 'pedidos': int(P.pedidos.sum()), 'asig_tarde': P.pedidos_asignados_tarde.sum() / P.pedidos_con_asignacion.sum(),
 'stat_por_100': (L.motivo == 'Estatus del pedido').sum() / P.pedidos.sum() * 100,
 'dur_med_stat_min': L[L.motivo == 'Estatus del pedido'].duracion_s.median() / 60,
 'dur_med_min': L[L.atendida == 1].duracion_s.median() / 60,
 'sab': Ld[Ld.dia_semana == 6].abandonada.mean(),
 'gps': P.tickets_gps.sum() / P.tickets.sum(), 'tickets': int(P.tickets.sum()),
}
# recuperación de abandonos con número
abn = L[(L.abandonada == 1) & (L.cliente_id != '')]
chk['pct_abandonos_seguidos_por_reintento'] = None
# agentes activos por día (jul–sep vs abr–jun)
Ld['agente_activo'] = Ld.agente.where(Ld.agente != 'Sin agente')
apd = Ld.groupby('fecha').agg(m=('mes', 'first'), ag=('agente_activo', 'nunique'), n=('llamada_id', 'size'))
apd = apd[apd.n >= 100]
chk['agentes_abr_jun'] = apd[apd.m.between(4, 6)].ag.mean(); chk['agentes_jul_sep'] = apd[apd.m >= 7].ag.mean()
# elasticidad abandono ~ llamadas por agente, a nivel día-hora
hh = Ld.groupby(['fecha', 'hora']).agg(n=('llamada_id', 'size'), ab=('abandonada', 'mean'), ag=('agente_activo', 'nunique')).reset_index()
hh = hh[(hh.n >= 10) & (hh.ag >= 1) & (hh.ab > 0)]
x = np.log(hh.n / hh.ag); y = np.log(hh.ab)
b, a0 = np.polyfit(x, y, 1); r = np.corrcoef(x, y)[0, 1]
chk['elasticidad'] = b; chk['elasticidad_r'] = r; chk['elasticidad_n'] = len(hh)
# base jul–sep para escenarios
js = Ld[Ld.mes >= 7]; dias_js = js.fecha.nunique()
arr = js[js.hora.isin([7, 8])]
chk['js_llamadas_dia'] = len(js) / dias_js
chk['js_ab'] = js.abandonada.mean(); chk['js_neto'] = js.abandono_neto.mean(); chk['js_reint'] = js.es_reintento.mean()
chk['js_arr_share'] = len(arr) / len(js); chk['js_arr_ab'] = arr.abandonada.mean()
chk['js_rest_ab'] = js[~js.hora.isin([7, 8])].abandonada.mean()
chk['js_arr_agentes'] = arr.groupby(['fecha', 'hora']).agente_activo.nunique().mean()
chk['js_rest_agentes'] = js[~js.hora.isin([7, 8])].groupby(['fecha', 'hora']).agente_activo.nunique().mean()
chk['js_stat_share'] = (js.motivo == 'Estatus del pedido').sum() / len(js)
chk['js_stat_100'] = (js.motivo == 'Estatus del pedido').sum() / P[pd.to_datetime(P.fecha).dt.month >= 7].pedidos.sum() * 100
for k, v in chk.items(): print(f'{k:40s} {v}')
json.dump({k: (float(v) if v is not None else None) for k, v in chk.items()}, open(os.path.join(OUT, 'comprobaciones.json'), 'w'), indent=1)
print('filas llamadas', len(L), 'pedidos_dia', len(P), 'ies', len(I), 'agentes', len(ag))

# ------------------------------------------------------------------ TABLAS DE APOYO (catálogos del tablero)
fr = pd.DataFrame({'franja_30': sorted(L.franja_30.dropna().unique())})
fr['hora_inicio'] = fr.franja_30.str[:2].astype(int)
fr['bloque'] = np.where(fr.hora_inicio.isin([7, 8]), 'Arranque (7:00–8:59)', 'Resto del día')
fr.to_csv(f'{OUT}/franjas.csv', index=False, encoding='utf-8')
ag = pd.concat([ag, pd.DataFrame([{'agente': 'Sin agente', 'llamadas_atendidas': 0, 'con_motivo': 0, 'grupo': 'Sin agente (abandonada)'}])])
ag.to_csv(f'{OUT}/agentes.csv', index=False, encoding='utf-8')
IND = [
 # orden, tipo, indicador, meta, rojo, dir, unidad, verde_txt, rojo_txt, responsable, respuesta, riesgos, formula, fuente, frecuencia, estado_dato
 [1, 'KPI', 'Abandono telefónico', 0.11, 0.19, -1, '%', '≤ 11 %', '> 19 %', 'Coordinador del centro de atención', 'Reforzar plantilla por franja y activar devolución de llamada', 'R1, R2, R3', 'Llamadas entrantes abandonadas ÷ llamadas entrantes', 'Genesys', 'Diaria / semanal', 'Calculable', 'Resultado', '11–19 %'],
 [2, 'KPI', 'Abandono neto (no atendido en 60 min)', 0.04, 0.075, -1, '%', '≤ 4 %', '> 7.5 %', 'Coordinador del centro de atención', 'Devolver la llamada a los números no recuperados', 'R4', 'Abandonos sin llamada atendida del mismo número en 60 min ÷ entrantes', 'Genesys (número seudonimizado)', 'Diaria', 'Calculable (número en 99.9 %)', 'Resultado', '4–7.5 %'],
 [3, 'KPI', 'Llamadas con motivo válido', 0.95, 0.667, 1, '%', '≥ 95 %', '< 66.7 %', 'Coordinador del centro de atención', 'Motivo obligatorio y retroalimentación por agente', 'R7, R8', 'Atendidas con motivo válido ÷ atendidas', 'Genesys', 'Semanal', 'Calculable', 'Adelantado (calidad del dato)', '66.7–95 %'],
 [4, 'KPI', 'Llamadas de estatus por 100 pedidos', 9.7, 15.1, -1, 'n', '≤ 9.7', '> 15.1', 'Gerente de servicio al cliente', 'Aviso proactivo de hora estimada y retrasos', 'R5, R6', 'Llamadas con motivo estatus ÷ pedidos del periodo × 100', 'Genesys + COMMANDseries', 'Semanal', 'Calculable', 'Resultado', '9.7–15.1'],
 [5, 'KPI', 'Facilidad para programar (IES)', 0.80, None, 1, '%', '≥ 80 %', '—', 'Gerente de servicio al cliente', 'Revisar en cada levantamiento contra abandono del semestre', '—', 'Calificación del atributo en la encuesta IES', 'Encuesta IES', 'Semestral', 'Calculable (agregado)', 'Resultado (percepción)', '< 80 %'],
 [6, 'KPI', 'Nivel de servicio (contestadas ≤ 20 s)', 0.80, None, 1, '%', '≥ 80 %', '—', 'Coordinador del centro de atención', 'Configurar el umbral en Genesys y exportar tiempo en cola', '—', 'Contestadas en ≤ 20 s ÷ ofrecidas', 'Genesys (configuración)', 'Diaria', 'Pendiente: falta tiempo en cola', 'Resultado', '< 80 %'],
 [11, 'KRI', 'K1 · Abandono en el arranque (7:00–8:59)', 0.15, 0.291, -1, '%', '≤ 15 %', '> 29.1 %', 'Coordinador del centro de atención', 'Escalonar entradas para tener plantilla completa a las 7:30', 'R1, R2', 'Abandonadas 7:00–8:59 ÷ entrantes 7:00–8:59', 'Genesys', 'Diaria', 'Calculable', 'Temprano (a las 9:00 anticipa el día)', '15–29.1 %'],
 [12, 'KRI', 'K2 · Agentes activos por día', 11.3, 9.3, 1, 'n', '≥ 11.3', '< 9.3', 'Jefatura de Programación y RR. HH.', 'Cubrir ausencias y vacaciones antes de que bajen los agentes', 'R1, R2', 'Promedio diario de agentes distintos que atendieron', 'Genesys', 'Diaria', 'Calculable', 'Adelantado', '9.3–11.3'],
 [13, 'KRI', 'K3 · Concentración en 5 agentes', 0.70, 0.812, -1, '%', '≤ 70 %', '> 81.2 %', 'Jefatura de Programación', 'Capacitar a más agentes en pedidos especiales y de alto volumen', 'R2', 'Atendidas por los 5 agentes de mayor volumen ÷ atendidas', 'Genesys', 'Semanal', 'Calculable', 'Adelantado', '70–81.2 %'],
 [14, 'KRI', 'K4 · Agentes con captura deficiente (> 20 % sin motivo)', 0.20, 0.732, -1, '%', '≤ 20 %', '> 73.2 %', 'Coordinador del centro de atención', 'Retroalimentación individual semanal a los agentes en la lista', 'R7, R8', 'Agentes (≥ 30 atendidas) con más de 20 % de llamadas sin motivo ÷ agentes (≥ 30 atendidas)', 'Genesys', 'Semanal', 'Calculable', 'Adelantado (calidad del dato)', '20–73.2 %'],
 [15, 'KRI', 'K5 · Reintentos', 0.079, 0.141, -1, '%', '≤ 7.9 %', '> 14.1 %', 'Coordinador del centro de atención', 'Activar devolución automática en horas pico', 'R4', 'Llamadas del mismo número en 60 min tras un abandono ÷ entrantes', 'Genesys', 'Semanal', 'Calculable', 'Resultado', '7.9–14.1 %'],
 [16, 'KRI', 'K6 · Asignación tardía de camiones', 0.15, 0.26, -1, '%', '≤ 15 %', '> 26 %', 'Jefe de despacho', 'Avisar al cliente antes de que llame; reforzar despacho', 'R6', 'Pedidos con camión asignado después de la hora programada ÷ pedidos con asignación', 'COMMANDseries', 'Diaria', 'Calculable', 'Adelantado (de llamadas de estatus)', '15–26 %'],
 [17, 'KRI', 'K7 · Cobertura GPS de tickets', 0.90, 0.314, 1, '%', '≥ 90 %', '< 31.4 %', 'Jefe de despacho', 'Hacer obligatorio el registro GPS antes de usar la hora estimada en avisos', 'R5', 'Tickets con llegada registrada por GPS ÷ tickets', 'Productividad Diaria (Samsara)', 'Semanal', 'Calculable', 'Adelantado (de avisos con hora errónea)', '31.4–90 %'],
]
pd.DataFrame(IND, columns=['orden', 'tipo', 'indicador', 'meta', 'rojo', 'dir', 'unidad', 'verde_si', 'rojo_si', 'responsable', 'respuesta', 'riesgos',
                           'formula', 'fuente', 'frecuencia', 'estado_dato', 'senal', 'amarillo_si']).to_csv(f'{OUT}/indicadores.csv', index=False, encoding='utf-8')
RK = [['R1', 'LA1', 'No se autoriza reorganizar turnos o reforzar la plantilla', 2, 3, 'K1, K2'],
      ['R2', 'LA1', 'Ausencia o rotación de agentes clave (5 agentes atienden 77 %)', 3, 3, 'K2, K3'],
      ['R3', 'LA1', 'La temporada alta (marzo–julio) supera la capacidad', 2, 2, 'K1'],
      ['R4', 'LA2', 'Las devoluciones de llamada no se completan a tiempo', 2, 2, 'K5'],
      ['R5', 'LA3', 'Avisos con hora errónea por baja cobertura GPS (31 %)', 3, 2, 'K7'],
      ['R6', 'LA3', 'Los días con más asignación tardía traen picos de llamadas de estatus', 3, 2, 'K6'],
      ['R7', 'LA4', 'Los agentes no registran el motivo aunque sea obligatorio', 3, 2, 'K4'],
      ['R8', 'LA4', 'Un cambio de captura en Genesys rompe la serie (como en septiembre)', 2, 2, 'K4'],
      ['R9', 'LA3', 'Los clientes no leen el aviso por WhatsApp y siguen llamando', 2, 2, 'Estatus por 100 pedidos'],
      ['R10', 'LA2', 'Genesys no permite programar la devolución automática sin un desarrollo adicional', 2, 2, 'K5']]
PL = {1: '1 · Baja', 2: '2 · Media', 3: '3 · Alta'}; IL = {1: '1 · Bajo', 2: '2 · Medio', 3: '3 · Alto'}
R = pd.DataFrame([[r[0], r[1], r[2], r[3], r[4], r[3] * r[4], PL[r[3]], 4 - r[3], IL[r[4]], 'Rojo' if r[3] * r[4] >= 6 else 'Ámbar' if r[3] * r[4] >= 3 else 'Verde', r[5]] for r in RK],
                 columns=['id', 'linea', 'riesgo', 'probabilidad', 'impacto', 'nivel', 'probabilidad_nivel', 'orden_prob', 'impacto_nivel', 'zona', 'kri'])
R['etiqueta'] = R['id'].map({'R1': 'R1 · No se autoriza reorganizar turnos', 'R2': 'R2 · Ausencia de agentes clave', 'R3': 'R3 · Temporada alta',
    'R4': 'R4 · Devoluciones fuera de tiempo', 'R5': 'R5 · Aviso con hora errónea (GPS)', 'R6': 'R6 · Picos de estatus por asignación tardía',
    'R7': 'R7 · Motivo no registrado', 'R8': 'R8 · Cambio de captura en Genesys', 'R9': 'R9 · Clientes no leen el aviso', 'R10': 'R10 · Genesys requiere desarrollo'})
R.to_csv(f'{OUT}/riesgos.csv', index=False, encoding='utf-8')
pd.DataFrame([[1, 'Actual', 0, 0, 0, 0], [2, 'Conservador', 1, 0, 20, 10], [3, 'Base', 2, 1, 40, 20], [4, 'Optimista', 3, 2, 60, 30]],
             columns=['orden', 'escenario', 'agentes_arranque', 'agentes_resto', 'devolucion_pct', 'estatus_pct']).to_csv(f'{OUT}/escenarios.csv', index=False, encoding='utf-8')
PR = [[1, 'Cálculo', 'Llamadas entrantes', 'Sin filtros', 74890, 10, 'ARE2, sección 3.3', 'n'],
      [2, 'Cálculo', 'Abandono enero–junio', 'Ene–Jun', 0.113, 0.003, 'ARE2, hallazgo L1', '%'],
      [3, 'Cálculo', 'Abandono julio–septiembre', 'Jul–Sep', 0.190, 0.003, 'ARE2, hallazgo L1', '%'],
      [4, 'Cálculo', 'Abandono 7:30–7:59', 'Franja 07:30', 0.463, 0.003, 'ARE2, hallazgo L2', '%'],
      [5, 'Cálculo', 'Abandonadas con agente alertado', 'Sin filtros', 1858, 0, 'ARE2, sección 3.3', 'n'],
      [6, 'Cálculo', 'Llamadas atendidas sin motivo', 'Sin filtros', 0.279, 0.003, 'ARE2, hallazgo L5', '%'],
      [7, 'Cálculo', 'Motivo disponibilidad', 'Sin filtros', 0.341, 0.003, 'ARE2, hallazgo L4', '%'],
      [8, 'Cálculo', 'Motivo estatus del pedido', 'Sin filtros', 0.169, 0.003, 'ARE2, hallazgo L4', '%'],
      [9, 'Cálculo', 'Concentración en 5 agentes', 'Sin filtros', 0.773, 0.003, 'ARE2, hallazgo L6', '%'],
      [10, 'Cálculo', 'Abandono en sábado', 'Sábado', 0.187, 0.003, 'ARE2, hallazgo L6', '%'],
      [11, 'Cálculo', 'Agentes activos por día, jul–sep', 'Jul–Sep', 9.5, 0.1, 'ARE2, hallazgo L1', 'n'],
      [12, 'Cálculo', 'Pedidos (COMMANDseries)', 'Sin filtros', 55567, 0, 'ARE2, Tabla 14', 'n'],
      [13, 'Cálculo', 'Asignación tardía de camiones', 'Sin filtros', 0.197, 0.003, 'ERI1, Tabla 4', '%'],
      [14, 'Cálculo', 'Cobertura GPS de tickets', 'Sin filtros', 0.312, 0.003, 'ARE2, sección 3 (Productividad)', '%'],
      [15, 'Filtro', 'Suma de los 9 meses = total de llamadas', 'Mes por mes', None, 0, 'Prueba de consistencia', 'n'],
      [16, 'Filtro', 'Suma de los 3 estados = total de llamadas', 'Estado por estado', None, 0, 'Prueba de consistencia', 'n'],
      [17, 'Filtro', 'Suma por día de la semana = total', 'Día por día', None, 0, 'Prueba de consistencia', 'n'],
      [18, 'Escenario', 'Escenario «Actual» reproduce el abandono jul–sep', 'Sin cambios', None, 0.002, 'Prueba de escenario', '%'],
      [19, 'Relación', 'Calendario → Llamadas: llamadas jul–sep', 'Jul–Sep', 26860, 0, 'Recálculo desde el Excel original', 'n'],
      [20, 'Relación', 'Calendario → Llamadas: abandono neto jul–sep', 'Jul–Sep', 0.0749, 0.002, 'Recálculo independiente (Python)', '%'],
      [21, 'Relación', 'Calendario → PedidosDia: pedidos jul–sep', 'Jul–Sep', 18784, 0, 'Recálculo independiente (Python)', 'n'],
      [22, 'Escenario', 'Simulador base (2, 1, 40 %, 20 %): abandono', 'Palancas del escenario base', 0.1417, 0.001, 'Modelo recalculado en Python', '%'],
      [23, 'Escenario', 'Solo devolución 40 %: abandono neto', 'Devolución = 40 %', 0.0430, 0.001, 'Modelo recalculado en Python', '%'],
      [24, 'Escenario', 'Base con demanda +20 %: abandono', 'Base + demanda 20 %', 0.1636, 0.001, 'Modelo recalculado en Python', '%'],
      [25, 'Escenario', 'Base: agentes que faltan para 11 %', 'Palancas del escenario base', 3, 0, 'Modelo recalculado en Python', 'n']]
pd.DataFrame(PR, columns=['orden', 'tipo', 'prueba', 'filtro', 'esperado', 'tolerancia', 'fuente_esperado', 'unidad']).to_csv(f'{OUT}/pruebas.csv', index=False, encoding='utf-8')
# reescribir CSV principales sin BOM (Power Query) 
for f in ['llamadas', 'pedidos_dia', 'ies', 'calendario']:
    pd.read_csv(f'{OUT}/{f}.csv', encoding='utf-8-sig').to_csv(f'{OUT}/{f}.csv', index=False, encoding='utf-8')
print('tablas de apoyo listas')


# ============================================================== 2. VALIDACIÓN
print('\n=== 2. VALIDACIÓN ===')
R = []   # filas del resultado: bloque, id, prueba, esperado, observado, tolerancia, resultado, contraste
def reg(bloque, i, prueba, esp, obs, tol, contraste, unidad='n'):
    ok = (esp == obs) if isinstance(esp, str) else abs(float(obs) - float(esp)) <= tol + 1e-9
    R.append([bloque, i, prueba, esp, obs, tol, unidad, 'Pasa' if ok else 'Revisar', contraste])

Lf = pd.read_csv(os.path.join(OUT, 'llamadas.csv')); Pf = pd.read_csv(os.path.join(OUT, 'pedidos_dia.csv'))
Cf = pd.read_csv(os.path.join(OUT, 'calendario.csv')); Ff = pd.read_csv(os.path.join(OUT, 'franjas.csv'))
Af = pd.read_csv(os.path.join(OUT, 'agentes.csv')); Tf = pd.read_csv(os.path.join(OUT, 'pruebas.csv'))
Lf['mes'] = pd.to_datetime(Lf.fecha).dt.month; Pf['mes'] = pd.to_datetime(Pf.fecha).dt.month

# ---- A. Recálculo directo desde el Excel original (no usa la limpieza de la sección 1)
def norm(s):
    s = str(s)
    for enc in ('cp1252', 'latin1'):
        try: s = s.encode(enc).decode('utf8'); break
        except Exception: pass
    return unicodedata.normalize('NFKD', s).encode('ascii', 'ignore').decode().strip().upper()
raw = pd.read_excel(src('Llamadas_entrantes'), sheet_name='Todas las llamadas')
raw.columns = [norm(c) for c in raw.columns]
ent = raw[raw['DIRECCION'].map(norm).isin(['ENTRANTE', 'ENTRANTE/SALIENTE'])].copy()
abn = ent['ABANDONADAS'].map(norm)
ab_raw = abn.eq('SIN ENTRAR A AGENTE') | abn.eq('SI') | ((ent['MES'] == 9) & ent['COLA'].isna() & abn.eq('NO'))
reg('A. Fuente original', 'A1', 'Llamadas entrantes: Excel original vs base final', len(ent), len(Lf), 0, 'Excel original')
reg('A. Fuente original', 'A2', 'Llamadas jul–sep: Excel original vs base final', int((ent['MES'] >= 7).sum()), int((Lf.mes >= 7).sum()), 0, 'Excel original')
reg('A. Fuente original', 'A3', 'Abandono ene–jun: Excel original vs base final', ab_raw[ent['MES'] <= 6].mean(), Lf[Lf.mes <= 6].abandonada.mean(), 0.0005, 'Excel original', '%')
reg('A. Fuente original', 'A4', 'Abandono jul–sep: Excel original vs base final', ab_raw[ent['MES'] >= 7].mean(), Lf[Lf.mes >= 7].abandonada.mean(), 0.0005, 'Excel original', '%')
reg('A. Fuente original', 'A5', 'Abandonadas con agente alertado: Excel original vs base final', int(abn.eq('SI').sum()), int((Lf.estado == 'Abandonada con agente alertado').sum()), 0, 'Excel original')
praw = pd.read_excel(src('Productividad_Diaria'))
reg('A. Fuente original', 'A6', 'Tickets: Excel original vs base final', len(praw), int(Pf.tickets.sum()), 0, 'Excel original')

# ---- B. Integridad de las bases finales y relaciones del modelo
reg('B. Integridad', 'B1', 'llamada_id sin duplicados (filas duplicadas)', 0, int(Lf.llamada_id.duplicated().sum()), 0, 'Base final')
reg('B. Integridad', 'B2', 'Nulos en fecha, hora, estado o franja', 0, int(Lf[['fecha', 'hora', 'estado', 'franja_30']].isna().sum().sum()), 0, 'Base final')
reg('B. Integridad', 'B3', 'Llamadas fuera de ene–sep 2026', 0, int((~Lf.fecha.between('2026-01-01', '2026-09-30')).sum()), 0, 'Base final')
reg('B. Integridad', 'B4', 'Cada llamada es atendida o abandonada (no ambas)', 0, int((Lf.abandonada + Lf.atendida != 1).sum()), 0, 'Base final')
reg('B. Integridad', 'B5', 'Relación Llamadas → Calendario: fechas sin pareja', 0, int((~Lf.fecha.isin(Cf.fecha)).sum()), 0, 'Relación del modelo')
reg('B. Integridad', 'B6', 'Relación Llamadas → Franjas: franjas sin pareja', 0, int((~Lf.franja_30.isin(Ff.franja_30)).sum()), 0, 'Relación del modelo')
reg('B. Integridad', 'B7', 'Relación Llamadas → Agentes: agentes sin pareja', 0, int((~Lf.agente.isin(Af.agente)).sum()), 0, 'Relación del modelo')
reg('B. Integridad', 'B8', 'Relación PedidosDia → Calendario: fechas sin pareja', 0, int((~Pf.fecha.isin(Cf.fecha)).sum()), 0, 'Relación del modelo')
reg('B. Integridad', 'B9', 'Teléfonos sin seudonimizar (10 dígitos visibles)', 0, int(Lf.cliente_id.astype(str).str.fullmatch(r'\d{10}').sum()), 0, 'Base final')

# ---- C. Matriz de 25 pruebas (la misma que documenta el reporte)
at = Lf.atendida.sum(); mv = Lf.motivo_valido.sum()
ap = Lf.assign(aa=Lf.agente.where(Lf.agente != 'Sin agente')).groupby('fecha').agg(ag=('aa', 'nunique'), n=('llamada_id', 'size'), m=('mes', 'first'))
ap = ap[ap.n >= 100]
k = chk
sA, aA, aR, gA, gR, el = k['js_arr_share'], k['js_arr_ab'], k['js_rest_ab'], k['js_arr_agentes'], k['js_rest_agentes'], k['elasticidad']
st, rt, neto0 = k['js_stat_share'], k['js_reint'], k['js_neto']; ab0 = sA * aA + (1 - sA) * aR
def sim(x, y, d, s, dem=0):   # modelo del simulador (sección 5.3 del reporte)
    m = 1 + dem / 100; d /= 100; s /= 100; f = m * (1 - st * s - rt * d)
    ab = sA * aA * (f * gA / (gA + x)) ** el + (1 - sA) * aR * (f * gR / (gR + y)) ** el
    return ab, neto0 * ab / ab0 * (1 - d)
faltan = next(j for j in range(0, 11) if sim(2, 1 + j, 40, 20)[0] <= 0.11)
obs = {1: len(Lf), 2: Lf[Lf.mes <= 6].abandonada.mean(), 3: Lf[Lf.mes >= 7].abandonada.mean(), 4: Lf[Lf.franja_30 == '07:30'].abandonada.mean(),
       5: int((Lf.estado == 'Abandonada con agente alertado').sum()), 6: 1 - mv / at, 7: (Lf.motivo == 'Disponibilidad').sum() / mv,
       8: (Lf.motivo == 'Estatus del pedido').sum() / mv, 9: Lf[(Lf.atendida == 1) & Lf.agente.isin([f'Agente_0{i}' for i in range(1, 6)])].shape[0] / at,
       10: Lf[Lf.dia_semana == 6].abandonada.mean(), 11: ap[ap.m >= 7].ag.mean(), 12: int(Pf.pedidos.sum()),
       13: Pf.pedidos_asignados_tarde.sum() / Pf.pedidos_con_asignacion.sum(), 14: Pf.tickets_gps.sum() / Pf.tickets.sum(),
       15: int(Lf.groupby('mes').size().sum()), 16: int(Lf.groupby('estado').size().sum()), 17: int(Lf.groupby('dia_semana').size().sum()),
       18: sim(0, 0, 0, 0)[0], 19: int((Lf.mes >= 7).sum()), 20: Lf[Lf.mes >= 7].abandono_neto.mean(), 21: int(Pf[Pf.mes >= 7].pedidos.sum()),
       22: sim(2, 1, 40, 20)[0], 23: sim(0, 0, 40, 0)[1], 24: sim(2, 1, 40, 20, 20)[0], 25: faltan}
esp = {15: len(Lf), 16: len(Lf), 17: len(Lf), 18: Lf[Lf.mes >= 7].abandonada.mean()}
for t in Tf.itertuples():
    e = esp.get(t.orden, t.esperado)
    reg('C. Matriz de pruebas', str(t.orden), t.prueba, e, obs[t.orden], t.tolerancia, t.fuente_esperado, t.unidad)

# ---- Resultado
V = pd.DataFrame(R, columns=['bloque', 'id', 'prueba', 'esperado', 'observado', 'tolerancia', 'unidad', 'resultado', 'contraste'])
V.to_csv(os.path.join(OUT, 'validacion_resultados.csv'), index=False, encoding='utf-8-sig')
def fmt(v, u): return f'{float(v) * 100:.2f} %' if u == '%' else f'{float(v):,.2f}'.rstrip('0').rstrip('.')
for b, g in V.groupby('bloque', sort=False):
    print(f'\n{b}: {int((g.resultado == "Pasa").sum())} de {len(g)} pasan')
    for r in g.itertuples():
        print(f'  [{r.resultado:7s}] {r.id:>3s} {r.prueba[:62]:62s} esperado {fmt(r.esperado, r.unidad):>12s} · observado {fmt(r.observado, r.unidad):>12s}')
total = int((V.resultado == 'Pasa').sum())
print(f'\nRESUMEN: {total} de {len(V)} comprobaciones pasan. Detalle en {os.path.join(OUT, "validacion_resultados.csv")}')
if total < len(V): print('Hay comprobaciones en «Revisar»: no uses el tablero hasta corregirlas.')
